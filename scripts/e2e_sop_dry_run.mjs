import {spawnSync} from 'node:child_process';
import {createServer} from 'node:http';
import {once} from 'node:events';
import assert from 'node:assert/strict';
import {appendFile, mkdtemp, readFile, rm, stat} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {apply} from '../extensions/cdmo-sop/index.mjs';
import {handleUpload} from '../extensions/adqc-upload/index.mjs';

const root = fileURLToPath(new URL('../', import.meta.url));

function python(args) {
  const result = spawnSync(process.env.CDMO_PYTHON || 'python', args, {
    cwd: root, encoding: 'utf8', env: {...process.env, PYTHONUTF8: '1'}, windowsHide: true,
  });
  if (result.error) throw result.error;
  assert.equal(result.status, 0, result.stderr || result.stdout);
  return result.stdout.trim();
}

export function setup(workspaceRoot, {services, publicBaseURL, maxCalls} = {}) {
  const hooks = new Map();
  const tools = new Map();
  apply({...services, on: (event, fn) => hooks.set(event, fn), tools: {register: tool => tools.set(tool.name, tool)}},
    {workspaceRoot, publicBaseURL, maxCalls, autoOpen: false});
  const agents = new Map();
  return {
    tools, hooks,
    agent(id = 'dry-run') {
      if (!agents.has(id)) agents.set(id, {session: {id}});
      return agents.get(id);
    },
    close: () => hooks.get('dispose')(),
    async call(name, args, id = 'dry-run') {
      return JSON.parse(await tools.get('sop_' + name).execute(args, {agent: this.agent(id)}));
    },
  };
}

function route(dashboard, next) {
  const url = new URL(dashboard);
  url.pathname += next.replace(/^\//, '');
  return url;
}

async function uploadFixture(workspace, fixture) {
  const server = createServer((req,res) => handleUpload(req,res,undefined,workspace));
  server.listen(0,'127.0.0.1');
  await once(server,'listening');
  const endpoint = 'http://127.0.0.1:' + server.address().port + '/adqc/upload';
  const roles = {
    report: 'workspace/input/TR(G)-AD-IP999-1-001 Protein Content.docx',
    sop: 'workspace/templates/sop/Protein Content SOP.docx',
    record: 'workspace/templates/sop/Protein Content R01.docx',
    ppt: 'workspace/input/Supplement.pptx',
  };
  try {
    async function post(role, file) {
      return fetch(endpoint,{method:'POST',headers:{
        'x-adqc-upload-role':role,'x-adqc-filename':encodeURIComponent(path.basename(file)),
      },body:await readFile(path.join(fixture,file))});
    }
    const rejected = await post('record', roles.ppt);
    assert.equal(rejected.status,400);
    const files = {};
    for (const [role, file] of Object.entries(roles)) {
      const res = await post(role, file);
      assert.equal(res.status,201);
      files[role] = '@' + (await res.json()).path;
      assert.ok(files[role].startsWith('@workspace/uploads/sop/' + role + '/'));
    }
    return {source_docx:files.report,extra_pptx:files.ppt,sop_template_docx:files.sop,record_template_docx:files.record};
  } finally {
    server.close();
  }
}

export async function runSynthetic({keep = false, onReady, onOpened, onBeforeFinalize, useUpload = false, native} = {}) {
  const directory = await mkdtemp(path.join(tmpdir(), 'cdmo-sop-'));
  const fixture = useUpload ? path.join(directory, 'fixtures') : directory;
  python(['tests/test_cdmo_sop_engine.py', fixture]);
  const client = setup(directory, native);
  const request = native?.request ?? fetch;
  let stream;
  try {
    const assets = await client.call('list_assets', {});
    assert.equal(assets.templates.length, useUpload ? 0 : 2);
    assert.equal(assets.sources.length, useUpload ? 0 : 2);
    const files = useUpload ? await uploadFixture(directory, fixture) : {
      source_docx: assets.sources.find(a => a.type === 'docx').path,
      extra_pptx: assets.sources.find(a => a.type === 'pptx').path,
      sop_template_docx: assets.templates.find(a => a.name.includes('SOP')).path,
      record_template_docx: assets.templates.find(a => a.name.includes('R01')).path,
    };
    const metadata = {project_code:'IP999',sop_doc_no:'SOP(C)-QC-IP999-1-003'};
    if (useUpload) {
      await assert.rejects(client.call('open_session', {...files, ...metadata, source_docx:files.sop_template_docx}), /SOP role/);
      assert.deepEqual(await client.call('list_assets', {}), assets);
    }
    const opened = await client.call('open_session', {...files, ...metadata});
    if (native) assert.ok(opened.dashboard_url.startsWith(native.publicBaseURL + '/cdmo-sop/'));
    else assert.match(opened.dashboard_url, /^http:\/\/127\.0\.0\.1:/);
    await onOpened?.({directory, client, opened});
    const run = {run_id: opened.run_id};
    const events = route(opened.dashboard_url, '/api/events');
    stream = (await request(events)).body.getReader();
    const decoder = new TextDecoder();
    let received = decoder.decode((await stream.read()).value);
    assert.match(received, /connected/);
    const read = await client.call('read_source', {...run, file_alias: 'REPORT', mode: 'table', index_or_range: 1});
    while (!received.includes('source_read')) received += decoder.decode((await stream.read()).value);
    const slides = await client.call('read_source', {...run, file_alias: 'PPT1', mode: 'slide'});
    assert.equal(slides.items[0].notes, 'Speaker note');
    const maps = await client.call('get_template_map', {...run, target: 'all', limit: 32, include_protected: true});
    assert.equal((await client.call('finalize_bundle', run)).status, 'pending_slots');
    await assert.rejects(client.call('get_template_map', run, 'other-owner'), /another session/);
    const protectedSlot = maps.record.slots.find(s => s.protected);
    await assert.rejects(client.call('fill_slot', {
      ...run, target: 'record', slot_id: protectedSlot.slot_id, action: 'missing_manual', missing_reason: 'Protected',
    }), /Protected/);

    const table = maps.sop.slots.find(slot => slot.kind === 'table_list');
    const sourceRefs = read.items.slice(1).map(row => row.source_ref);
    const sample = read.items.slice(1).map(row => row.cells.map(cell => cell.text));
    await client.call('fill_slot', {...run, target: 'sop', slot_id: table.slot_id,
      action: 'fill', content: sample, source_refs: sourceRefs});
    for (const slot of maps.sop.slots.filter(s => !s.protected && !s.default && s !== table)) {
      await client.call('fill_slot', {...run, target: 'sop', slot_id: slot.slot_id,
        action: 'missing_manual', missing_reason: '合成演练待复核 </script> <script>window.untrusted=true</script>'});
    }
    for (const [index, slot] of maps.record.slots.filter(value => value.sync_group).entries()) {
      await client.call('fill_slot', {...run, target: 'record', slot_id: slot.slot_id,
        action: 'fill', linked_sop_slot_id: table.slot_id, linked_sop_cell: [Math.floor(index / 2) + 1, index % 2 + 1]});
    }
    await stream.cancel();
    stream = undefined;
    const resumed = await client.call('open_session', {resume_run_id: run.run_id});
    assert.equal(resumed.resumed, true);
    assert.equal(resumed.dashboard_url, opened.dashboard_url);
    await onBeforeFinalize?.({directory, client, opened});
    const journal = path.join(directory, 'workspace/output/sop', run.run_id, 'events.jsonl');
    const beforeFinalize = await stat(journal, {bigint: true});
    const bundle = await client.call('finalize_bundle', run);
    const afterFinalize = await stat(journal, {bigint: true});
    assert.equal(afterFinalize.ino, beforeFinalize.ino);
    assert.ok(afterFinalize.size > beforeFinalize.size);
    assert.equal(bundle.status, 'draft_needs_review');
    assert.deepEqual(bundle.cross_check_warnings, []);

    const completedLog = await readFile(journal, 'utf8');
    const logged = completedLog
      .trim().split('\n').map(JSON.parse);
    const latest = await request(route(opened.dashboard_url, '/api/state')).then(res => res.json());
    assert.equal(latest.snapshot.last_event_id, logged.length);
    assert.deepEqual(latest.events, logged);
    const resumedStream = (await request(events, {headers: {'Last-Event-ID': String(logged.length - 1)}})).body.getReader();
    try {
      let resumedData = decoder.decode((await resumedStream.read()).value);
      while (!resumedData.includes('bundle_finalized')) resumedData += decoder.decode((await resumedStream.read()).value);
      assert.match(resumedData, new RegExp('id: ' + logged.length + '\\n'));
      assert.doesNotMatch(resumedData, /session_opened/);
      assert.match(resumedData, /"artifacts":\["SOP.docx","R01.docx"/);
      assert.match(resumedData, /"qa":\{"missing":\[/);
    } finally {
      await resumedStream.cancel();
    }

    const html = await readFile(bundle.paths.replay, 'utf8');
    const data = html.match(/window\.__SOP_REPLAY_DATA__=(.*?);<\/script>/s)?.[1];
    assert.deepEqual(JSON.parse(data), latest);
    assert.doesNotMatch(html, /<script\b[^>]*\bsrc=|<link\b[^>]*stylesheet|<script>window.untrusted/);
    for (const id of ['lane-graph', 'slot-tree', 'tab-sop', 'tab-record', 'flight-overlay', 'speed1', 'speed2']) {
      assert.ok(html.includes('id="' + id + '"'));
    }
    const withoutToken = route(opened.dashboard_url, '/api/state');
    withoutToken.searchParams.delete('token');
    assert.equal((await request(withoutToken)).status, 404);
    for (const link of Object.values(bundle.links)) {
      const response = await request(link);
      assert.equal(response.status, 200);
      assert.match(response.headers.get('content-disposition'), /attachment/);
      assert.ok((await response.arrayBuffer()).byteLength);
    }
    python(['tests/sop_case_checks.py', 'bundle', bundle.paths.sop, bundle.paths.record,
      path.join(fixture, 'workspace/templates/sop/Protein Content R01.docx')]);
    await appendFile(journal, '{"seq":');
    const restarted = setup(directory);
    try {
      const restored = await restarted.call('open_session', {resume_run_id: run.run_id});
      assert.equal(restored.status, bundle.status);
      const restoredState = await fetch(route(restored.dashboard_url, '/api/state')).then(res => res.json());
      assert.deepEqual(restoredState, latest);
      assert.equal(await readFile(journal, 'utf8'), completedLog);
    } finally {
      restarted.close();
    }
    await onReady?.({directory, bundle, activeURL: opened.dashboard_url});
    return {directory: keep ? directory : undefined, status: bundle.status, events: logged.length};
  } finally {
    await stream?.cancel();
    client.close();
    if (!keep) await rm(directory, {recursive: true, force: true});
  }
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const values = process.argv.slice(2);
  const realIndex = values.indexOf('--case-dir');
  if (realIndex !== -1) {
    if (!values[realIndex + 1] || values[realIndex + 1].startsWith('--')) throw new Error('--case-dir requires a path');
    console.log(python(['tests/sop_case_checks.py', 'case', path.resolve(values[realIndex + 1])]));
  }
  console.log(JSON.stringify(await runSynthetic({keep: values.includes('--keep')})));
}
