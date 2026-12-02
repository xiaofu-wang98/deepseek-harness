import assert from 'node:assert/strict';
import test from 'node:test';
import {once} from 'node:events';
import {createServer} from 'node:http';
import {Context} from '@deepseek-ai/cordis';
import {WebServer} from '@deepseek-ai/dsh-host-webserver';
import {createBoard} from '../extensions/cdmo-sop/board-server.mjs';
import {apply} from '../extensions/cdmo-review/index.mjs';
import {runSynthetic, setup} from '../scripts/e2e_sop_dry_run.mjs';

test('SOP plug-in runs all six native tools with SSE, resumable state and downloads', {timeout: 30000}, async () => {
  const result = await runSynthetic();
  assert.ok(result.events > 8);
});

test('role-tagged web uploads drive all six SOP tools without input or template staging', {timeout: 30000}, async () => {
  assert.ok((await runSynthetic({useUpload:true})).events > 8);
});

test('review hooks are transparent during SOP and return to review in the same session', async () => {
  const events = new Map();
  const tools = new Map();
  const agent = {id: 'sop-routing', session: {id: 'sop-routing'}, cancel() { throw Error('review timer interrupted SOP'); }};
  apply({on: (event, callback) => events.set(event, callback), tools: {register: tool => tools.set(tool.name, tool)}});
  const step = (turn, text) => events.get('agent/pre-step')({agent, turn, messages: [
    {source: {kind: 'user'}, content: [{type: 'text', text}]},
  ]}, async () => ({kind: 'enter'}));
  const request = () => events.get('agent/request')({agent}, async () => ({maxTokens: 29000}));
  await step(1, '请从报告生成主 SOP 和 R01');
  assert.deepEqual(await request(), {maxTokens: 29000});
  await events.get('agent/turn-stopping')({agent});
  await assert.rejects(tools.get('lightweight_finalize').execute({run_id: 'bad'}, {agent}), /SOP/);
  await step(2, '继续');
  assert.deepEqual(await request(), {maxTokens: 29000});
  await step(3, '请审阅报告');
  assert.equal((await request()).maxTokens, 8192);
  await events.get('agent/turn-stopping')({agent});
  events.get('dispose')();
});

test('unfinished SOP drafts keep short replies, steer within limits and accept explicit review', {timeout: 30000}, async () => {
  const step = (client, turn, text) => client.hooks.get('agent/pre-step')({agent: client.agent(), turn, messages: [
    {source: {kind: 'user'}, content: [{type: 'text', text}]},
  ]}, () => {});
  const stop = client => client.hooks.get('agent/turn-stopping')({agent: client.agent()});
  const messages = [];
  const lastText = () => messages.at(-1).content[0].text;
  await runSynthetic({
    onOpened: async ({client, opened, directory}) => {
      client.agent().steer = message => messages.push(message);
      for (const [index, reply] of ['用第二个', '按 PPT 流速', '确认'].entries()) {
        step(client, index + 1, reply);
        stop(client);
        assert.match(lastText(), /sop_fill_slot/);
        assert.ok(lastText().includes(opened.run_id));
      }
      assert.equal(messages.length, 3);
      stop(client);
      stop(client);
      assert.equal(messages.length, 4);
      step(client, 4, '/review，请审阅报告');
      stop(client);
      assert.equal(messages.length, 4);
      await assert.rejects(client.call('get_template_map', {run_id: opened.run_id}), /审阅/);
      step(client, 5, '恢复 SOP 草稿');

      const bounded = setup(directory, {maxCalls: 1});
      try {
        const resume = {resume_run_id: opened.run_id};
        step(bounded, 1, '/sop');
        await bounded.call('open_session', resume);
        bounded.agent().steer = () => assert.fail('Exhausted budget must prevent automatic steering');
        stop(bounded);
        await assert.rejects(bounded.call('open_session', resume), /预算/);
        step(bounded, 2, '确认');
        assert.equal((await bounded.call('open_session', resume)).resumed, true);
      } finally {
        bounded.close();
      }
    },
    onBeforeFinalize({client}) {
      stop(client);
      assert.match(lastText(), /sop_finalize_bundle/);
    },
  });
});

test('native DSH routes require host credentials and a run token for state, SSE and downloads',
  {timeout: 30000}, async () => {
    let route;
    const services = {
      webServer: {register(value) {
        assert.equal(route, undefined);
        assert.equal(value.kind, 'prefix');
        assert.equal(value.path, '/cdmo-sop');
        route = value;
        return () => { route = undefined; };
      }},
      connection: {requestRejection(req) {
        return req.headers.cookie === 'dsh-test=authenticated' ? null : 401;
      }},
    };
    const server = createServer((req, res) => {
      const prefix = '/enterprise';
      if (!route || !req.url.startsWith(prefix + route.path)) {
        res.writeHead(404).end();
        return;
      }
      req.url = req.url.slice(prefix.length);
      return route.handler(req, res);
    });
    server.listen(0, '127.0.0.1');
    await once(server, 'listening');
    const request = (url, options = {}) => fetch(url, {
      ...options, headers: {...options.headers, Cookie: 'dsh-test=authenticated'},
    });
    const publicBaseURL = 'http://127.0.0.1:' + server.address().port + '/enterprise';
    try {
      await runSynthetic({native: {services, publicBaseURL, request},
        onOpened: async ({opened}) => {
          const url = new URL(opened.dashboard_url);
          assert.equal((await fetch(url)).status, 401);
          const page = await request(url);
          assert.equal(page.status, 200);
          assert.match(await page.text(), /src="app\.js"/);
          assert.equal((await request(new URL('app.js', url))).status, 200);
          const events = new URL('api/events', url);
          events.search = url.search;
          assert.equal((await fetch(events)).status, 401);
          events.searchParams.set('token', 'wrong');
          assert.equal((await request(events)).status, 404);
        },
        onReady: async ({bundle}) => {
          assert.equal((await fetch(bundle.links.sop)).status, 401);
          const link = new URL(bundle.links.record);
          link.searchParams.delete('token');
          assert.equal((await request(link)).status, 404);
        },
      });
      assert.equal(route, undefined);
    } finally {
      server.close();
    }
  });

test('Cordis preset instances share one route on the actual DSH WebServer', async () => {
  const host = new Context();
  const web = await host.plugin(WebServer, {host: '127.0.0.1', port: 0, compression: 'gzip'});
  const auth = {requestRejection: () => null};
  const ctx = {get: key => key === 'connection' ? auth : host.get(key)};
  const first = createBoard('unused', {ctx});
  const second = createBoard('unused', {ctx});
  try {
    first.mount();
    second.mount();
    const url = 'http://127.0.0.1:' + host.get('webServer').port + '/cdmo-sop/';
    assert.equal((await fetch(url)).status, 200);
    first.close();
    assert.equal((await fetch(url)).status, 200);
    second.close();
    assert.equal((await fetch(url)).status, 404);
  } finally {
    first.close();
    second.close();
    await web.dispose();
  }
});
