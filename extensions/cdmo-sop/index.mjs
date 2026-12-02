import {spawn} from 'node:child_process';
import {createInterface} from 'node:readline';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {defineTool} from '@deepseek-ai/dsh-tools';
import {createBoard} from './board-server.mjs';
import {descriptions, schemas} from './schemas.mjs';

export const name = 'cdmo-sop';
export const inject = ['tools'];
const root = fileURLToPath(new URL('../../', import.meta.url));
const modes = new WeakMap();

const sopIntent = /(?:起草|撰写|生成|编制|草拟|制作|续写|恢复).{0,30}(?:SOP|R01|标准操作规程|检验记录)|(?:SOP|R01).{0,12}(?:草稿|撰写|生成)|(?:draft|generate|write|resume)\b.{0,35}\b(?:SOP|R01)\b/i;
const reviewIntent = /审阅|审核|复审|续审|review\b|audit\b/i;

export function classifyTurn(agent, messages, turn) {
  const key = agent.session;
  const user = messages?.filter(message => message.source?.kind === 'user').at(-1);
  if (!user || modes.get(key)?.turn === turn) return;
  const content = user.content;
  const text = typeof content === 'string' ? content : (content ?? []).filter(block => block.type === 'text')
    .map(block => block.text).join(' ');
  let mode = modes.get(key)?.mode;
  if (sopIntent.test(text) || /^\s*\/sop\b/i.test(text)) mode = 'sop';
  else if (reviewIntent.test(text) || /^\s*\/review\b/i.test(text)) mode = 'review';
  else if (!/^\s*(继续|接着|恢复|continue|resume)\b|^\s*(继续|接着|恢复)\s*[。！!]?\s*$/i.test(text)) mode = 'review';
  modes.set(key, {mode, turn});
}

export function inSopMode(agent) {
  return modes.get(agent.session)?.mode === 'sop';
}

function setMode(agent) {
  modes.set(agent.session, {...modes.get(agent.session), mode: 'sop'});
}

function createWorker(workspaceRoot) {
  let child;
  let request;
  let idle;
  let queue = Promise.resolve();

  function stop() {
    const previous = child;
    child = undefined;
    clearTimeout(idle);
    if (previous) previous.kill();
  }

  function start() {
    if (child) return child;
    const active = spawn(process.env.CDMO_PYTHON || 'python', ['-m', 'src.cdmo_sop.worker'], {
      cwd: root, stdio: ['pipe', 'pipe', 'pipe'], windowsHide: true,
      env: {...process.env, PYTHONUTF8: '1', CDMO_SOP_WORKSPACE_ROOT: workspaceRoot},
    });
    child = active;
    active.stderr.resume();
    const output = createInterface({input: active.stdout});
    function settled(error, answer) {
      if (active !== child || !request) return;
      const current = request;
      request = undefined;
      clearTimeout(current.timeout);
      if (error) current.reject(error);
      else current.resolve(answer);
      idle = setTimeout(stop, 60_000).unref();
    }
    output.on('line', line => {
      try {
        const reply = JSON.parse(line);
        settled(reply.ok ? undefined : new Error(reply.error), reply);
      } catch {
        settled(new Error('Malformed SOP worker response'));
        stop();
      }
    });
    const failed = (message) => {
      if (active !== child) return;
      settled(new Error(message));
      stop();
    };
    active.on('close', () => failed('SOP worker stopped before completing its request'));
    active.on('error', () => failed('Unable to start SOP Python worker'));
    active.stdin.on('error', () => failed('Unable to write to SOP Python worker'));
    active.unref();
    for (const stream of [active.stdin, active.stdout, active.stderr]) stream.unref?.();
    return active;
  }

  function call(tool, args, owner, event_after = 0) {
    const result = queue.catch(() => {}).then(() => new Promise((resolve, reject) => {
      clearTimeout(idle);
      const active = start();
      const timeout = setTimeout(() => {
        request = undefined;
        stop();
        reject(new Error('SOP worker request timed out; resume this run to continue'));
      }, 90_000);
      request = {reject, resolve, timeout};
      active.stdin.write(JSON.stringify({tool, args, owner, event_after}) + '\n');
    }));
    queue = result;
    return result;
  }

  return {
    call,
    close() {
      if (request) {
        clearTimeout(request.timeout);
        request.reject(new Error('SOP plug-in disposed'));
        request = undefined;
      }
      stop();
    },
  };
}

function openBrowser(url) {
  const launch = process.platform === 'win32' ? ['rundll32.exe', 'url.dll,FileProtocolHandler', url]
    : process.platform === 'darwin' ? ['open', url] : ['xdg-open', url];
  const processHandle = spawn(launch[0], launch.slice(1), {stdio: 'ignore', windowsHide: true, detached: true});
  processHandle.on('error', () => {});
  processHandle.unref();
}

export function apply(ctx, options = {}) {
  const workspaceRoot = options.workspaceRoot ?? root;
  const worker = createWorker(workspaceRoot);
  const board = createBoard(path.join(workspaceRoot, 'workspace/output/sop'));
  const announced = new Set();
  let ordered = Promise.resolve();
  let disposed = false;

  ctx.on?.('dispose', () => {
    disposed = true;
    worker.close();
    board.close();
  });

  for (const [name, parameters] of Object.entries(schemas)) {
    ctx.tools.register(defineTool({
      name, description: descriptions[name], parameters,
      output: {schema: {type: 'string'}, render: (_args, value) => [{type: 'text', text: value}]},
      execute(args, {agent}) {
        if (!agent?.session) throw new Error('Owning agent required');
        for (const key of Object.keys(args)) {
          if (!Object.hasOwn(parameters, key)) throw new Error('Unexpected SOP argument: ' + key);
        }
        setMode(agent);
        const next = ordered.catch(() => {}).then(async () => {
          if (disposed) throw new Error('SOP plug-in disposed');
          const eventCursor = board.cursor(args.run_id ?? args.resume_run_id);
          const reply = await worker.call(name, args, String(agent.session.id ?? agent.id), eventCursor);
          const output = reply.result;
          if (!reply.snapshot) return JSON.stringify(output);
          const id = reply.snapshot.run_id;
          let dashboard;
          try {
            dashboard = await board.update(reply.snapshot, reply.new_events);
          } catch (error) {
            if (name === 'sop_finalize_bundle' && output.paths) throw error;
            return JSON.stringify({...output, dashboard_warning: '本机看板暂不可用，草稿已保存。'});
          }
          if (name === 'sop_open_session') {
            output.dashboard_url = dashboard;
            if (!announced.has(id) && options.autoOpen !== false && process.env.CDMO_SOP_NO_BROWSER !== '1') {
              announced.add(id);
              openBrowser(dashboard);
            }
          }
          if (name === 'sop_finalize_bundle' && output.paths) {
            const published = await board.publish(id, output.paths);
            output.paths.replay = published.report;
            output.links = published.links;
            output.dashboard_url = dashboard;
          }
          return JSON.stringify(output);
        });
        ordered = next;
        return next;
      },
    }));
  }
}
