import {spawn} from 'node:child_process';
import {createInterface} from 'node:readline';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {defineTool} from '@deepseek-ai/dsh-tools';
import {createUserMessage} from '@deepseek-ai/dsh-llm';
import {createBoard} from './board-server.mjs';
import {descriptions, schemas} from './schemas.mjs';

export const name = 'cdmo-sop';
export const inject = ['tools'];
const root = fileURLToPath(new URL('../../', import.meta.url));
const modes = new WeakMap();

const sopIntent = /(?:起草|撰写|生成|编制|草拟|制作|续写|恢复).{0,30}(?:SOP|R01|标准操作规程|检验记录)|(?:SOP|R01).{0,12}(?:草稿|撰写|生成)|(?:draft|generate|write|resume)\b.{0,35}\b(?:SOP|R01)\b/i;
const reviewIntent = /(?:请|帮我|我要|开始|切回|切换到|继续|重新|改为)\s*(?:审阅|审核|复审|续审|review\b|audit\b)|^\s*(?:审阅|审核|复审|续审)(?:\s|[。！!]|报告|文件|任务|$)|^\s*(?:review|audit)\b/i;

export function classifyTurn(agent, messages, turn) {
  const key = agent.session;
  const previous = modes.get(key);
  if (previous && previous.turn === turn) return;
  const user = messages?.filter(message => message.source?.kind === 'user').at(-1);
  if (!user) return;
  const content = user.content;
  const text = typeof content === 'string' ? content : (content ?? []).filter(block => block.type === 'text')
    .map(block => block.text).join(' ');
  let mode = previous?.mode ?? 'review';
  if (/^\s*\/review\b/i.test(text)) mode = 'review';
  else if (sopIntent.test(text) || /^\s*\/sop\b/i.test(text)) mode = 'sop';
  else if (reviewIntent.test(text)) mode = 'review';
  else if (mode !== 'sop' || (!previous?.draft && !/^\s*(继续|接着|恢复|continue\b|resume\b)/i.test(text))) mode = 'review';
  modes.set(key, {...previous, mode, turn, started: Date.now(), calls: 0, idleStops: 0, lastPending: undefined});
}

export function inSopMode(agent) {
  return modes.get(agent.session)?.mode === 'sop';
}

function setMode(agent) {
  modes.set(agent.session, {...modes.get(agent.session), mode: 'sop'});
}

function createWorker(workspaceRoot, options) {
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
    const active = spawn(options.python || process.env.CDMO_PYTHON || 'python', ['-m', 'src.cdmo_sop.worker'], {
      cwd: root, stdio: ['pipe', 'pipe', 'pipe'], windowsHide: true,
      env: {...process.env, PYTHONUTF8: '1', CDMO_SOP_WORKSPACE_ROOT: workspaceRoot,
        ...(options.rulesPath ? {CDMO_SOP_RULES_PATH: path.resolve(options.rulesPath)} : {})},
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
  options ??= {};
  const workspaceRoot = path.resolve(options.workspaceRoot || process.env.CDMO_WORKSPACE_ROOT || root);
  const worker = createWorker(workspaceRoot, options);
  const board = createBoard(path.join(workspaceRoot, 'workspace/output/sop'), {
    ctx, publicBase: options.publicBaseURL || process.env.CDMO_SOP_PUBLIC_BASE_URL,
  });
  const autoOpen = options.autoOpen ?? (process.env.CDMO_SOP_AUTO_OPEN_BROWSER === '1');
  const limit = (value, fallback) => Number.isFinite(Number(value)) && Number(value) >= 0 ? Number(value) : fallback;
  const maxCalls = limit(options.maxCalls ?? process.env.CDMO_SOP_CALLS, 300);
  const maxMillis = 1000 * limit(options.maxSeconds ?? process.env.CDMO_SOP_SECONDS, 1200);
  const budgetLeft = state => state.calls < maxCalls && Date.now() - state.started < maxMillis;

  function onTurnStopping(agent) {
    const state = modes.get(agent.session);
    if (!inSopMode(agent) || !state.draft || !budgetLeft(state) || !agent.steer) return;
    state.idleStops = state.pending === state.lastPending ? state.idleStops + 1 : 0;
    state.lastPending = state.pending;
    if (state.idleStops >= 2) return;
    const text = state.pending
      ? `SOP 草稿仍有 ${state.pending} 个未闭环槽位。下一响应从当前 run_id=${state.run} 的槽位图继续，用 sop_read_source 取证并用 sop_fill_slot 保存。缺项按规则标记 missing_manual。`
      : `SOP 槽位已经闭环。下一响应调用 sop_finalize_bundle，run_id=${state.run}。`;
    agent.steer(createUserMessage({content: [{type: 'text', text}], source: {kind: 'plugin', plugin: name}}));
  }
  if (!options.managedByReview) {
    ctx.on?.('agent/pre-step', ({agent, messages, turn}, next) => {
      classifyTurn(agent, messages, turn);
      return next();
    });
    ctx.on?.('agent/turn-stopping', ({agent}) => onTurnStopping(agent));
  }
  const announced = new Set();
  let ordered = Promise.resolve();
  let disposed = false;

  function close() {
    disposed = true;
    worker.close();
    board.close();
  }
  if (!options.managedByReview) ctx.on?.('dispose', close);
  board.mount();

  for (const [name, parameters] of Object.entries(schemas)) {
    ctx.tools.register(defineTool({
      name, description: descriptions[name], parameters,
      output: {schema: {type: 'string'}, render: (_args, value) => [{type: 'text', text: value}]},
      execute(args, {agent}) {
        if (!agent?.session) throw new Error('Owning agent required');
        for (const key of Object.keys(args)) {
          if (!Object.hasOwn(parameters, key)) throw new Error('Unexpected SOP argument: ' + key);
        }
        if (modes.get(agent.session)?.mode === 'review') {
          throw new Error('当前任务为审阅。请先发送 /sop 或明确要求编制 SOP。');
        }
        setMode(agent);
        const state = modes.get(agent.session);
        state.started ??= Date.now();
        state.calls ??= 0;
        if (!budgetLeft(state)) throw new Error('本轮 SOP 工具预算已用完。可在本会话继续草稿。');
        state.calls++;
        const next = ordered.catch(() => {}).then(async () => {
          if (disposed) throw new Error('SOP plug-in disposed');
          const eventCursor = board.cursor(args.run_id ?? args.resume_run_id);
          const reply = await worker.call(name, args, String(agent.session.id ?? agent.id), eventCursor);
          const output = reply.result;
          if (!reply.snapshot) return JSON.stringify(output);
          const id = reply.snapshot.run_id;
          state.run = id;
          state.draft = reply.snapshot.status === 'draft';
          state.pending = Object.values(reply.snapshot.counts).reduce((total, counts) => total + counts.pending, 0);
          let dashboard;
          try {
            dashboard = await board.update(reply.snapshot, reply.new_events);
          } catch (error) {
            if (name === 'sop_finalize_bundle' && output.paths) throw error;
            return JSON.stringify({...output, dashboard_warning: '本机看板暂不可用，草稿已保存。'});
          }
          if (name === 'sop_open_session') {
            output.dashboard_url = dashboard;
            if (!announced.has(id) && autoOpen && /^https?:\/\//i.test(dashboard)) {
              announced.add(id);
              openBrowser(dashboard);
            }
          }
          if (!state.draft && (name === 'sop_finalize_bundle' || name === 'sop_open_session')) {
            const published = board.publication(id);
            if (output.paths) output.paths.replay = published.report;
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
  return {onTurnStopping, close};
}
