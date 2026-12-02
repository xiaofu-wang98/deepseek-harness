import {randomBytes, timingSafeEqual} from 'node:crypto';
import {appendFile, readFile, rename, stat, truncate, writeFile} from 'node:fs/promises';
import {createServer} from 'node:http';
import path from 'node:path';
import {fileURLToPath} from 'node:url';

const hostBoards = new WeakMap();
const nativePrefix = '/cdmo-sop';
const ui = fileURLToPath(new URL('./ui/', import.meta.url));
const assets = {
  '/': ['index.html', 'text/html; charset=utf-8'],
  '/app.js': ['app.js', 'text/javascript; charset=utf-8'],
  '/styles.css': ['styles.css', 'text/css; charset=utf-8'],
};
const artifacts = {
  'SOP.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  'R01.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  'sop-visual-report.html': 'text/html; charset=utf-8',
};
const secure = {
  'Cache-Control': 'no-store',
  'Referrer-Policy': 'no-referrer',
  'X-Content-Type-Options': 'nosniff',
};
const liveCsp = "default-src 'none'; script-src 'self'; style-src 'self'; connect-src 'self'; base-uri 'none'; frame-ancestors 'none'";
const matches = (actual, expected) => {
  const supplied = Buffer.from(actual ?? '');
  const key = Buffer.from(expected);
  return supplied.length === key.length && timingSafeEqual(supplied, key);
};

async function atomicWrite(destination, data) {
  const temporary = destination + '.' + randomBytes(8).toString('hex') + '.tmp';
  await writeFile(temporary, data, {encoding: 'utf8'});
  try {
    await rename(temporary, destination);
  } catch (error) {
    const {unlink} = await import('node:fs/promises');
    await unlink(temporary).catch(() => {});
    throw error;
  }
}

function inlineJson(data) {
  return JSON.stringify(data).replace(/[<&\u2028\u2029]/g, c => '\\u' + c.charCodeAt(0).toString(16).padStart(4, '0'));
}

export async function exportOfflineHtml(folder, snapshot, events) {
  const [markup, stylesheet, script] = await Promise.all(
    ['index.html', 'styles.css', 'app.js'].map(name => readFile(path.join(ui, name), 'utf8')),
  );
  const html = markup
    .replace('<link rel="stylesheet" href="styles.css">', () => '<style>' + stylesheet + '</style>')
    .replace('<script type="module" src="app.js"></script>',
      () => '<script>window.__SOP_REPLAY_DATA__=' + inlineJson({snapshot, events}) +
        ';</script><script type="module">' + script + '</script>');
  const destination = path.join(folder, 'sop-visual-report.html');
  await atomicWrite(destination, html);
  return destination;
}

function emit(res, event) {
  if (!res.write('id: ' + event.seq + '\ndata: ' + JSON.stringify(event) + '\n\n')) {
    // A stalled client reconnects using Last-Event-ID.
    res.end();
    return false;
  }
  return true;
}

async function appendEvents(destination, prior, fresh, recover) {
  let pending = fresh;
  if (recover) {
    const events = [...prior, ...fresh];
    const existing = await readFile(destination).catch(error => {
      if (error.code === 'ENOENT') return Buffer.alloc(0);
      throw error;
    });
    let offset = 0;
    let cursor = 0;
    for (let end; (end = existing.indexOf(10, offset)) >= 0; offset = end + 1) {
      const expected = events[cursor];
      if (!expected || existing.subarray(offset, end).toString('utf8') !== JSON.stringify(expected)) break;
      cursor++;
    }
    if (offset !== existing.length) await truncate(destination, offset);
    pending = events.slice(cursor);
  }
  if (pending.length) {
    await appendFile(destination, pending.map(event => JSON.stringify(event) + '\n').join(''), 'utf8');
  }
}

function nativeBoard(ctx, board) {
  const host = ctx?.get ? ctx.get('webServer') : ctx?.webServer;
  if (!host) return;
  // Cordis returns a new service proxy per caller. The route is shared by its underlying host.
  const identity = host[Symbol.for('cordis.original')] ?? host;
  board.rejectRequest = req => {
    const auth = ctx.get ? ctx.get('connection') : ctx.connection;
    return typeof auth?.requestRejection === 'function' ? auth.requestRejection(req) : 403;
  };
  let registration = hostBoards.get(identity);
  if (!registration) {
    const boards = new Set();
    const dispose = host.register({kind: 'prefix', path: nativePrefix, async handler(req, res) {
      const url = new URL(req.url, 'http://dsh.internal');
      const route = url.pathname.slice(nativePrefix.length);
      const first = boards.values().next().value;
      const destination = Object.hasOwn(assets, route) ? first : [...boards].find(unit => unit.authorize(url));
      const secured = destination ?? first;
      const rejected = secured ? secured.rejectRequest(req) : 403;
      if (rejected) {
        res.writeHead(rejected, secure).end();
        return;
      }
      if (url.pathname === nativePrefix) {
        res.writeHead(308, {...secure, Location: './cdmo-sop/' + url.search}).end();
        return;
      }
      if (!destination) {
        res.writeHead(404, secure).end();
        return;
      }
      await destination.handle(req, res, url, route);
    }});
    registration = {boards, dispose};
    hostBoards.set(identity, registration);
  }
  registration.boards.add(board);
  return () => {
    registration.boards.delete(board);
    if (!registration.boards.size) {
      registration.dispose();
      hostBoards.delete(identity);
    }
  };
}

export function createBoard(store, {ctx, publicBase} = {}) {
  const runs = new Map();
  const sockets = new Set();
  let origin;
  let starting;
  let server;
  let unmount;
  let deployment;
  function authorize(url) {
    const run = runs.get(url.searchParams.get('run_id'));
    return run && matches(url.searchParams.get('token'), run.token) ? run : null;
  }

  function sendEvent(res, run, event) {
    return emit(res, event.type === 'bundle_finalized'
      ? {...event, qa: run.snapshot.qa, artifacts: run.snapshot.artifacts} : event);
  }

  async function handle(req, res, url, route) {
    try {
      if (req.method !== 'GET') {
        res.writeHead(405, secure).end();
        return;
      }
      if (Object.hasOwn(assets, route)) {
        const [name, mime] = assets[route];
        const contents = await readFile(path.join(ui, name));
        res.writeHead(200, {...secure, 'Content-Type': mime, 'Content-Security-Policy': liveCsp}).end(contents);
        return;
      }
      const id = url.searchParams.get('run_id');
      const run = authorize(url);
      if (!run) {
        res.writeHead(404, secure).end();
        return;
      }
      if (route === '/api/state') {
        res.writeHead(200, {...secure, 'Content-Type': 'application/json; charset=utf-8'})
          .end(JSON.stringify({snapshot: run.snapshot, events: run.events}));
      } else if (route === '/api/events') {
        const cursor = Number(req.headers['last-event-id'] || url.searchParams.get('after') || '0');
        if (!Number.isSafeInteger(cursor) || cursor < 0) {
          res.writeHead(400, secure).end();
          return;
        }
        res.writeHead(200, {...secure, 'Content-Type': 'text/event-stream; charset=utf-8',
          Connection: 'keep-alive', 'X-Accel-Buffering': 'no'});
        res.flushHeaders();
        res.write(': connected\n\n');
        for (const event of run.events.slice(cursor)) if (!sendEvent(res, run, event)) return;
        run.clients.add(res);
        const heartbeat = setInterval(() => {
          if (!res.write(': heartbeat\n\n')) res.end();
        }, 15000);
        heartbeat.unref();
        res.on('close', () => {
          run.clients.delete(res);
          clearInterval(heartbeat);
        });
      } else if (route.startsWith('/download/')) {
        const name = route.slice('/download/'.length);
        if (!Object.hasOwn(artifacts, name) || !run.published?.has(name)) {
          res.writeHead(404, secure).end();
          return;
        }
        const data = await readFile(path.join(store, id, name));
        res.writeHead(200, {...secure, 'Content-Type': artifacts[name],
          'Content-Disposition': 'attachment; filename="' + name + '"',
          'Content-Security-Policy': "sandbox; default-src 'none'"}).end(data);
      } else {
        res.writeHead(404, secure).end();
      }
    } catch {
      if (!res.headersSent) res.writeHead(500, secure);
      res.end();
    }
  }
  const unit = {authorize, handle};

  function mount() {
    if (!deployment) {
      unmount = nativeBoard(ctx, unit);
      if (unmount) deployment = 'native';
    }
  }

  function start() {
    mount();
    deployment ??= 'local';
    if (deployment === 'native') return Promise.resolve();
    if (starting) return starting;
    server = createServer((req, res) => {
      if (!origin || req.headers.host !== new URL(origin).host || (req.headers.origin && req.headers.origin !== origin)) {
        res.writeHead(403, secure).end();
        return;
      }
      const url = new URL(req.url, origin);
      return handle(req, res, url, url.pathname);
    });
    server.on('connection', socket => {
      sockets.add(socket);
      socket.on('close', () => sockets.delete(socket));
    });
    starting = new Promise((resolve, reject) => {
      server.once('error', reject);
      server.listen(0, '127.0.0.1', () => {
        server.removeListener('error', reject);
        server.unref();
        origin = 'http://127.0.0.1:' + server.address().port;
        resolve();
      });
    }).catch(error => {
      starting = undefined;
      throw error;
    });
    return starting;
  }

  function urlFor(id, route) {
    const query = new URLSearchParams({run_id: id, token: runs.get(id).token});
    const base = deployment === 'native' ? (publicBase?.replace(/\/$/, '') ?? '') + nativePrefix : origin;
    return base + route + '?' + query;
  }

  async function update(snapshot, fresh) {
    const id = snapshot.run_id;
    if (!/^[a-f0-9]{24}$/.test(id)) throw new Error('Invalid SOP run ID');
    const run = runs.get(id) ?? {token: randomBytes(24).toString('hex'), events: [], clients: new Set()};
    runs.set(id, run);
    if (!run.snapshot || run.snapshot.last_event_id < snapshot.last_event_id) {
      if (run.events.length + fresh.length !== snapshot.last_event_id || fresh.some((event, index) =>
        event.seq !== run.events.length + index + 1)) throw new Error('Non-contiguous SOP event checkpoint');
      const folder = path.join(store, id);
      const journal = path.join(folder, 'events.jsonl');
      const recover = !run.snapshot || run.recoverJournal;
      run.recoverJournal = true;
      await appendEvents(journal, run.events, fresh, recover);
      const decisions = snapshot.decisions ?? run.snapshot.decisions;
      if (!snapshot.decisions) {
        for (const {type, target, slot_id, seq, time, label, ...change} of fresh) {
          if (type === 'slot_updated') decisions[target][slot_id] = change;
        }
      }
      const {qa, ...data} = snapshot;
      const published = qa ? ['SOP.docx', ...(data.templates?.record || run.snapshot?.templates.record ? ['R01.docx'] : []),
        'sop-visual-report.html'] : [];
      const publicQa = qa ? {missing: qa.missing, cross_check_warnings: qa.cross_check_warnings} : null;
      const next = {...run.snapshot, ...data, decisions, qa: publicQa, artifacts: published};
      if (qa) {
        // Recover the replay after a failed write or an interrupted finalize before announcing completion.
        await Promise.all(published.slice(0, -1).map(name => stat(path.join(folder, name))));
        run.report = await exportOfflineHtml(folder, next, [...run.events, ...fresh]);
        run.published = new Set(published);
      }
      run.recoverJournal = false;
      for (const event of fresh) run.events.push(event);
      run.snapshot = next;
      for (const event of fresh) for (const client of run.clients) {
        sendEvent(client, run, event);
      }
    }
    await start();
    return urlFor(id, '/');
  }

  function publication(id) {
    const run = runs.get(id);
    return {
      report: run.report,
      links: {
        sop: urlFor(id, '/download/SOP.docx'),
        ...(run.published?.has('R01.docx') ? {record: urlFor(id, '/download/R01.docx')} : {}),
        replay: urlFor(id, '/download/sop-visual-report.html'),
      },
    };
  }

  return {
    mount,
    update,
    publication,
    cursor: id => runs.get(id)?.events.length ?? 0,
    close() {
      for (const socket of sockets) socket.destroy();
      server?.close();
      unmount?.();
      for (const run of runs.values()) for (const client of run.clients) client.end();
      runs.clear();
    },
  };
}
