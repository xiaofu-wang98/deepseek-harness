import {randomBytes, timingSafeEqual} from 'node:crypto';
import {readFile, rename, writeFile} from 'node:fs/promises';
import {createServer} from 'node:http';
import path from 'node:path';
import {fileURLToPath} from 'node:url';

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
    .replace('<link rel="stylesheet" href="/styles.css">', () => '<style>' + stylesheet + '</style>')
    .replace('<script type="module" src="/app.js"></script>',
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

export function createBoard(store) {
  const runs = new Map();
  const sockets = new Set();
  let origin;
  let starting;
  const server = createServer(async (req, res) => {
    try {
      if (req.method !== 'GET') {
        res.writeHead(405, secure).end();
        return;
      }
      if (!origin || req.headers.host !== new URL(origin).host || (req.headers.origin && req.headers.origin !== origin)) {
        res.writeHead(403, secure).end();
        return;
      }
      const url = new URL(req.url, origin);
      if (Object.hasOwn(assets, url.pathname)) {
        const [name, mime] = assets[url.pathname];
        const contents = await readFile(path.join(ui, name));
        res.writeHead(200, {...secure, 'Content-Type': mime, 'Content-Security-Policy': liveCsp}).end(contents);
        return;
      }
      const id = url.searchParams.get('run_id');
      const run = runs.get(id);
      if (!run || !matches(url.searchParams.get('token'), run.token)) {
        res.writeHead(404, secure).end();
        return;
      }
      if (url.pathname === '/api/state') {
        res.writeHead(200, {...secure, 'Content-Type': 'application/json; charset=utf-8'})
          .end(JSON.stringify({snapshot: run.snapshot, events: run.events}));
      } else if (url.pathname === '/api/events') {
        const cursor = Number(req.headers['last-event-id'] || url.searchParams.get('after') || '0');
        if (!Number.isSafeInteger(cursor) || cursor < 0) {
          res.writeHead(400, secure).end();
          return;
        }
        res.writeHead(200, {...secure, 'Content-Type': 'text/event-stream; charset=utf-8',
          Connection: 'keep-alive', 'X-Accel-Buffering': 'no'});
        res.flushHeaders();
        res.write(': connected\n\n');
        for (const event of run.events.slice(cursor)) if (!emit(res, event)) return;
        run.clients.add(res);
        const heartbeat = setInterval(() => {
          if (!res.write(': heartbeat\n\n')) res.end();
        }, 15000);
        heartbeat.unref();
        res.on('close', () => {
          run.clients.delete(res);
          clearInterval(heartbeat);
        });
      } else if (url.pathname.startsWith('/download/')) {
        const name = url.pathname.slice('/download/'.length);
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
  });
  server.on('connection', socket => {
    sockets.add(socket);
    socket.on('close', () => sockets.delete(socket));
  });

  function start() {
    if (!starting) {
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
    }
    return starting;
  }

  function urlFor(id, route) {
    const query = new URLSearchParams({run_id: id, token: runs.get(id).token});
    return origin + route + '?' + query;
  }

  async function update(snapshot, fresh) {
    const id = snapshot.run_id;
    if (!/^[a-f0-9]{24}$/.test(id)) throw new Error('Invalid SOP run ID');
    const run = runs.get(id) ?? {token: randomBytes(24).toString('hex'), events: [], clients: new Set()};
    if (!run.snapshot || run.snapshot.last_event_id < snapshot.last_event_id) {
      const events = [...run.events, ...fresh];
      if (events.length !== snapshot.last_event_id || fresh.some((event, index) =>
        event.seq !== run.events.length + index + 1)) throw new Error('Non-contiguous SOP event checkpoint');
      const lineLog = events.map(event => JSON.stringify(event)).join('\n') + '\n';
      await atomicWrite(path.join(store, id, 'events.jsonl'), lineLog);
      const decisions = snapshot.decisions ?? run.snapshot.decisions;
      if (!snapshot.decisions) {
        for (const {type, target, slot_id, seq, time, label, ...change} of fresh) {
          if (type === 'slot_updated') decisions[target][slot_id] = change;
        }
      }
      run.events = events;
      run.snapshot = {...run.snapshot, ...snapshot, decisions};
      for (const event of fresh) for (const client of run.clients) emit(client, event);
    }
    runs.set(id, run);
    await start();
    return urlFor(id, '/');
  }

  async function publish(id, paths) {
    const {snapshot, events} = runs.get(id);
    const report = await exportOfflineHtml(path.join(store, id), snapshot, events);
    const names = ['SOP.docx', ...(paths.record ? ['R01.docx'] : []), 'sop-visual-report.html'];
    runs.get(id).published = new Set(names);
    return {
      report,
      links: {
        sop: urlFor(id, '/download/SOP.docx'),
        ...(paths.record ? {record: urlFor(id, '/download/R01.docx')} : {}),
        replay: urlFor(id, '/download/sop-visual-report.html'),
      },
    };
  }

  return {
    update,
    publish,
    cursor: id => runs.get(id)?.events.length ?? 0,
    close() {
      for (const socket of sockets) socket.destroy();
      server.close();
      runs.clear();
    },
  };
}
