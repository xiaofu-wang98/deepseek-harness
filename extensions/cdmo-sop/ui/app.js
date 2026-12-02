(() => {
  'use strict';

  const by = id => document.getElementById(id);
  const colors = ['#0e94bc', '#3974c4', '#138461', '#7850c2'];
  const stateNames = {filled: '已填', missing: '待补录', kept: '保留', protected: '现场保护', pending: '待处理'};
  const actions = {fill: 'filled', missing_manual: 'missing', keep_template: 'kept'};
  const reduceMotion = matchMedia('(prefers-reduced-motion: reduce)');
  const offline = window.__SOP_REPLAY_DATA__;
  const runQuery = new URLSearchParams(location.search);
  const artifactLabels = {'SOP.docx': '下载主 SOP', 'R01.docx': '下载 R01', 'sop-visual-report.html': '下载离线回放报告'};
  function endpoint(route, args = runQuery) {
    const url = new URL(route, location.href);
    url.search = args.toString();
    return url;
  }
  const sources = new Map();
  const records = [];
  const flights = [];
  const openSlots = new Set();
  const closedGroups = new Set();
  const activeFlights = new Set();
  let snapshot;
  let decisions = {};
  let last = 0;
  let active = 'sop';
  let filter = 'all';
  let recording;
  let speed = 1;
  let duringPlayback = false;
  let playbackToken = 0;
  let animationTimer;

  function node(tag, text, className) {
    const value = document.createElement(tag);
    if (text) value.textContent = text;
    if (className) value.className = className;
    return value;
  }

  function svg(tag, attrs) {
    const value = document.createElementNS('http://www.w3.org/2000/svg', tag);
    for (const [name, content] of Object.entries(attrs)) value.setAttribute(name, content);
    return value;
  }

  function connection(name, status) {
    by('connection').textContent = name;
    by('connection').dataset.status = status;
  }

  function statusFor(slot, target) {
    return slot.protected ? 'protected' : actions[decisions[target]?.[slot.slot_id]?.action || slot.default] || 'pending';
  }

  function renderSummary() {
    by('project').textContent = snapshot.project_code;
    const items = Object.values(snapshot.templates).flatMap(template => template.slots.map(s => statusFor(s, template.role)));
    const count = status => items.filter(value => value === status).length;
    by('summary-counts').replaceChildren(...Object.entries(stateNames).map(([id, label]) =>
      node('span', label + ' ' + count(id), 'badge ' + id),
    ));
    by('qa-status').textContent = !duringPlayback && snapshot.qa
      ? '草稿已生成 · 待补录 ' + snapshot.qa.missing.length + ' · 交叉告警 ' + snapshot.qa.cross_check_warnings.length
      : '装配草稿';
    for (const target of ['sop', 'record']) {
      const template = snapshot.templates[target];
      const tab = by('tab-' + target);
      tab.hidden = !template;
      tab.setAttribute('aria-selected', String(active === target));
      tab.tabIndex = active === target ? 0 : -1;
      if (template) {
        const editable = template.slots.filter(slot => !slot.protected && !slot.default);
        const done = editable.filter(slot => statusFor(slot, target) !== 'pending').length;
        tab.querySelector('small').textContent = done + '/' + editable.length;
      }
    }
  }

  function revealSource(ref) {
    document.querySelectorAll('.source-card.active').forEach(card => card.classList.remove('active'));
    const card = [...by('source-list').querySelectorAll('[data-source-id]')].find(c => c.dataset.sourceId === ref);
    if (card) {
      card.classList.add('active');
      card.scrollIntoView({block: 'nearest', behavior: reduceMotion.matches ? 'auto' : 'smooth'});
    }
  }

  function makeSlot(slot) {
    const status = statusFor(slot, active);
    const card = node('details', '', 'slot');
    card.dataset.slotId = slot.slot_id;
    const title = node('summary');
    const label = slot.rendered_label ?? slot.label;
    title.append(node('span', stateNames[status], 'badge ' + status), node('span', label || slot.slot_id));
    card.append(title);
    const content = node('div', '', 'detail');
    const change = decisions[active]?.[slot.slot_id];
    content.append(node('div', slot.slot_id, 'slot-id'));
    if (change?.content) {
      const value = Array.isArray(change.content) ? change.content.map(row => row.join('  |  ')).join('\n') : change.content;
      content.append(node('p', value));
    }
    if (change?.missing_reason) content.append(node('p', 'Word 批注 · ' + change.missing_reason));
    if (change?.source_quote) content.append(node('p', '溯源摘录 · ' + change.source_quote));
    if (change?.linked_sop_slot_id) content.append(node('p', '联动主 SOP · ' + change.linked_sop_slot_id));
    for (const ref of change?.source_refs ?? []) {
      const source = node('button', ref);
      source.type = 'button';
      source.addEventListener('click', () => revealSource(ref));
      content.append(source);
    }
    card.append(content);
    card.open = openSlots.has(slot.slot_id);
    card.addEventListener('toggle', () => {
      if (card.open) openSlots.add(slot.slot_id);
      else openSlots.delete(slot.slot_id);
    });
    return card;
  }

  function renderSlots() {
    const template = snapshot.templates[active];
    const tree = by('slot-tree');
    const scroll = tree.scrollTop;
    tree.replaceChildren();
    tree.setAttribute('aria-labelledby', 'tab-' + active);
    if (!template) return;
    by('template-name').textContent = template.name;
    const groups = new Map();
    for (const slot of template.slots) {
      if (filter !== 'all' && statusFor(slot, active) !== filter) continue;
      const section = slot.section || '文档信息';
      if (!groups.has(section)) {
        const group = node('details', '', 'group');
        const key = active + ':' + section;
        group.open = !closedGroups.has(key);
        group.append(node('summary', section));
        group.addEventListener('toggle', () => {
          if (group.open) closedGroups.delete(key);
          else closedGroups.add(key);
        });
        groups.set(section, group);
        tree.append(group);
      }
      groups.get(section).append(makeSlot(slot));
    }
    if (!groups.size) tree.append(node('p', '没有符合条件的槽位。', 'empty'));
    tree.scrollTop = scroll;
  }

  function renderSources() {
    const list = by('source-list');
    const scroll = list.scrollTop;
    list.replaceChildren(...[...sources.values()].map(item => {
      const card = node('article', '', 'source-card' + (item.revision_pending ? ' flagged' : ''));
      card.dataset.sourceId = item.source_ref;
      card.append(node('code', item.source_ref), node('p', item.text || '表格索引'));
      if (item.revision_pending) card.append(node('span', '修订待确认', 'badge missing'));
      return card;
    }));
    if (!sources.size) list.append(node('p', '取证后在此显示来源。', 'empty'));
    list.scrollTop = scroll;
  }

  function lane(event) {
    if (event.type === 'session_opened') return 0;
    if (event.type === 'source_read') return 1;
    return event.target === 'sop' ? 2 : 3;
  }

  function description(event) {
    if (event.type === 'session_opened') return '模板和来源已载入';
    if (event.type === 'source_read') return '读取 ' + event.file_alias + ' · ' + event.items.length + ' 项';
    if (event.type === 'bundle_finalized') return '草稿已生成 · 待补录 ' + event.missing_count + ' 项';
    return (event.target === 'record' ? 'R01' : 'SOP') + ' · ' + (event.label || event.slot_id);
  }

  function renderGraph() {
    const events = records.slice(-48);
    const graph = by('lane-graph');
    const width = 320;
    const height = Math.max(160, 36 + events.length * 24);
    const x = lane => 40 + lane * 80;
    graph.setAttribute('viewBox', '0 0 ' + width + ' ' + height);
    graph.replaceChildren();
    colors.forEach((color, index) => graph.append(svg('path', {
      d: 'M ' + x(index) + ' 0 V ' + height, stroke: color, 'stroke-opacity': '.18', 'stroke-width': 2,
    })));
    let prior;
    for (const [index, event] of events.entries()) {
      const track = lane(event);
      const pos = [x(track), 24 + 24 * index];
      if (prior) graph.append(svg('path', {d: 'M ' + prior[0] + ' ' + prior[1] + ' C ' + prior[0] + ' ' +
        (prior[1] + 13) + ' ' + pos[0] + ' ' + (pos[1] - 13) + ' ' + pos.join(' '), fill: 'none',
        stroke: colors[track], 'stroke-width': 2, 'stroke-opacity': '.65'}));
      const dot = svg('circle', {cx: pos[0], cy: pos[1], r: 4.5, fill: colors[track], id: 'event-' + event.seq});
      const title = svg('title', {});
      title.textContent = description(event);
      dot.append(title);
      graph.append(dot);
      prior = pos;
    }
    const log = by('operation-log');
    log.replaceChildren(...records.slice(-80).reverse().map(event => {
      const entry = node('article');
      entry.append(node('span', '#' + event.seq), node('p', description(event)));
      return entry;
    }));
    if (!records.length) log.append(node('p', '等待运行事件。', 'empty'));
  }

  function fromRect(rect, side) {
    return [side === 'left' ? rect.left : rect.right, rect.top + rect.height / 2];
  }

  function inPanel(target, holder) {
    if (!target || !holder) return false;
    const where = target.getBoundingClientRect();
    const panel = holder.getBoundingClientRect();
    return where.width > 0 && where.height > 0 && where.top >= Math.max(0, panel.top) &&
      where.bottom <= Math.min(innerHeight, panel.bottom);
  }

  function fly(event) {
    const overlay = by('flight-overlay');
    const sourceRef = event.source_refs?.[0];
    const source = event.target === 'record' ? by('event-' + event.seq)
      : [...by('source-list').querySelectorAll('[data-source-id]')].find(c => c.dataset.sourceId === sourceRef);
    const holder = event.target === 'record' ? by('graph-scroll') : by('source-list');
    const from = inPanel(source, holder) ? fromRect(source.getBoundingClientRect(), 'right')
      : fromRect(holder.getBoundingClientRect(), 'right');
    const slot = active === event.target
      ? [...by('slot-tree').querySelectorAll('[data-slot-id]')].find(c => c.dataset.slotId === event.slot_id) : null;
    const tab = by('tab-' + event.target);
    if (slot && !inPanel(slot, by('slot-tree')) && slot.getBoundingClientRect().height) {
      slot.scrollIntoView({block: 'nearest'});
    }
    const target = inPanel(slot, by('slot-tree')) ? slot : tab;
    const to = fromRect(target.getBoundingClientRect(), 'left');
    const direction = to[0] >= from[0] ? 1 : -1;
    const spread = Math.max(45, Math.abs(to[0] - from[0]) / 2);
    const color = event.action === 'missing_manual' ? '#c48508' : event.target === 'record' ? colors[3] : colors[2];
    const path = svg('path', {d: 'M ' + from.join(' ') + ' C ' + (from[0] + direction * spread) + ' ' + from[1] +
      ' ' + (to[0] - direction * spread) + ' ' + to[1] + ' ' + to.join(' '),
    fill: 'none', stroke: color, 'stroke-width': 2.5, 'stroke-linecap': 'round'});
    const light = svg('circle', {r: 4, fill: color});
    const label = svg('g', {});
    const text = svg('text', {x: 5, y: -8, fill: 'white', 'font-size': 11});
    text.textContent = (event.label || event.slot_id).slice(0, 12);
    const pill = svg('rect', {x: 0, y: -20, width: 150, height: 18, rx: 7, fill: color});
    label.append(pill, text);
    overlay.append(path, light, label);
    pill.setAttribute('width', text.getComputedTextLength() + 10);
    const length = path.getTotalLength();
    path.setAttribute('stroke-dasharray', length);
    const duration = duringPlayback ? 650 / speed : 650;
    let start;
    let frameId;
    const remove = () => {
      cancelAnimationFrame(frameId);
      path.remove();
      light.remove();
      label.remove();
      activeFlights.delete(remove);
    };
    activeFlights.add(remove);
    function frame(now) {
      start ??= now;
      const t = Math.min(1, (now - start) / duration);
      path.setAttribute('stroke-dashoffset', length * (1 - t));
      const p = path.getPointAtLength(t * length);
      light.setAttribute('cx', p.x);
      light.setAttribute('cy', p.y);
      label.setAttribute('transform', 'translate(' + p.x + ' ' + p.y + ')');
      if (t < 1) frameId = requestAnimationFrame(frame);
      else {
        target.classList.add('pulse');
        setTimeout(() => target.classList.remove('pulse'), 500);
        setTimeout(remove, 140);
      }
    }
    frameId = requestAnimationFrame(frame);
  }

  function enqueue(event) {
    if (reduceMotion.matches) return;
    flights.push(event);
    if (animationTimer) return;
    function push() {
      if (flights.length) {
        fly(flights.shift());
        animationTimer = setTimeout(push, duringPlayback ? 150 / speed : 150);
      } else animationTimer = undefined;
    }
    push();
  }

  function apply(event, animate = true, render = true) {
    if (event.seq <= last) return;
    last = event.seq;
    records.push(event);
    if (event.type === 'session_opened') {
      by('source-names').textContent = event.sources.map(e => e.alias + ' · ' + e.name).join(' / ');
    } else if (event.type === 'source_read') {
      for (const item of event.items) sources.set(item.source_ref, item);
      if (render) {
        renderSources();
        if (animate && event.items.length) revealSource(event.items[0].source_ref);
      }
    } else if (event.type === 'slot_updated') {
      (decisions[event.target] ??= {})[event.slot_id] = event;
    } else if (event.type === 'bundle_finalized' && !offline && event.qa) {
      snapshot.qa = event.qa;
      snapshot.artifacts = event.artifacts;
      if (render) renderQA();
    }
    if (render) {
      renderGraph();
      renderSummary();
      if (event.type === 'slot_updated') renderSlots();
      if (animate && event.type === 'slot_updated') enqueue(event);
    }
  }

  function reset(data, complete) {
    clearTimeout(animationTimer);
    animationTimer = undefined;
    flights.length = 0;
    for (const remove of activeFlights) remove();
    snapshot = structuredClone(data.snapshot);
    sources.clear();
    records.length = 0;
    last = 0;
    if (!snapshot.templates[active]) active = 'sop';
    decisions = {};
    if (complete) {
      for (const event of data.events) apply(event, false, false);
      decisions = structuredClone(snapshot.decisions);
    }
    renderSources();
    renderGraph();
    renderSummary();
    renderSlots();
    renderQA();
  }

  async function play() {
    const token = ++playbackToken;
    duringPlayback = true;
    reset(recording, false);
    let previous = recording.events[0]?.time ?? 0;
    for (const event of recording.events) {
      const wait = Math.min(1000, Math.max(160, event.time - previous)) / speed;
      await new Promise(resolve => setTimeout(resolve, wait));
      if (token !== playbackToken) return;
      apply(event);
      previous = event.time;
    }
    duringPlayback = false;
    renderSummary();
    renderQA();
  }

  function jumpToSlot(target, id) {
    const slot = snapshot.templates[target]?.slots.find(item => item.slot_id === id);
    if (!slot) return;
    filter = 'all';
    by('slot-filter').value = filter;
    closedGroups.delete(target + ':' + (slot.section || '文档信息'));
    openSlots.add(id);
    tab(target);
    const card = [...by('slot-tree').querySelectorAll('[data-slot-id]')].find(item => item.dataset.slotId === id);
    if (card) {
      card.scrollIntoView({block: 'nearest', behavior: reduceMotion.matches ? 'auto' : 'smooth'});
      card.querySelector('summary').focus({preventScroll: true});
    }
  }

  function qaItems(id, items, warnings) {
    const entries = items.map(item => {
      const target = item.target || 'record';
      const text = item.message || item.reason || item.missing_reason || item.label || item.code || '待核对';
      const entry = node('li');
      const slot = snapshot.templates[target]?.slots.find(value => value.slot_id === item.slot_id);
      entry.append(node('span', text));
      if (slot) {
        const button = node('button', '定位 ' + (target === 'record' ? 'R01' : '主 SOP') + ' · ' + (slot.rendered_label || slot.label || slot.slot_id));
        button.type = 'button';
        button.addEventListener('click', () => jumpToSlot(target, slot.slot_id));
        entry.append(button);
      }
      if (warnings && item.linked_sop_slot_id) {
        const button = node('button', '定位关联主 SOP');
        button.type = 'button';
        button.addEventListener('click', () => jumpToSlot('sop', item.linked_sop_slot_id));
        entry.append(button);
      }
      return entry;
    });
    by(id).replaceChildren(...(entries.length ? entries : [node('li', '无')]));
  }

  function renderQA() {
    const qa = duringPlayback ? null : snapshot.qa;
    by('bundle-qa').hidden = !qa;
    if (qa) {
      qaItems('qa-missing', qa.missing, false);
      qaItems('qa-warnings', qa.cross_check_warnings, true);
    }
    const downloads = !offline && qa ? (snapshot.artifacts ?? []).filter(name => Object.hasOwn(artifactLabels, name)) : [];
    by('bundle-downloads').hidden = !downloads.length;
    by('bundle-downloads').replaceChildren(...downloads.map(name => {
      const link = node('a', artifactLabels[name]);
      link.href = endpoint('download/' + name);
      link.download = name;
      return link;
    }));
  }

  function tab(target) {
    if (!snapshot.templates[target]) return;
    active = target;
    renderSummary();
    renderSlots();
  }

  by('tab-sop').addEventListener('click', () => tab('sop'));
  by('tab-record').addEventListener('click', () => tab('record'));
  by('tab-sop').parentElement.addEventListener('keydown', event => {
    if (!['ArrowLeft', 'ArrowRight'].includes(event.key) || !snapshot?.templates.record) return;
    event.preventDefault();
    tab(active === 'sop' ? 'record' : 'sop');
    by('tab-' + active).focus();
  });
  by('slot-filter').addEventListener('change', event => {
    filter = event.target.value;
    if (snapshot) renderSlots();
  });

  if (offline) {
    connection('离线回放', 'offline');
    recording = offline;
    reset(recording, true);
    by('replay-controls').hidden = false;
    by('play').addEventListener('click', () => void play());
    by('skip').addEventListener('click', () => {
      ++playbackToken;
      duringPlayback = false;
      reset(recording, true);
    });
    for (const factor of [1, 2]) by('speed' + factor).addEventListener('click', () => {
      speed = factor;
      for (const option of [1, 2]) by('speed' + option).setAttribute('aria-pressed', String(option === speed));
    });
  } else {
    const args = new URLSearchParams(runQuery);
    fetch(endpoint('api/state', args)).then(response => {
      if (!response.ok) throw new Error('Run unavailable');
      return response.json();
    }).then(data => {
      reset(data, true);
      args.set('after', String(last));
      const stream = new EventSource(endpoint('api/events', args));
      stream.onopen = () => connection('实时连接', 'live');
      stream.onerror = () => connection('正在重连', 'loading');
      stream.onmessage = message => apply(JSON.parse(message.data));
    }).catch(() => connection('无法载入运行', 'loading'));
  }
})();
