import assert from 'node:assert/strict';
import test from 'node:test';
import {apply} from '../extensions/cdmo-review/index.mjs';
import {runSynthetic} from '../scripts/e2e_sop_dry_run.mjs';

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
