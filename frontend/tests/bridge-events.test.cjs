const { readFileSync } = require('node:fs');
const { join } = require('node:path');
const vm = require('node:vm');
const test = require('node:test');
const assert = require('node:assert/strict');
const ts = require('typescript');
const source = readFileSync(join(__dirname, '../src/lib/bridge-events.ts'), 'utf8');
const compiled = ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS } });
const context = { exports: {} };
vm.runInNewContext(compiled.outputText, context);
const { acceptBridgeEvent } = context.exports;

test('signal and fallback deliveries produce one result, in either order', () => {
  for (const order of [['signal', 'fallback'], ['fallback', 'signal']]) {
    const seen = new Set();
    const accepted = order.filter(() => acceptBridgeEvent(seen, 'completed-1'));
    assert.equal(accepted.length, 1);
  }
});

test('fallback alone delivers progress and completion when signal path is silent', () => {
  const seen = new Set();
  assert.equal(acceptBridgeEvent(seen, 'log-1'), true);
  assert.equal(acceptBridgeEvent(seen, 'completed-1'), true);
});

test('distinct events are not collapsed even when messages are identical', () => {
  const seen = new Set();
  assert.equal(acceptBridgeEvent(seen, 'check-1'), true);
  assert.equal(acceptBridgeEvent(seen, 'check-2'), true);
  assert.equal(acceptBridgeEvent(seen, 'check-1'), false);
});

test('event memory is bounded for long sessions', () => {
  const seen = new Set();
  for (let i = 0; i < 12000; i++) acceptBridgeEvent(seen, String(i));
  assert.equal(seen.size, 10000);
  assert.equal(acceptBridgeEvent(seen, '11999'), false);
});
