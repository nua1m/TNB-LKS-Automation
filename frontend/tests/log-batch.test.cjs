const { readFileSync } = require('node:fs');
const { join } = require('node:path');
const vm = require('node:vm');
const test = require('node:test');
const assert = require('node:assert/strict');
const ts = require('typescript');
const source = readFileSync(join(__dirname, '../src/lib/log-batch.ts'), 'utf8');
const compiled = ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS } });
const context = { exports: {}, setTimeout, clearTimeout };
vm.runInNewContext(compiled.outputText, context);
const { createLogBatch } = context.exports;

test('a 5000-line burst delivers once, preserving all lines and their order', () => {
  const batches = [];
  const batch = createLogBatch(events => batches.push(events));
  for (let i = 0; i < 5000; ++i) batch.push(i);
  assert.equal(batches.length, 0);
  batch.flush();
  assert.equal(batches.length, 1);
  assert.deepEqual(Array.from(batches[0]), Array.from({ length: 5000 }, (_, i) => i));
  batch.flush();
  assert.equal(batches.length, 1);
});

test('timer delivers live progress without waiting for completion', async () => {
  const batches = [];
  const batch = createLogBatch(events => batches.push(events), 5);
  batch.push('working');
  await new Promise(resolve => setTimeout(resolve, 30));
  assert.equal(batches.length, 1);
  batch.cancel();
});

test('flush puts logs before completion and cancellation clears unmounted work', async () => {
  const order = [];
  const batch = createLogBatch(events => order.push(...events), 5);
  batch.push('last log');
  batch.flush();
  order.push('completed');
  batch.push('unmounted');
  batch.cancel();
  await new Promise(resolve => setTimeout(resolve, 30));
  assert.deepEqual(order, ['last log', 'completed']);
});
