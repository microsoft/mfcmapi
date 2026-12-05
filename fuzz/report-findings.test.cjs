const assert = require('node:assert/strict');
const { createHash } = require('node:crypto');
const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const { test } = require('node:test');
const report = require('./report-findings.cjs');

async function fixture(t, issues = [], comments = []) {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), 'mfcmapi-fuzz-report-'));
  t.after(() => fs.rm(root, { recursive: true, force: true }));
  const calls = [];
  const api = Object.fromEntries(['listForRepo', 'listComments', 'create', 'update', 'addAssignees', 'createComment']
    .map(name => [name, async args => {
      calls.push({ name, args });
      return { data: { number: 42, state: 'open', ...args } };
    }]));
  const github = {
    rest: { issues: api },
    paginate: async (method, args) => {
      calls.push({ name: method === api.listForRepo ? 'listForRepo' : 'listComments', args });
      return method === api.listForRepo ? [...issues] : [...comments];
    },
  };
  const context = {
    repo: { owner: 'microsoft', repo: 'mfcmapi' }, runId: 123,
    serverUrl: 'https://github.com', sha: 'test-commit',
  };
  return {
    root, calls,
    run: () => report({ github, context, core: { info() {} }, artifactsPath: root, runAttempt: 1 }),
    save: async (arch, name, input = Buffer.from([0, 1, 255])) => {
      const directory = path.join(root, `fuzz-${arch}-123-1`, 'fuzz', 'artifacts');
      await fs.mkdir(directory, { recursive: true });
      await fs.writeFile(path.join(directory, name), input);
    },
  };
}

const filename = `crash-${'a'.repeat(40)}`;
const hash = createHash('sha256').update(Buffer.from([0, 1, 255])).digest('hex');
const marker = `<!-- mfcmapi-fuzz:crash:${hash} -->`;

test('creates one assigned bug for the same finding on both architectures', async t => {
  const f = await fixture(t);
  await f.save('x64', filename);
  await f.save('x86', filename);
  await f.run();
  const created = f.calls.filter(call => call.name === 'create');
  assert.equal(created.length, 1);
  assert.deepEqual(created[0].args.labels, ['bug']);
  assert.deepEqual(created[0].args.assignees, ['stephenegriffin']);
  assert.match(created[0].args.body, /\*\*x64\*\*/);
  assert.match(created[0].args.body, /\*\*x86\*\*/);
  assert.match(created[0].args.body, /0001ff/);
  assert.match(created[0].args.body, /test-commit/);
  assert.match(created[0].args.body, /actions\/runs\/123/);
  assert.match(created[0].args.body, /'-runs=1', '-timeout=60', '-rss_limit_mb=4096'/);
  assert.ok(created[0].args.body.includes(marker));
});

test('does not file bugs for logs or a setup failure without a reproducer', async t => {
  const f = await fixture(t);
  await f.save('x64', 'fuzz.log');
  await fs.mkdir(path.join(f.root, 'fuzz-x86-123-1'));
  await f.run();
  assert.deepEqual(f.calls, []);
});

test('updates an existing bug rather than creating a duplicate', async t => {
  const f = await fixture(t, [{
    number: 7, state: 'open', body: marker, assignees: [{ login: 'stephenegriffin' }],
  }]);
  await f.save('x64', filename);
  await f.run();
  assert.equal(f.calls.filter(call => call.name === 'createComment').length, 1);
  assert.equal(f.calls.filter(call => ['create', 'update', 'addAssignees'].includes(call.name)).length, 0);
});

test('reopens and assigns a closed bug when a later run finds the same input', async t => {
  const f = await fixture(t, [{ number: 7, state: 'closed', body: marker, assignees: [] }]);
  await f.save('x64', filename);
  await f.run();
  assert.equal(f.calls.find(call => call.name === 'update').args.state, 'open');
  assert.deepEqual(f.calls.find(call => call.name === 'addAssignees').args.assignees, ['stephenegriffin']);
  assert.equal(f.calls.filter(call => call.name === 'createComment').length, 1);
});

test('does not duplicate notifications when a reporting job is retried', async t => {
  const f = await fixture(t, [{
    number: 7, state: 'open', body: marker, assignees: [],
  }], [{ body: '<!-- mfcmapi-fuzz-run:123:1 -->' }]);
  await f.save('x64', filename);
  await f.run();
  assert.equal(f.calls.filter(call => ['create', 'createComment', 'update', 'addAssignees'].includes(call.name)).length, 0);
});

test('distinguishes different finding types and inputs', async t => {
  const f = await fixture(t);
  await f.save('x64', filename);
  await f.save('x64', `timeout-${'b'.repeat(40)}`);
  await f.save('x86', `crash-${'c'.repeat(40)}`, Buffer.from([2]));
  await f.run();
  assert.equal(f.calls.filter(call => call.name === 'create').length, 3);
});

test('preserves small reproducers in the issue and explicitly omits oversized inputs', async t => {
  for (const size of [16384, 16385]) {
    await t.test(`${size} bytes`, async t => {
      const f = await fixture(t);
      const input = Buffer.alloc(size, 0xab);
      await f.save('x64', filename, input);
      await f.run();
      const body = f.calls.find(call => call.name === 'create').args.body;
      assert.ok(body.length < 65536);
      if (size === 16384) {
        assert.ok(body.includes(input.toString('hex')));
      } else {
        assert.match(body, /too large to inline/);
        assert.match(body, /Download it from the run artifacts/);
      }
    });
  }
});

test('surfaces GitHub API failures', async t => {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), 'mfcmapi-fuzz-report-error-'));
  t.after(() => fs.rm(root, { recursive: true, force: true }));
  const directory = path.join(root, 'fuzz-x64-123-1', 'fuzz', 'artifacts');
  await fs.mkdir(directory, { recursive: true });
  await fs.writeFile(path.join(directory, filename), Buffer.from([0]));
  await assert.rejects(report({
    artifactsPath: root, runAttempt: 1,
    context: { runId: 123, repo: { owner: 'microsoft', repo: 'mfcmapi' } },
    core: { info() {} },
    github: { rest: { issues: { listForRepo() {} } }, paginate: async () => { throw new Error('API denied'); } },
  }), /API denied/);
});
