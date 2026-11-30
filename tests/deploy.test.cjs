const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { randomUUID } = require('node:crypto');
const childProcess = require('node:child_process');
const { deploy } = require('../scripts/deploy.cjs');
const { buildTarget } = require('../scripts/build.cjs');

const project = path.resolve(__dirname, '..');
const account = '0123456789abcdef0123456789abcdef';
const previous = randomUUID();
const next = randomUUID();
const mime = { '.txt': 'text/plain', '.js': 'text/javascript', '.xml': 'application/xml', '.json': 'application/json',
  '.png': 'image/png', '.html': 'text/html' };

function fixture(t) {
  const dist = path.join(project, 'dist');
  fs.mkdirSync(dist, { recursive: true });
  assert(!fs.lstatSync(dist).isSymbolicLink());
  const root = fs.mkdtempSync(path.join(dist, '.test-deploy-'));
  t.after(() => fs.rmSync(root, { recursive: true, force: true }));
  for (const folder of ['public', 'manifests']) fs.cpSync(path.join(project, folder), path.join(root, folder), { recursive: true });
  fs.mkdirSync(path.join(root, 'config'));
  const write = (file, data) => fs.writeFileSync(path.join(root, file), JSON.stringify(data));
  const edit = (file, changes) => write(file, { ...JSON.parse(fs.readFileSync(path.join(root, file), 'utf8')), ...changes });
  for (const target of ['dev', 'prod']) {
    const filename = 'wrangler.' + target + '.json';
    write(filename, { ...JSON.parse(fs.readFileSync(path.join(project, filename), 'utf8')), account_id: account });
    write('config/' + target + '.json', { configured: true, baseUrl: 'https://outlook-signature-' + target + '.bdoqz.workers.dev/',
      clientId: randomUUID(), addinId: randomUUID(), authority: 'https://login.microsoftonline.com/' + randomUUID(),
      displayName: 'Fictional ' + target, manifestVersion: '0.0.0.1' });
  }
  const calls = [];
  const messages = [];
  const options = {
    root, log: value => messages.push(value), wait: async () => {},
    compile: async ({ outputPath, config, entry }) => {
      calls.push('build ' + config.displayName.split(' ')[1] + ' ' + entry);
      fs.writeFileSync(path.join(outputPath, entry + '.js'), config.clientId + ' ' + config.authority);
      fs.writeFileSync(path.join(outputPath, entry + '.js.LICENSE.txt'), 'Fictional license');
      return { chunks: [{ entry: true, initial: true }], assets: [{ name: entry + '.js' }] };
    },
    wrangler: async (env, args) => {
      const config = JSON.parse(fs.readFileSync(env.configPath, 'utf8'));
      assert.equal(config.account_id, account);
      assert.equal(config.name, 'outlook-signature-' + env.target);
      assert.equal(path.resolve(env.work, config.assets.directory), path.join(root, 'dist', env.target));
      calls.push(args[0] + ' ' + env.target);
      if (args[0] === 'whoami') return { loggedIn: true, accounts: [{ id: account }] };
      assert(args.includes(config.name));
      if (args[0] === 'deployments') return { versions: [{ version_id: previous, percentage: 100 }] };
      assert.deepEqual(args, ['deploy', '--name', config.name, '--strict', '--no-autoconfig']);
      return { worker_name: env.name, version_id: next, targets: ['https://' + env.hostname] };
    },
    request: async (url, init) => {
      const target = url.hostname.split('.')[0].split('-').at(-1);
      assert.equal(init.redirect, 'manual');
      assert.equal(url.origin, 'https://outlook-signature-' + target + '.bdoqz.workers.dev');
      const file = url.pathname.slice(1);
      calls.push('GET ' + target + ' ' + file);
      return new Response(fs.readFileSync(path.join(root, 'dist', target, file)), { headers: { 'Content-Type': mime[path.extname(file)] } });
    },
  };
  return { ...options, options, calls, messages, edit };
}

test('all validates and builds both packages before publishing, then verifies every byte of DEV before PROD', async t => {
  const f = fixture(t);
  await deploy(['all'], f.options);
  assert.deepEqual(f.calls.slice(0, 9), ['whoami dev', 'deployments dev', 'whoami prod', 'deployments prod',
    'build dev graph-runtime', 'build dev signin', 'build prod graph-runtime', 'build prod signin', 'deploy dev']);
  for (const target of ['dev', 'prod']) {
    const files = f.calls.filter(call => call.startsWith('GET ' + target + ' '));
    assert.equal(files.length, 12);
    assert(files.includes('GET ' + target + ' .well-known/microsoft-officeaddins-allowed.json'));
    assert(files.includes('GET ' + target + ' signin.js.LICENSE.txt'));
  }
  assert(f.calls.lastIndexOf(f.calls.filter(call => call.startsWith('GET dev')).at(-1)) < f.calls.indexOf('deploy prod'));
  assert.deepEqual(fs.readdirSync(path.join(f.root, 'dist')).sort(), ['dev', 'prod']);
});

test('single target ignores the configuration and output of the other environment', async t => {
  const f = fixture(t);
  f.edit('config/prod.json', { configured: false });
  await deploy(['dev'], f.options);
  assert.deepEqual(fs.readdirSync(path.join(f.root, 'dist')), ['dev']);
  assert(!f.calls.some(call => call.includes('prod')));
  for (const args of [[], ['stage'], ['dev', 'prod']]) await assert.rejects(deploy(args, f.options), /Usage/);
});

test('local Wrangler adapter uses an explicit snapshot, JSON status and the recorded deployment receipt', async t => {
  const f = fixture(t);
  delete f.options.wrangler;
  const originalEnv = process.env;
  process.env = { ...originalEnv, CF_ACCOUNT_ID: account, CLOUDFLARE_ACCOUNT_ID: account, WRANGLER_CI_OVERRIDE_NAME: '' };
  t.after(() => { process.env = originalEnv; });
  const commands = [];
  t.mock.method(childProcess, 'spawnSync', (executable, args, options) => {
    assert.equal(executable, process.execPath);
    assert.equal(args[0], path.join(project, 'node_modules/wrangler/bin/wrangler.js'));
    assert.equal(args.at(-2), '--config');
    assert.equal(path.dirname(args.at(-1)), options.cwd);
    assert.equal(options.env.CLOUDFLARE_ACCOUNT_ID, account);
    commands.push(args[1]);
    let response;
    if (args[1] === 'whoami') response = { loggedIn: true, accounts: [{ id: account }] };
    if (args[1] === 'deployments') response = { versions: [{ version_id: previous, percentage: 100 }] };
    if (args[1] === 'deploy') {
      fs.writeFileSync(options.env.WRANGLER_OUTPUT_FILE_PATH, JSON.stringify({ type: 'deploy', version_id: next,
        worker_name: 'outlook-signature-dev', targets: ['https://outlook-signature-dev.bdoqz.workers.dev'] }) + '\n');
    }
    return { status: 0, stderr: '', stdout: JSON.stringify(response) };
  });
  await deploy(['dev'], f.options);
  assert.deepEqual(commands, ['whoami', 'deployments', 'deploy']);
  assert(f.messages.some(m => m.includes(next)));
  process.env.CF_ACCOUNT_ID = 'different';
  await assert.rejects(deploy(['dev'], f.options), /Конфликт CF_ACCOUNT_ID/);
  assert.equal(commands.length, 3);
});

test('invalid local settings stop all before Wrangler is called', async t => {
  for (const [file, change, error] of [
    ['config/dev.json', { configured: false }, /configured/],
    ['config/dev.json', { baseUrl: 'https://app.example.invalid/' }, /invalid URLs/],
    ['config/prod.json', { clientId: '11111111-1111-4111-8111-111111111111' }, /test UUID/],
    ['config/dev.json', { baseUrl: 'https://outlook-signature-prod.bdoqz.workers.dev/' }, /baseUrl/],
    ['wrangler.dev.json', { name: 'outlook-signature-prod' }, /Worker/],
    ['wrangler.prod.json', { assets: { directory: './dist/dev' } }, /assets.directory/],
    ['wrangler.dev.json', { main: 'scripts/build.cjs' }, /Static Assets/],
    ['wrangler.dev.json', { account_id: '' }, /account_id/],
  ]) {
    const f = fixture(t);
    f.edit(file, change);
    await assert.rejects(deploy(['all'], f.options), error);
    assert.deepEqual(f.calls, []);
    assert.deepEqual(fs.readdirSync(path.join(f.root, 'dist')), []);
  }
});

test('unknown account, missing Worker and ambiguous deployment stop before compilation', async t => {
  for (const mode of ['account', 'missing', 'empty', 'invalid']) {
    const f = fixture(t);
    f.options.wrangler = async (env, args) => {
      if (mode === 'account') return { loggedIn: true, accounts: [{ id: 'different' }] };
      if (args[0] === 'whoami') return f.wrangler(env, args);
      if (mode === 'missing') throw new Error('Worker not found');
      return { versions: mode === 'empty' ? [] : [{ version_id: 'unknown', percentage: 100 }] };
    };
    await assert.rejects(deploy(['dev'], f.options), /account_id|not found|размещение/);
    assert(!f.calls.some(call => call.startsWith('build')));
  }
});

test('failed new PROD build preserves its previous output and prevents both uploads', async t => {
  const f = fixture(t);
  const prod = path.join(f.root, 'dist/prod');
  fs.mkdirSync(prod, { recursive: true });
  fs.writeFileSync(path.join(prod, 'old.txt'), 'previous');
  f.options.compile = async args => {
    if (args.config.displayName.endsWith('prod')) throw new Error('compile failed');
    return f.compile(args);
  };
  await assert.rejects(deploy(['all'], f.options), /compile failed/);
  assert.equal(fs.readFileSync(path.join(prod, 'old.txt'), 'utf8'), 'previous');
  assert(!f.calls.some(call => call.startsWith('deploy ')));
});

test('release excludes foreign files and requires both license files', async t => {
  for (const mode of ['extra', 'license']) {
    const f = fixture(t);
    f.options.compile = async args => {
      const result = await f.compile(args);
      if (mode === 'extra') fs.writeFileSync(path.join(args.outputPath, '.env'), 'fictional');
      else fs.unlinkSync(path.join(args.outputPath, args.entry + '.js.LICENSE.txt'));
      return result;
    };
    await assert.rejects(deploy(['dev'], f.options), /Unexpected output file|LICENSE/);
    assert(!f.calls.includes('deploy dev'));
  }
});

test('both locks span final verification, and a busy PROD lock releases the DEV lock', async t => {
  const f = fixture(t);
  f.options.request = async (url, init) => {
    for (const target of ['dev', 'prod']) await assert.rejects(buildTarget(target, f.options), /already being built/);
    return f.request(url, init);
  };
  await deploy(['all'], f.options);
  fs.mkdirSync(path.join(f.root, 'dist/.lock-prod'));
  await assert.rejects(deploy(['all'], f.options), /already being built/);
  assert(!fs.existsSync(path.join(f.root, 'dist/.lock-dev')));
  assert(fs.existsSync(path.join(f.root, 'dist/.lock-prod')));
});

test('Wrangler failure, unexpected receipt and partial success give per-environment status and rollback references', async t => {
  for (const failure of ['dev', 'prod', 'receipt']) {
    const f = fixture(t);
    f.options.wrangler = async (env, args) => {
      const result = await f.wrangler(env, args);
      if (args[0] === 'deploy' && env.target === failure) throw new Error('Wrangler failed');
      if (args[0] === 'deploy' && failure === 'receipt') return { ...result, targets: ['https://wrong.invalid'] };
      return result;
    };
    await assert.rejects(deploy(['all'], f.options), /Wrangler/);
    assert(f.messages.some(m => m.includes('отката') && m.includes(previous)));
    assert(f.messages.some(m => m.includes('публикация могла состояться')));
    if (failure === 'prod') assert(f.messages.some(m => m.startsWith('[dev] публикация подтверждена')));
    else assert(!f.calls.includes('deploy prod'));
  }
});

test('HTTP verification retries propagation, rejects redirects, HTML, unavailable files and changed bytes', async t => {
  for (const mode of ['recover', 'redirect', 'html', 'missing', 'hash', 'timeout']) {
    const f = fixture(t);
    let attempts = 0;
    f.options.request = async (url, init) => {
      if (url.pathname.endsWith('allowed.json')) {
        attempts++;
        if (mode === 'timeout') throw new Error('timeout');
        if (mode !== 'recover' || attempts < 2) {
          const status = { redirect: 302, missing: 404 }[mode] || 200;
          return new Response('wrong', { status, headers: { 'Content-Type': mode === 'html' ? 'text/html' : 'application/json' } });
        }
      }
      return f.request(url, init);
    };
    if (mode === 'recover') {
      await deploy(['dev'], f.options);
      assert.equal(attempts, 2);
    } else {
      await assert.rejects(deploy(['all'], f.options), /allowed\.json.*5\/5/);
      assert.equal(attempts, 5);
      assert(!f.calls.includes('deploy prod'));
      assert(f.messages.some(m => m.includes(next) && m.includes('проверка ресурсов не пройдена')));
    }
    assert.equal(f.calls.filter(call => call === 'deploy dev').length, 1);
  }
});
