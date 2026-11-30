const fs = require('node:fs');
const path = require('node:path');
const { createHash } = require('node:crypto');
const childProcess = require('node:child_process');
const { setTimeout: sleep } = require('node:timers/promises');
const { ALLOW_LIST, readConfig, renderManifest, validateRuntimeUrl, validateOutput,
  withBuildLocks, buildLockedTarget } = require('./build.cjs');

const ROOT = path.resolve(__dirname, '..');
const VERSION_ID = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
const TYPES = {
  '.xml': ['text/xml', 'application/xml'],
  '.js': ['application/javascript', 'text/javascript'],
  '.html': ['text/html'],
  '.json': ['application/json'],
  '.png': ['image/png'],
  '.txt': ['text/plain'],
};
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');

function prepare(root, target) {
  const config = readConfig(root, target);
  if (!config.configured) throw new Error('configured: false. Сверьте параметры среды в config/' + target + '.json.');
  const authority = new URL(config.authority);
  const ids = [config.clientId, config.addinId, authority.pathname.split('/')[1]];
  if (authority.origin !== 'https://login.microsoftonline.com' || ids.some(id => /^([0-9a-f])\1{31}$/i.test(id.replaceAll('-', '')))) {
    throw new Error('Проверьте authority и заполните идентификаторы среды из Entra и манифеста.');
  }
  const name = 'outlook-signature-' + target;
  const hostname = name + '.bdoqz.workers.dev';
  const filename = 'wrangler.' + target + '.json';
  const settings = JSON.parse(fs.readFileSync(path.join(root, filename), 'utf8'));
  const directory = './dist/' + target;
  if (settings.name !== name || config.baseUrl !== 'https://' + hostname + '/' || settings.assets?.directory !== directory) {
    throw new Error('Несовпадение Worker, baseUrl или assets.directory в ' + filename);
  }
  if (typeof settings.account_id !== 'string' || !/^[0-9a-f]{32}$/.test(settings.account_id) || /^0+$/.test(settings.account_id)) {
    throw new Error('Заполните подтверждённый Cloudflare account_id в ' + filename);
  }
  if (Object.keys(settings).some(key => !['name', 'account_id', 'compatibility_date', 'assets'].includes(key)) ||
      Object.keys(settings.assets).some(key => !['directory', 'html_handling', 'not_found_handling'].includes(key)) ||
      settings.assets.html_handling !== 'none' || settings.assets.not_found_handling !== 'none' ||
      !/^\d{4}-\d{2}-\d{2}$/.test(settings.compatibility_date) ||
      new Date(settings.compatibility_date + 'T00:00:00Z').toJSON()?.slice(0, 10) !== settings.compatibility_date) {
    throw new Error('Ожидается конфигурация Workers Static Assets из ' + filename + ' с фиксированной датой и обработкой none.');
  }
  // Wrangler reads the approved snapshot on every invocation, even if someone
  // edits the source configuration while both environments are being built.
  const work = path.join(root, 'dist', '.lock-' + target);
  const configPath = path.join(work, filename);
  const output = path.resolve(root, directory);
  fs.writeFileSync(configPath, JSON.stringify({ ...settings, assets: { ...settings.assets, directory: '../' + target } }), { flag: 'wx' });
  return { root, target, config, name, hostname, filename, account: settings.account_id, output, work, configPath };
}

function runWrangler(env, args) {
  const cli = path.join(path.dirname(require.resolve('wrangler/package.json')), 'bin', 'wrangler.js');
  const options = { ...process.env };
  for (const key of ['CLOUDFLARE_ACCOUNT_ID', 'CF_ACCOUNT_ID']) {
    if (options[key] && options[key] !== env.account) throw new Error('Конфликт ' + key + ' с ' + env.filename);
  }
  if (options.WRANGLER_CI_OVERRIDE_NAME && options.WRANGLER_CI_OVERRIDE_NAME !== env.name) {
    throw new Error('Конфликт WRANGLER_CI_OVERRIDE_NAME с ' + env.filename);
  }
  // Use the owner's local OAuth session. CLI/CI overrides must never silently
  // redirect this command to a different account, Worker or API endpoint.
  for (const key of Object.keys(options)) {
    if (/^(?:WRANGLER_|CF_|CLOUDFLARE_)/i.test(key) && !/^(?:WRANGLER_HOME|CLOUDFLARE_AUTH_USE_KEYRING)$/i.test(key)) delete options[key];
  }
  Object.assign(options, {
    CLOUDFLARE_ACCOUNT_ID: env.account, WRANGLER_SEND_METRICS: 'false',
    WRANGLER_OUTPUT_FILE_PATH: path.join(env.work, 'result.ndjson'),
  });
  const result = childProcess.spawnSync(process.execPath, [cli, ...args, '--config', env.configPath], {
    cwd: env.work, env: options, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'], windowsHide: true,
  });
  if (result.error) throw result.error;
  if (result.status !== 0) {
    const detail = result.stderr.trim() || 'Проверьте авторизацию, права и имя Worker.';
    throw new Error('Wrangler ' + args.join(' ') + ' (' + (result.status ?? result.signal) + '): ' + detail);
  }
  if (args[0] !== 'deploy') return JSON.parse(result.stdout);
  const records = fs.readFileSync(options.WRANGLER_OUTPUT_FILE_PATH, 'utf8').trim().split(/\r?\n/).map(line => JSON.parse(line));
  return records.findLast(record => record.type === 'deploy');
}

async function preflight(env, wrangler) {
  const user = await wrangler(env, ['whoami', '--json']);
  if (!user.loggedIn || !user.accounts?.some(account => account.id === env.account)) throw new Error('Wrangler не подтвердил доступ к account_id.');
  const status = await wrangler(env, ['deployments', 'status', '--name', env.name, '--json']);
  if (!Array.isArray(status.versions) || !status.versions.length ||
      !status.versions.every(v => VERSION_ID.test(v.version_id) && Number.isFinite(v.percentage) && v.percentage >= 0) ||
      Math.abs(status.versions.reduce((sum, v) => sum + v.percentage, 0) - 100) > 0.001) {
    throw new Error('Wrangler не подтвердил активное размещение ' + env.name);
  }
  return status.versions.filter(v => v.percentage > 0);
}

function inventory(env) {
  const template = fs.readFileSync(path.join(env.root, 'manifests', 'manifest.template.xml'), 'utf8');
  const files = validateOutput(env.output, env.config, renderManifest(template, env.config), { release: true });
  return new Map(files.map(file => [file, sha256(fs.readFileSync(path.join(env.output, file)))]));
}

async function verify(env, hashes, request, wait, log) {
  for (let attempt = 1; attempt <= 5; attempt++) {
    const documents = {};
    let file;
    try {
      for (const [name, hash] of hashes) {
        file = name;
        const response = await request(new URL(name, env.config.baseUrl), {
          redirect: 'manual', cache: 'no-store', signal: AbortSignal.timeout(10000),
        });
        const mime = response.headers.get('content-type')?.split(';')[0].trim().toLowerCase();
        if (response.status !== 200 || !TYPES[path.extname(name)].includes(mime)) {
          await response.body?.cancel();
          throw new Error('HTTP ' + response.status + ', Content-Type ' + mime);
        }
        const bytes = Buffer.from(await response.arrayBuffer());
        if (sha256(bytes) !== hash) throw new Error('SHA-256 отличается от сборки');
        if (name === 'manifest.xml' || name === ALLOW_LIST) documents[name] = bytes.toString('utf8');
      }
      validateRuntimeUrl(documents['manifest.xml'], documents[ALLOW_LIST], env.config);
      return;
    } catch (error) {
      const message = '[' + env.target + '] ' + file + ', проверка ' + attempt + '/5: ' + error.message;
      if (attempt === 5) throw new Error(message);
      log(message);
      await wait(attempt * 2000);
    }
  }
}

async function deploy(args, { root = ROOT, wrangler = runWrangler, compile, request = fetch, wait = sleep, log = console.log } = {}) {
  if (args.length !== 1 || !['dev', 'prod', 'all'].includes(args[0])) throw new Error('Usage: node scripts/deploy.cjs <dev|prod|all>');
  const targets = args[0] === 'all' ? ['dev', 'prod'] : args;
  const states = targets.map(target => ({ target, status: 'публикация пропущена' }));
  let current;
  try {
    await withBuildLocks(root, targets, async () => {
      for (current of states) current.env = prepare(root, current.target);
      for (current of states) {
        current.previous = await preflight(current.env, wrangler);
        log('[' + current.target + '] ' + current.env.name + ', предыдущие версии: ' + formatVersions(current.previous));
      }
      for (current of states) {
        await buildLockedTarget(current.target, { root, config: current.env.config, compile, log, release: true });
        current.hashes = inventory(current.env);
      }
      for (current of states) {
        const { env } = current;
        current.status = 'результат Wrangler не подтверждён, публикация могла состояться';
        const receipt = await wrangler(env, ['deploy', '--name', env.name, '--strict', '--no-autoconfig']);
        if (receipt?.worker_name !== env.name || receipt.worker_name_overridden || !VERSION_ID.test(receipt.version_id) ||
            !Array.isArray(receipt.targets) || !receipt.targets.includes('https://' + env.hostname)) {
          throw new Error('Wrangler не подтвердил ожидаемый Worker, URL и ID версии.');
        }
        current.status = 'версия ' + receipt.version_id + ' опубликована, проверка ресурсов не пройдена';
        await verify(env, current.hashes, request, wait, log);
        current.status = 'публикация подтверждена: ' + receipt.version_id + ', файлов: ' + current.hashes.size;
      }
    });
  } catch (error) {
    if (current?.status === 'публикация пропущена') current.status = 'ошибка до загрузки';
    for (const state of states.filter(s => s.previous && !['ошибка до загрузки', 'публикация пропущена'].includes(s.status))) {
      log('[' + state.target + '] Для ручного отката откройте ' + state.env.name + ' → Deployments. Прежние версии: ' +
        formatVersions(state.previous) + '. Порядок восстановления — DEPLOYMENT.md, раздел 7.');
    }
    throw new Error((current ? '[' + current.target + '] ' : '') + error.message, { cause: error });
  } finally {
    for (const state of states) log('[' + state.target + '] ' + state.status);
  }
}

function formatVersions(versions) {
  return versions.map(v => v.version_id + ' (' + v.percentage + '%)').join(', ');
}

module.exports = { deploy };
if (require.main === module) deploy(process.argv.slice(2)).catch(error => {
  console.error(error.message);
  process.exitCode = 1;
});
