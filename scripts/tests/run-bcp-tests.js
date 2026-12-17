const fs = require('fs');
const path = require('path');
const os = require('os');
const crypto = require('crypto');
const { spawnSync } = require('child_process');
const root = path.resolve(__dirname, '..');
const read = name => fs.readFileSync(path.join(root, name), 'utf8').replace(/\r\n/g, '\n');
const standalone = read('vpx-bcp.vbs');
const core = read('vpx-glf-core.vbs');
const bundle = read('vpx-glf.vbs');
const adapter = read('src/bcp/bcp.vbs');
const baseline = read('tests/fixtures/bcp-before-extraction.vbs');
const pin = JSON.parse(read('bcp-dependency.json'));
const digest = text => crypto.createHash('sha256').update(text).digest('hex');
function check(condition, message) { if (!condition) throw new Error(message); }
check(digest(standalone) === pin.sha256, 'Standalone dependency pin mismatch');
check(digest(baseline) === pin.baselineSha256, 'Frozen baseline changed');
check(core.split(adapter).length === 2, 'Cannot locate exactly one GLF adapter in the core bundle');
check(bundle === standalone + '\n' + core, 'Full bundle must contain exactly the standalone client and GLF core');
check(!/^\s*(?!').*\b(?:glf_\w+|GetPlayerState|AddPinEventListener|SetDelay|DispatchPinEvent|CGameName|useBcp)\b/im.test(standalone), 'Standalone client contains a GLF dependency');

function run(script, args) {
  const result = spawnSync('cscript.exe', ['//nologo', script].concat(args), {cwd:temp, encoding:'utf8', timeout:30000, maxBuffer:4*1024*1024});
  if (result.error) throw result.error;
  check(result.status === 0 && /^\d+ assertions; 0 failures\.$/m.test(result.stdout),
    `Failed ${path.basename(script)} ${args.join(' ')}\n${result.stdout}\n${result.stderr}`);
  return result.stdout.replace(/\r\n/g, '\n');
}

// Only COM construction and modal error reporting are replaced. Both versions
// execute the same production GLF game/event/player code in isolated processes.
function instrument(source) {
  return source.split('CreateObject("vpx_bcp_controller.VpxBcpController")').join('BcpTestCreateTransport()')
    .split('MsgBox("Can not start VPX BCP Controller")').join('BcpTestReportError("Can not start VPX BCP Controller")');
}
const temp = fs.mkdtempSync(path.join(os.tmpdir(), 'glf-bcp-parity-'));
try {
  for (const [name, source] of Object.entries({
    baseline: core.replace(adapter, baseline),
    bundled: bundle,
    'bcp-first': standalone + '\n' + core,
    'glf-first': core + '\n' + standalone,
  })) fs.writeFileSync(path.join(temp, name+'.vbs'), instrument(source));

  process.stdout.write(run(path.join(__dirname, 'bcp-standalone-tests.vbs'), [path.join(root, 'vpx-bcp.vbs')]));
  process.stdout.write(run(path.join(__dirname, 'bcp-loading-tests.vbs'), [path.join(root, 'vpx-glf-core.vbs')]));
  const scenarios = ['game', 'media', 'legacy', 'options', 'timer', 'exit', 'custom-send', 'fail-connect', 'fail-logging', 'fail-display', 'fail-disconnect'];
  let comparisons = 0;
  for (const scenario of scenarios) {
    const expected = run(path.join(__dirname, 'bcp-integration-tests.vbs'), [path.join(temp, 'baseline.vbs'), scenario]);
    for (const variant of ['bundled', 'bcp-first', 'glf-first']) {
      const actual = run(path.join(__dirname, 'bcp-integration-tests.vbs'), [path.join(temp, variant+'.vbs'), scenario]);
      if (actual !== expected) {
        fs.writeFileSync(path.join(temp, 'expected.txt'), expected);
        fs.writeFileSync(path.join(temp, 'actual.txt'), actual);
        throw new Error(`${scenario}: ${variant} differs from the committed implementation. Transcripts: ${temp}`);
      }
      comparisons++;
    }
  }
  // An independent checkout is optional; normal CI is self-contained.
  if (process.argv[2]) {
    const dependency = path.resolve(process.argv[2]);
    check(fs.readFileSync(path.join(dependency,'vpx-bcp.vbs'),'utf8').replace(/\r\n/g,'\n') === standalone, 'Sibling release differs from the pinned dependency');
    process.stdout.write(run(path.join(dependency,'tests/controller-tests.vbs'), []));
  }
  console.log(`${comparisons} baseline transcript comparisons; 0 differences.`);
  // Delete only this runner's known files in its unique temporary directory.
  for (const name of ['baseline.vbs','bundled.vbs','bcp-first.vbs','glf-first.vbs']) fs.unlinkSync(path.join(temp,name));
  const machineVars = path.join(temp, 'BcpIntegrationTests_glf.ini');
  if (fs.existsSync(machineVars)) fs.unlinkSync(machineVars);
  fs.rmdirSync(temp);
} catch (error) {
  console.error(error.message);
  console.error('Test artifacts retained at '+temp);
  process.exitCode=1;
}
