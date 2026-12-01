/**
 * Local Node.js verification harness for Google Apps Script modules.
 * Loads all production .gs modules into the shared GAS mock and runs TestSuite.runAllTests()
 * plus WebApp and Date-cell compatibility checks.
 */
const vm = require('vm');
const { loadAppsScriptRuntime } = require('./gas-mock');

function main() {
  const { context } = loadAppsScriptRuntime();

  const summary = vm.runInContext('TestSuite.runAllTests()', context);
  console.log('\nAI Operations Recurring Task Tracker — Local Verification Results');
  console.log('==================================================================');
  summary.results.forEach((r) => {
    console.log(`[${r.status}] ${r.id}: ${r.name} (${r.durationMs}ms)`);
    console.log(`       ${r.evidence}`);
  });
  console.log('------------------------------------------------------------------');
  console.log(`Total: ${summary.passed}/${summary.total} passed, ${summary.failed} failed\n`);

  // Verify WebApp doGet(?action=ack) and (?action=dashboard) work end-to-end
  vm.runInContext(`
    SetupService.initializeWorkbook(true);
    CycleService.syncCycles(new Date(2026, 11, 1, 12, 5, 0));
    EscalationService.evaluateSLAs(new Date(2026, 11, 1, 12, 5, 0));
  `, context);

  const ackCheck = vm.runInContext(`
    (function() {
      var cId = 'TSK-001_2026-12-01';
      var token = EscalationService.buildAckToken(cId);
      var page = doGet({ parameter: { action: 'ack', cycleId: cId, token: token } });
      var dashPage = doGet({ parameter: { action: 'dashboard' } });
      var rows = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      var row = rows.find(function(r) { return r['Cycle ID'] === cId; });
      return {
        ok: Boolean(row && row['Manager Ack'] === true && row['Manager Ack At']),
        title: page.getTitle(),
        dashTitle: dashPage.getTitle()
      };
    })()
  `, context);

  if (!ackCheck.ok) {
    console.error('[FAIL] WebApp doGet(?action=ack) failed to update Manager Ack.');
    process.exit(1);
  }
  console.log(`[PASS] WebApp 1-Click Ack endpoint verified (${ackCheck.title}).`);
  console.log(`[PASS] WebApp Dashboard endpoint verified (${ackCheck.dashTitle}).`);

  const dateCellCheck = vm.runInContext(`
    (function() {
      var dt = DateUtils.combineDateAndTime(new Date(2026, 11, 1), new Date(1899, 11, 30, 11, 0, 0), 'Asia/Kolkata');
      return DateUtils.formatDateTime(dt, 'Asia/Kolkata');
    })()
  `, context);
  if (dateCellCheck !== '2026-12-01 11:00:00') {
    console.error('[FAIL] Date-typed Due Time parsing returned: ' + dateCellCheck);
    process.exit(1);
  }
  console.log('[PASS] Google Sheets Date-typed Due Date/Time cell compatibility verified.');

  if (summary.failed > 0) {
    process.exit(1);
  }
}

main();
