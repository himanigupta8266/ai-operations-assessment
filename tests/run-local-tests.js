/**
 * Local Node.js verification harness for Google Apps Script modules.
 * Loads all production .gs modules into the shared GAS mock and runs TestSuite.runAllTests()
 * plus WebApp, Email Batching, and Date-cell compatibility checks.
 */
const vm = require('vm');
const { loadAppsScriptRuntime } = require('./gas-mock');

function main() {
  const { context, sentEmails } = loadAppsScriptRuntime();

  const summary = vm.runInContext('TestSuite.runAllTests()', context);
  console.log('\nAI Operations Recurring Task Tracker — Local Verification Results');
  console.log('==================================================================');
  summary.results.forEach((r) => {
    console.log(`[${r.status}] ${r.id}: ${r.name} (${r.durationMs}ms)`);
    console.log(`       ${r.evidence}`);
  });
  console.log('------------------------------------------------------------------');
  console.log(`Total: ${summary.passed}/${summary.total} passed, ${summary.failed} failed\n`);

  // Verify WebApp doGet(?action=ack), (?action=dashboard), and consolidated MailApp dispatch
  sentEmails.length = 0;
  vm.runInContext(`
    SetupService.initializeWorkbook(true, new Date(2026, 11, 1, 10, 0, 0));
    CycleService.syncCycles(new Date(2026, 11, 1, 18, 10, 0));
    EscalationService.evaluateSLAs(new Date(2026, 11, 1, 18, 10, 0));
  `, context);

  if (sentEmails.length !== 1) {
    console.error(`[FAIL] Expected 1 consolidated MailApp.sendEmail call for batched alerts, got ${sentEmails.length}`);
    process.exit(1);
  }
  console.log(`[PASS] Consolidated Manager Alert email dispatched via MailApp (1 email for 7 overdue items).`);

  const ackCheck = vm.runInContext(`
    (function() {
      var cId = 'OPS-101_2026-12-01';
      var token = EscalationService.buildAckToken(cId);
      var page = doGet({ parameter: { action: 'ack', cycleId: cId, token: token } });
      var dashPage = doGet({ parameter: { action: 'dashboard' } });
      var rows = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      var row = rows.find(function(r) { return r['Cycle ID'] === cId; });
      var dashData = WebAppHandler.getDashboardData();
      return {
        ok: Boolean(
          row &&
          row['Manager Ack'] === true &&
          row['Manager Ack At'] &&
          dashData.taskMaster.length === 8 &&
          dashData.teamSummary.length === 4 &&
          dashData.cadenceSummary.length === 4
        ),
        title: page.getTitle(),
        dashTitle: dashPage.getTitle()
      };
    })()
  `, context);

  if (!ackCheck.ok) {
    console.error('[FAIL] WebApp doGet(?action=ack) or Dashboard data check failed.');
    process.exit(1);
  }
  console.log(`[PASS] WebApp 1-Click Ack endpoint verified (${ackCheck.title}).`);
  console.log(`[PASS] WebApp Dashboard endpoint verified (${ackCheck.dashTitle}).`);

  const dateCellCheck = vm.runInContext(`
    (function() {
      var dt = DateUtils.combineDateAndTime(new Date(2026, 11, 1), new Date(1899, 11, 30, 10, 30, 0), 'Asia/Kolkata');
      return DateUtils.formatDateTime(dt, 'Asia/Kolkata');
    })()
  `, context);
  if (dateCellCheck !== '2026-12-01 10:30:00') {
    console.error('[FAIL] Date-typed Due Time parsing returned: ' + dateCellCheck);
    process.exit(1);
  }
  console.log('[PASS] Google Sheets Date-typed Due Date/Time cell compatibility verified.');

  const filterCheck = vm.runInContext(`
    (function() {
      var sh = SheetRepository.getSheet(Config.SHEETS.PENDING_TASKS);
      handlePendingEmployeeFilter(sh, 'Diya Nair');
      var setCrit = sh.getFilter()._criteria[4];
      handlePendingEmployeeFilter(sh, 'All Employees');
      var cleared = !sh.getFilter()._criteria[4];
      return Boolean(setCrit && setCrit.value === 'Diya Nair' && cleared);
    })()
  `, context);
  if (!filterCheck) {
    console.error('[FAIL] Pending Tasks Employee Filter dropdown check failed.');
    process.exit(1);
  }
  console.log('[PASS] Pending Tasks 1-click Employee Filter dropdown verified.');

  const testEmailRes = vm.runInContext(`
    (function() {
      SheetRepository.setSetting('EMAIL_NOTIFICATIONS_ENABLED', 'TRUE');
      return NotificationService.sendTestAlertEmail();
    })()
  `, context);
  if (!testEmailRes.sent || testEmailRes.to !== 'himi8266+manager@gmail.com' || testEmailRes.itemCount < 1) {
    console.error('[FAIL] NotificationService.sendTestAlertEmail check failed.');
    process.exit(1);
  }
  console.log(`[PASS] NotificationService.sendTestAlertEmail verified (to: ${testEmailRes.to}, items: ${testEmailRes.itemCount}).`);

  if (summary.failed > 0) {
    process.exit(1);
  }
}

main();
