/**
 * Automated verification suite covering all 8 assignment test scenarios.
 * Can be run inside Google Sheets (Menu: AI Operations Tracker -> Run All 8 Verification Tests)
 * or locally via Node.js test harness.
 */
const TestSuite = (function () {
  function runAllTests() {
    const results = [];
    const baseDate = new Date(2026, 11, 1, 10, 0, 0); // Tue, 2026-12-01 10:00

    function assert(condition, message) {
      if (!condition) {
        throw new Error(message);
      }
    }

    function executeCase(id, name, fn) {
      // Freshly reset workbook for deterministic isolation and force dry-run email mode
      SetupService.initializeWorkbook(true);
      SheetRepository.setSetting('EMAIL_NOTIFICATIONS_ENABLED', 'FALSE');
      const startMs = Date.now();
      try {
        const evidence = fn(assert);
        results.push({
          id: id,
          name: name,
          status: 'PASS',
          durationMs: Date.now() - startMs,
          evidence: evidence
        });
      } catch (err) {
        results.push({
          id: id,
          name: name,
          status: 'FAIL',
          durationMs: Date.now() - startMs,
          evidence: err && err.message ? err.message : String(err)
        });
      }
    }

    // Test 1: Recurring cycle (7-day task closes & next cycle spawns automatically)
    executeCase('Test 1', 'Recurring Cycle Logic (7-Day)', function (assert) {
      CycleService.syncCycles(baseDate);
      const cycle1 = 'TSK-002_2026-12-01';
      const comp = TaskService.completeTaskByCycleId(cycle1, 'TKT-7001', 'Employee B', 'In-Sheet', new Date(2026, 11, 1, 15, 0, 0));
      assert(comp.ok && comp.nextDueDate === '2026-12-08', 'Expected nextDueDate 2026-12-08, got ' + comp.nextDueDate);

      // Advance clock to Dec 8 -> old completed cycle archives, Dec 8 cycle spawns automatically
      const syncRes = CycleService.syncCycles(new Date(2026, 11, 8, 9, 0, 0));
      const pending = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      const hasDec8 = pending.some(function (r) { return r['Cycle ID'] === 'TSK-002_2026-12-08' && r['Status'] === Config.STATUS.DUE_TODAY; });
      const hasOld = pending.some(function (r) { return r['Cycle ID'] === cycle1; });
      assert(hasDec8 && !hasOld, 'Expected TSK-002_2026-12-08 Due Today and Dec 1 archived from Pending Tasks.');
      return 'Closed ' + cycle1 + ' -> Next Due 2026-12-08 spawned automatically (archived: ' + syncRes.archivedCount + ').';
    });

    // Test 2: Single-point completion & Ticket ID validation
    executeCase('Test 2', 'Single-Point Completion (In-Sheet)', function (assert) {
      CycleService.syncCycles(baseDate);
      const pending = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      const taskBRow = pending.find(function (r) { return r['Task ID'] === 'TSK-003'; });
      const taskCRow = pending.find(function (r) { return r['Task ID'] === 'TSK-004'; });
      assert(taskBRow && taskCRow, 'Expected TSK-003 and TSK-004 in Pending Tasks.');

      // Guardrail: marking Done without Ticket ID must fail cleanly
      const invalidRes = TaskService.completeTaskRow(taskCRow._rowNumber, {});
      assert(!invalidRes.ok && invalidRes.validationError, 'Expected validation error when Ticket ID is missing.');

      // Single-point edit on Ticket ID column auto-completes without editing other tabs
      const pendingSheet = SheetRepository.getSheet(Config.SHEETS.PENDING_TASKS);
      const ticketCol = Config.HEADERS.PENDING_TASKS.indexOf('Ticket ID / Proof') + 1;
      pendingSheet.getRange(taskBRow._rowNumber, ticketCol).setValue('TKT-1509');
      handlePendingTasksEdit(pendingSheet, taskBRow._rowNumber, ticketCol, 'TKT-1509');

      const logRows = SheetRepository.readTable(Config.SHEETS.COMPLETION_LOG, Config.LAYOUT.LOG_HEADER_ROW).rows;
      const logged = logRows.find(function (r) { return r['Task ID'] === 'TSK-003' && r['Ticket ID / Proof'] === 'TKT-1509'; });
      assert(Boolean(logged), 'Expected Completion Log entry from single Pending Tasks edit.');
      return 'Single edit "TKT-1509" closed TSK-003, logged Completion Log, and rejected missing Ticket ID on TSK-004.';
    });

    // Test 3: Daily task completion method & working-day skip
    executeCase('Test 3', 'Daily Task (1-Click Check-In & Working Days)', function (assert) {
      CycleService.syncCycles(baseDate);
      const openDaily = TaskService.getOpenDailyTasks();
      assert(openDaily.length === 1 && openDaily[0].taskId === 'TSK-001', 'Expected 1 open Daily task.');

      const res = WebAppHandler.submitDailyCheckIn(openDaily[0].cycleId, 'Posted daily dispatch update in Ops WA group');
      assert(res.ok && res.nextDueDate === '2026-12-02', 'Expected next daily due date 2026-12-02, got ' + res.nextDueDate);

      // Saturday 2026-12-05 should NOT spawn a daily cycle (Working Days = Mon..Fri)
      CycleService.syncCycles(new Date(2026, 11, 5, 9, 0, 0));
      const satPending = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      const hasSat = satPending.some(function (r) { return r['Cycle ID'] === 'TSK-001_2026-12-05'; });
      assert(!hasSat, 'Saturday should not spawn a working-day Daily task.');
      return '1-Click Check-In completed TSK-001 with WA summary; Saturday (2026-12-05) skipped cleanly.';
    });

    // Test 4: Same-day manager alert
    executeCase('Test 4', 'Same-Day Manager Alert', function (assert) {
      CycleService.syncCycles(baseDate);
      // TSK-001 is due 11:00 with 1h alert delay -> 12:05 triggers same-day alert
      const slaRes = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 12, 5, 0));
      assert(slaRes.managerAlertsTriggered === 1, 'Expected 1 same-day manager alert, got ' + slaRes.managerAlertsTriggered);

      const dashRows = SheetRepository.readTable(Config.SHEETS.MANAGER_DASHBOARD, Config.LAYOUT.DASHBOARD_QUEUE_HEADER_ROW).rows;
      const inQueue = dashRows.some(function (r) { return r['Cycle ID'] === 'TSK-001_2026-12-01'; });
      assert(inQueue, 'Expected alerted task in Manager Dashboard attention queue.');
      return 'Manager Alert fired at 12:05 for TSK-001 (Due 11:00) and populated Manager Dashboard.';
    });

    // Test 5: Manager acknowledgement & subsequent task completion
    executeCase('Test 5', 'Manager Acknowledgement & Resolution', function (assert) {
      CycleService.syncCycles(baseDate);
      EscalationService.evaluateSLAs(new Date(2026, 11, 1, 12, 5, 0));

      const cycleId = 'TSK-001_2026-12-01';
      const token = EscalationService.buildAckToken(cycleId);
      assert(EscalationService.verifyAckToken(cycleId, token), 'Expected valid HMAC ack token.');

      const ackRes = EscalationService.acknowledgeCycle(cycleId, 'Operations Manager', 'Followed up on WhatsApp', new Date(2026, 11, 1, 12, 30, 0));
      assert(ackRes.ok && !ackRes.alreadyAcknowledged, 'Expected manager acknowledgement to succeed.');

      // Employee completes task at 13:00 after manager follow-up
      const comp = TaskService.completeTaskByCycleId(cycleId, 'Posted late WA update @ 13:00', 'Employee A', 'In-Sheet', new Date(2026, 11, 1, 13, 0, 0));
      const logRows = SheetRepository.readTable(Config.SHEETS.COMPLETION_LOG, Config.LAYOUT.LOG_HEADER_ROW).rows;
      const logEntry = logRows.find(function (r) { return r['Cycle ID'] === cycleId; });
      assert(logEntry && logEntry['Manager Alerted'] === 'Yes' && logEntry['Manager Acknowledged'] === 'Yes', 'Expected Completion Log to track Alerted=Yes and Acknowledged=Yes.');
      return 'Manager Ack verified & logged; subsequent completion recorded SLA "' + comp.slaStatus + '" and Resolved After Alert.';
    });

    // Test 6: Leadership escalation (unacknowledged & unresolved SLA breach)
    executeCase('Test 6', 'Leadership Escalation (Unack & Unresolved)', function (assert) {
      CycleService.syncCycles(baseDate);
      // 18:05 triggers Manager Alert for 17:00 Portal Tasks + earlier TSK-001 if not alerted
      EscalationService.evaluateSLAs(new Date(2026, 11, 1, 12, 5, 0)); // Alerts TSK-001
      // At 16:10 (4h+ after 12:05 alert with no Manager Ack), TSK-001 escalates
      const esc1 = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 16, 10, 0));
      assert(esc1.leadershipEscalationsTriggered === 1, 'Expected unacknowledged TSK-001 to escalate at 16:10.');

      // Now test acknowledged 7-day task (TSK-002) that stays unresolved past 24h
      EscalationService.evaluateSLAs(new Date(2026, 11, 1, 18, 5, 0)); // Alerts TSK-002,003,004
      EscalationService.acknowledgeCycle('TSK-002_2026-12-01', 'Operations Manager', 'Checking', new Date(2026, 11, 1, 18, 30, 0));
      const esc2 = EscalationService.evaluateSLAs(new Date(2026, 11, 2, 18, 10, 0)); // 24h5m after alert
      const pending = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      const t2 = pending.find(function (r) { return r['Cycle ID'] === 'TSK-002_2026-12-01'; });
      assert(esc2.leadershipEscalationsTriggered >= 1 && t2 && t2['Status'] === Config.STATUS.ESCALATED, 'Expected TSK-002 to escalate after 24h unresolved.');
      return 'Verified escalation on both unacknowledged manager alert (4h) and unresolved task (24h).';
    });

    // Test 7: Escalation timing boundary checks
    executeCase('Test 7', 'SLA Timing Boundaries', function (assert) {
      CycleService.syncCycles(baseDate);
      const beforeAlert = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 11, 55, 0));
      assert(beforeAlert.managerAlertsTriggered === 0, 'No alert should fire before Due+1h (11:55).');

      const atAlert = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 12, 0, 0));
      assert(atAlert.managerAlertsTriggered === 1, 'Manager alert should fire at Due+1h (12:00).');

      const beforeEsc = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 15, 55, 0));
      assert(beforeEsc.leadershipEscalationsTriggered === 0, 'No escalation should fire before Ack SLA 4h (15:55).');

      const atEsc = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 16, 0, 0));
      assert(atEsc.leadershipEscalationsTriggered === 1, 'Leadership escalation should fire at 4h mark (16:00).');
      return 'Exact boundaries verified: 11:55 (0 alerts) -> 12:00 (1 alert) -> 15:55 (0 esc) -> 16:00 (1 esc).';
    });

    // Test 8: Idempotency — no duplicate cycles, completions, or alert emails
    executeCase('Test 8', 'Idempotency (No Duplicates on Re-Run)', function (assert) {
      CycleService.syncCycles(baseDate);
      CycleService.syncCycles(baseDate);
      CycleService.syncCycles(baseDate);

      const pendingAfterSync = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      assert(pendingAfterSync.length === 4, 'Expected exactly 4 active cycles after 3 syncs, got ' + pendingAfterSync.length);

      // Run SLA check 3 times at 12:05 and 3 times at 16:10
      const a1 = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 12, 5, 0));
      const a2 = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 12, 10, 0));
      const a3 = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 12, 15, 0));
      assert(a1.managerAlertsTriggered === 1 && a2.managerAlertsTriggered === 0 && a3.managerAlertsTriggered === 0, 'Expected zero duplicate manager alerts.');

      const e1 = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 16, 10, 0));
      const e2 = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 16, 20, 0));
      assert(e1.leadershipEscalationsTriggered === 1 && e2.leadershipEscalationsTriggered === 0, 'Expected zero duplicate leadership escalations.');

      // Double completion attempt
      const c1 = TaskService.completeTaskByCycleId('TSK-002_2026-12-01', 'TKT-888', 'Employee B', 'In-Sheet', new Date(2026, 11, 1, 14, 0, 0));
      const c2 = TaskService.completeTaskByCycleId('TSK-002_2026-12-01', 'TKT-888', 'Employee B', 'In-Sheet', new Date(2026, 11, 1, 14, 5, 0));
      const logCount = SheetRepository.readTable(Config.SHEETS.COMPLETION_LOG, Config.LAYOUT.LOG_HEADER_ROW).rows.length;
      assert(c1.ok && !c1.alreadyCompleted && c2.alreadyCompleted && logCount === 1, 'Expected exactly 1 Completion Log row.');
      return '3x syncCycles, 3x alert checks, 2x escalation checks, and 2x completion calls produced 0 duplicates.';
    });

    // Restore clean demo state and write Test Report tab
    SetupService.initializeWorkbook(true);
    writeTestReportSheet(results);

    const passed = results.filter(function (r) { return r.status === 'PASS'; }).length;
    return {
      total: results.length,
      passed: passed,
      failed: results.length - passed,
      results: results
    };
  }

  function writeTestReportSheet(results) {
    const ss = SheetRepository.getSpreadsheet();
    let sheet = ss.getSheetByName(Config.SHEETS.TEST_REPORT);
    if (!sheet) {
      sheet = ss.insertSheet(Config.SHEETS.TEST_REPORT);
    } else {
      sheet.clear();
      sheet.clearConditionalFormatRules();
    }
    sheet.setTabColor('#0F172A');

    const T = Config.THEME;
    const headers = ['Test ID', 'Scenario', 'Result', 'Duration (ms)', 'Observed Verification Evidence'];
    sheet.getRange(1, 1, 1, headers.length).merge()
      .setValue('AI OPERATIONS — AUTOMATED TEST SUITE REPORT (TESTS 1–8)')
      .setBackground(T.NAVY).setFontColor(T.WHITE).setFontFamily(T.FONT_FAMILY).setFontSize(13).setFontWeight('bold')
      .setVerticalAlignment('middle');
    sheet.setRowHeight(1, 36);

    const passedCount = results.filter(function (r) { return r.status === 'PASS'; }).length;
    sheet.getRange(2, 1, 1, headers.length).merge()
      .setValue('Summary: ' + passedCount + ' / ' + results.length + ' tests passed • Executed at ' + DateUtils.formatDateTime(new Date(), 'Asia/Kolkata'))
      .setBackground('#F1F5F9').setFontColor(T.SLATE_DARK).setFontFamily(T.FONT_FAMILY).setFontSize(10)
      .setVerticalAlignment('middle');
    sheet.setRowHeight(2, 24);

    sheet.getRange(4, 1, 1, headers.length).setValues([headers])
      .setBackground(T.INDIGO).setFontColor(T.WHITE).setFontFamily(T.FONT_FAMILY).setFontSize(10).setFontWeight('bold')
      .setVerticalAlignment('middle');
    sheet.setRowHeight(4, 30);

    const rows = results.map(function (r) {
      return [r.id, r.name, r.status, r.durationMs, r.evidence];
    });
    sheet.getRange(5, 1, rows.length, headers.length).setValues(rows)
      .setFontFamily(T.FONT_FAMILY).setFontSize(10).setVerticalAlignment('middle').setWrap(true);
    sheet.getRange(4, 1, rows.length + 1, headers.length)
      .setBorder(true, true, true, true, true, true, T.BORDER, SpreadsheetApp.BorderStyle.SOLID);

    const statusRange = sheet.getRange(5, 3, rows.length, 1);
    sheet.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('PASS')
        .setBackground(T.GREEN_BG).setFontColor(T.GREEN_FG).setBold(true).setRanges([statusRange]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('FAIL')
        .setBackground(T.RED_BG).setFontColor(T.RED_FG).setBold(true).setRanges([statusRange]).build()
    ]);

    [90, 270, 90, 110, 520].forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });
  }

  return {
    runAllTests
  };
})();
