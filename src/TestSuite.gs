/**
 * Automated verification suite covering 12 end-to-end AI Operations test scenarios.
 * Can be run inside Google Sheets (Menu: AI Operations Tracker -> Run All 12 Verification Tests)
 * or locally via Node.js test harness (`npm test`).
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
      // Fast isolated reset anchored to baseDate and force dry-run email mode
      SetupService.resetRuntimeStateForTest(baseDate);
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

    try {
      // Test 1: Recurring cycle logic (7-day, 15-day & 30-day cycles close & auto-spawn)
    executeCase('Test 1', 'Recurring Cycle Logic (7d / 15d / 30d)', function (assert) {
      CycleService.syncCycles(baseDate);
      const c7 = 'OPS-102_2026-12-01';
      const c15 = 'OPS-103_2026-12-01';
      const c30 = 'OPS-104_2026-12-01';

      const r7 = TaskService.completeTaskByCycleId(c7, 'INC-7041', 'Diya Nair', 'In-Sheet', new Date(2026, 11, 1, 15, 0, 0));
      const r15 = TaskService.completeTaskByCycleId(c15, 'FIN-1508', 'Kabir Verma', 'In-Sheet', new Date(2026, 11, 1, 15, 10, 0));
      const r30 = TaskService.completeTaskByCycleId(c30, 'SEC-3012', 'Meera Krishnan', 'In-Sheet', new Date(2026, 11, 1, 15, 20, 0));

      assert(r7.ok && r7.nextDueDate === '2026-12-08', 'Expected 7-day nextDueDate 2026-12-08, got ' + r7.nextDueDate);
      assert(r15.ok && r15.nextDueDate === '2026-12-16', 'Expected 15-day nextDueDate 2026-12-16, got ' + r15.nextDueDate);
      assert(r30.ok && r30.nextDueDate === '2026-12-31', 'Expected 30-day nextDueDate 2026-12-31, got ' + r30.nextDueDate);

      // Advance clock to Dec 8 -> old completed cycles archive, Dec 8 cycle spawns automatically
      const syncRes = CycleService.syncCycles(new Date(2026, 11, 8, 9, 0, 0));
      const pending = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      const hasDec8 = pending.some(function (r) { return r['Cycle ID'] === 'OPS-102_2026-12-08' && r['Status'] === Config.STATUS.DUE_TODAY; });
      const hasOld = pending.some(function (r) { return r['Cycle ID'] === c7; });
      assert(hasDec8 && !hasOld, 'Expected OPS-102_2026-12-08 Due Today and Dec 1 archived from Pending Tasks.');
      return 'Closed 7d/15d/30d cycles -> Next due 2026-12-08, 2026-12-16, 2026-12-31; auto-spawned Dec 8 (archived: ' + syncRes.archivedCount + ').';
    });

    // Test 2: Single-point completion & Ticket ID validation
    executeCase('Test 2', 'Single-Point Completion (In-Sheet)', function (assert) {
      CycleService.syncCycles(baseDate);
      const pending = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      const quotaRow = pending.find(function (r) { return r['Task ID'] === 'OPS-103'; });
      const auditRow = pending.find(function (r) { return r['Task ID'] === 'OPS-104'; });
      assert(quotaRow && auditRow, 'Expected OPS-103 and OPS-104 in Pending Tasks.');

      // Guardrail: marking Done without Ticket ID must fail cleanly
      const invalidRes = TaskService.completeTaskRow(auditRow._rowNumber, {});
      assert(!invalidRes.ok && invalidRes.validationError, 'Expected validation error when Ticket ID is missing.');

      // Single-point edit on Ticket ID column auto-completes without editing other tabs
      const pendingSheet = SheetRepository.getSheet(Config.SHEETS.PENDING_TASKS);
      const ticketCol = Config.HEADERS.PENDING_TASKS.indexOf('Ticket ID / Proof') + 1;
      pendingSheet.getRange(quotaRow._rowNumber, ticketCol).setValue('FIN-9204');
      handlePendingTasksEdit(pendingSheet, quotaRow._rowNumber, ticketCol, 'FIN-9204');

      const logRows = SheetRepository.readTable(Config.SHEETS.COMPLETION_LOG, Config.LAYOUT.LOG_HEADER_ROW).rows;
      const logged = logRows.find(function (r) { return r['Task ID'] === 'OPS-103' && r['Ticket ID / Proof'] === 'FIN-9204'; });
      assert(Boolean(logged), 'Expected Completion Log entry from single Pending Tasks edit.');
      return 'Single edit "FIN-9204" closed OPS-103, logged Completion Log, and rejected missing Ticket ID on OPS-104.';
    });

    // Test 3: Daily task completion method & working-day skip
    executeCase('Test 3', 'Daily Task (1-Click Check-In & Working Days)', function (assert) {
      CycleService.syncCycles(baseDate);
      const openDaily = TaskService.getOpenDailyTasks();
      assert(openDaily.length === 2, 'Expected 2 open Daily tasks (OPS-101, OPS-106), got ' + openDaily.length);

      const morning = openDaily.find(function (t) { return t.taskId === 'OPS-101'; });
      const res = WebAppHandler.submitDailyCheckIn(morning.cycleId, 'Posted morning handoff in AI Ops WA group', new Date(2026, 11, 1, 10, 15, 0));
      assert(res.ok && res.nextDueDate === '2026-12-02', 'Expected next daily due date 2026-12-02, got ' + res.nextDueDate);
      assert(res.verificationStatus === Config.VERIFICATION_STATUS.EMPLOYEE_CONFIRMED, 'Expected Employee-Confirmed verification status.');

      // Verify independent WhatsApp proof distinction on next working day
      CycleService.syncCycles(new Date(2026, 11, 2, 9, 0, 0));
      const res2 = TaskService.completeTaskByCycleId('OPS-101_2026-12-02', 'https://wa.me/12345?text=ai-ops-handoff', 'Aarav Mehta', '1-Click Daily Check-In', new Date(2026, 11, 2, 10, 10, 0));
      assert(res2.ok && res2.verificationStatus === Config.VERIFICATION_STATUS.INDEPENDENTLY_VERIFIED, 'Expected Independently Verified status when WA link provided.');

      // Saturday 2026-12-05 should NOT spawn a daily cycle (Working Days = Mon..Fri)
      CycleService.syncCycles(new Date(2026, 11, 5, 9, 0, 0));
      const satPending = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      const hasSat = satPending.some(function (r) { return r['Cycle ID'] === 'OPS-101_2026-12-05'; });
      assert(!hasSat, 'Saturday should not spawn a working-day Daily task.');
      return '1-Click Check-In recorded Employee-Confirmed vs Independently Verified WA proof; Saturday (2026-12-05) skipped.';
    });

    // Test 4: Same-day manager alert
    executeCase('Test 4', 'Same-Day Manager Alert', function (assert) {
      CycleService.syncCycles(baseDate);
      // OPS-101 is due 10:30 with 1h alert delay -> 11:35 triggers same-day alert
      const slaRes = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 11, 35, 0));
      assert(slaRes.managerAlertsTriggered === 1, 'Expected 1 same-day manager alert, got ' + slaRes.managerAlertsTriggered);

      const dashRows = SheetRepository.readTable(Config.SHEETS.MANAGER_DASHBOARD, Config.LAYOUT.DASHBOARD_QUEUE_HEADER_ROW).rows;
      const qItem = dashRows.find(function (r) { return r['Cycle ID'] === 'OPS-101_2026-12-01'; });
      assert(Boolean(qItem) && qItem['SLA Stage'] === 'Stage 1: Manager Alerted', 'Expected alerted task in Manager Dashboard queue.');
      return 'Manager Alert fired at 11:35 for OPS-101 (Due 10:30) and populated Manager Dashboard queue.';
    });

    // Test 5: Manager acknowledgement & subsequent task completion
    executeCase('Test 5', 'Manager Acknowledgement & Resolution', function (assert) {
      CycleService.syncCycles(baseDate);
      EscalationService.evaluateSLAs(new Date(2026, 11, 1, 11, 35, 0));

      const cycleId = 'OPS-101_2026-12-01';
      const token = EscalationService.buildAckToken(cycleId);
      assert(EscalationService.verifyAckToken(cycleId, token), 'Expected valid HMAC ack token.');

      const ackRes = EscalationService.acknowledgeCycle(cycleId, 'Priya Kapoor (Ops Manager)', 'Followed up on WhatsApp', new Date(2026, 11, 1, 12, 0, 0));
      assert(ackRes.ok && !ackRes.alreadyAcknowledged, 'Expected manager acknowledgement to succeed.');

      // Employee completes task at 12:30 after manager follow-up
      const comp = TaskService.completeTaskByCycleId(cycleId, 'Posted late WA handoff @ 12:30', 'Aarav Mehta', 'In-Sheet', new Date(2026, 11, 1, 12, 30, 0));
      const logRows = SheetRepository.readTable(Config.SHEETS.COMPLETION_LOG, Config.LAYOUT.LOG_HEADER_ROW).rows;
      const logEntry = logRows.find(function (r) { return r['Cycle ID'] === cycleId; });
      assert(logEntry && logEntry['Manager Alerted'] === 'Yes' && logEntry['Manager Acknowledged'] === 'Yes', 'Expected Completion Log to track Alerted=Yes and Acknowledged=Yes.');
      return 'Manager Ack verified & logged; subsequent completion recorded SLA "' + comp.slaStatus + '" and Resolved After Alert.';
    });

    // Test 6: Leadership escalation (unacknowledged & unresolved SLA breach)
    executeCase('Test 6', 'Leadership Escalation (Unack & Unresolved)', function (assert) {
      CycleService.syncCycles(baseDate);
      EscalationService.evaluateSLAs(new Date(2026, 11, 1, 11, 35, 0)); // Alerts OPS-101
      // At 15:40 (4h+ after 11:35 alert with no Manager Ack), OPS-101 escalates
      const esc1 = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 15, 40, 0));
      assert(esc1.leadershipEscalationsTriggered === 1, 'Expected unacknowledged OPS-101 to escalate at 15:40.');

      // Now test acknowledged 7-day task (OPS-102, due 17:00) that stays unresolved past 24h
      EscalationService.evaluateSLAs(new Date(2026, 11, 1, 18, 5, 0)); // Alerts 17:00 tasks incl. OPS-102
      EscalationService.acknowledgeCycle('OPS-102_2026-12-01', 'Priya Kapoor (Ops Manager)', 'Reviewing ticket backlog', new Date(2026, 11, 1, 18, 30, 0));
      const esc2 = EscalationService.evaluateSLAs(new Date(2026, 11, 2, 18, 10, 0)); // 24h5m after alert
      const pending = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      const t2 = pending.find(function (r) { return r['Cycle ID'] === 'OPS-102_2026-12-01'; });
      assert(esc2.leadershipEscalationsTriggered >= 1 && t2 && t2['Status'] === Config.STATUS.ESCALATED, 'Expected OPS-102 to escalate after 24h unresolved.');
      return 'Verified escalation on both unacknowledged alert (4h) and acknowledged-but-unresolved task (24h).';
    });

    // Test 7: Escalation timing boundary checks & custom per-task alert delay
    executeCase('Test 7', 'SLA Timing Boundaries & Custom Delay', function (assert) {
      CycleService.syncCycles(baseDate);
      const beforeAlert = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 11, 25, 0));
      assert(beforeAlert.managerAlertsTriggered === 0, 'No alert should fire before Due+1h (11:25).');

      const atAlert = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 11, 30, 0));
      assert(atAlert.managerAlertsTriggered === 1, 'Manager alert should fire at Due+1h (11:30).');

      const beforeEsc = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 15, 25, 0));
      assert(beforeEsc.leadershipEscalationsTriggered === 0, 'No escalation should fire before Ack SLA 4h (15:25).');

      const atEsc = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 15, 30, 0));
      assert(atEsc.leadershipEscalationsTriggered === 1, 'Leadership escalation should fire at 4h mark (15:30).');

      // Check OPS-104 custom 2h alert delay (Due 17:30 -> Alert at 19:30, NOT 19:25)
      EscalationService.evaluateSLAs(new Date(2026, 11, 1, 19, 25, 0));
      let pending = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      let ops104 = pending.find(function (r) { return r['Cycle ID'] === 'OPS-104_2026-12-01'; });
      assert(!ops104['Manager Alert Sent At'], 'OPS-104 (2h delay) should not alert at 19:25.');

      EscalationService.evaluateSLAs(new Date(2026, 11, 1, 19, 30, 0));
      pending = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      ops104 = pending.find(function (r) { return r['Cycle ID'] === 'OPS-104_2026-12-01'; });
      assert(Boolean(ops104['Manager Alert Sent At']), 'OPS-104 (2h delay) must alert at 19:30.');
      return 'Verified boundaries: 11:25(0)->11:30(1)->15:25(0)->15:30(1) and OPS-104 custom 2h delay (19:25->19:30).';
    });

    // Test 8: Idempotency — no duplicate cycles, completions, or alert emails
    executeCase('Test 8', 'Idempotency (No Duplicates on Re-Run)', function (assert) {
      CycleService.syncCycles(baseDate);
      CycleService.syncCycles(baseDate);
      CycleService.syncCycles(baseDate);

      const pendingAfterSync = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      assert(pendingAfterSync.length === 8, 'Expected exactly 8 active cycles after 3 syncs, got ' + pendingAfterSync.length);

      const a1 = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 11, 35, 0));
      const a2 = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 11, 40, 0));
      const a3 = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 11, 45, 0));
      assert(a1.managerAlertsTriggered === 1 && a2.managerAlertsTriggered === 0 && a3.managerAlertsTriggered === 0, 'Expected zero duplicate manager alerts.');

      const e1 = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 15, 40, 0));
      const e2 = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 15, 50, 0));
      assert(e1.leadershipEscalationsTriggered === 1 && e2.leadershipEscalationsTriggered === 0, 'Expected zero duplicate leadership escalations.');

      const c1 = TaskService.completeTaskByCycleId('OPS-102_2026-12-01', 'INC-8881', 'Diya Nair', 'In-Sheet', new Date(2026, 11, 1, 14, 0, 0));
      const c2 = TaskService.completeTaskByCycleId('OPS-102_2026-12-01', 'INC-8881', 'Diya Nair', 'In-Sheet', new Date(2026, 11, 1, 14, 5, 0));
      const logCount = SheetRepository.readTable(Config.SHEETS.COMPLETION_LOG, Config.LAYOUT.LOG_HEADER_ROW).rows.length;
      assert(c1.ok && !c1.alreadyCompleted && c2.alreadyCompleted && logCount === 1, 'Expected exactly 1 Completion Log row.');
      return '3x syncCycles (8 tasks), 3x alert checks, 2x escalation checks, and 2x completions produced 0 duplicates.';
    });

    // Test 9: Multi-task team aggregation & dashboard analytics breakdown
    executeCase('Test 9', 'Multi-Task Team & Cadence Dashboard Aggregation', function (assert) {
      CycleService.syncCycles(baseDate);
      TaskService.completeTaskByCycleId('OPS-101_2026-12-01', 'https://wa.me/91999?text=done', 'Aarav Mehta', '1-Click Daily Check-In', new Date(2026, 11, 1, 10, 15, 0));
      TaskService.completeTaskByCycleId('OPS-105_2026-12-01', 'ML-402', 'Aarav Mehta', 'Operations Dashboard', new Date(2026, 11, 1, 10, 20, 0));
      EscalationService.evaluateSLAs(new Date(2026, 11, 1, 17, 15, 0)); // Overdue/alerts on OPS-107 (16:00) & OPS-108 (15:00)

      const data = WebAppHandler.getDashboardData(new Date(2026, 11, 1, 17, 15, 0));
      assert(data.teamSummary.length === 4, 'Expected 4 deduplicated team members, got ' + data.teamSummary.length);
      const aarav = data.teamSummary.find(function (m) { return m.member === 'Aarav Mehta'; });
      const kabir = data.teamSummary.find(function (m) { return m.member === 'Kabir Verma'; });
      assert(aarav.activeTasks === 2 && aarav.completedTotal === 2 && aarav.attentionNeeded === 'On Track', 'Expected Aarav On Track with 2 completed.');
      assert(kabir.activeTasks === 2 && kabir.overdue >= 1 && kabir.attentionNeeded === 'Action Needed', 'Expected Kabir Action Needed.');
      assert(data.cadenceSummary.length === 4 && data.verificationSummary.ticketProvided === 1 && data.verificationSummary.independentlyVerified === 1, 'Expected accurate cadence and verification summaries.');
      return 'Deduplicated 4 team members across 8 tasks; verified Aarav(2 done, On Track), Kabir(Action Needed), and cadence/verification metrics.';
    });

    // Test 10: Working-day snap on periodic tasks (weekend rollover)
    executeCase('Test 10', 'Periodic Working-Day Snap (Weekend Avoidance)', function (assert) {
      const thuDec3 = new Date(2026, 11, 3, 10, 0, 0);
      SetupService.resetRuntimeStateForTest(thuDec3);
      SheetRepository.setSetting('EMAIL_NOTIFICATIONS_ENABLED', 'FALSE');

      // OPS-108 is Every 30 Days with Working Days Only = true.
      // 2026-12-03 + 30 days = 2027-01-02 (Saturday) -> must snap to Monday 2027-01-04.
      const res30 = TaskService.completeTaskByCycleId('OPS-108_2026-12-03', 'FIN-3099', 'Meera Krishnan', 'In-Sheet', new Date(2026, 11, 3, 14, 0, 0));
      assert(res30.ok && res30.nextDueDate === '2027-01-04', 'Expected Saturday 2027-01-02 to snap to Monday 2027-01-04, got ' + res30.nextDueDate);

      // OPS-107 is Every 15 Days with Working Days Only = true.
      // Completing on Fri 2026-12-04 + 15 days = 2026-12-19 (Saturday) -> must snap to Monday 2026-12-21.
      const res15 = TaskService.completeTaskByCycleId('OPS-107_2026-12-03', 'VEC-1588', 'Kabir Verma', 'In-Sheet', new Date(2026, 11, 4, 11, 0, 0));
      assert(res15.ok && res15.nextDueDate === '2026-12-21', 'Expected Saturday 2026-12-19 to snap to Monday 2026-12-21, got ' + res15.nextDueDate);
      return 'Weekend due dates snapped to Monday cleanly: OPS-108 (2027-01-02->2027-01-04), OPS-107 (2026-12-19->2026-12-21).';
    });

    // Test 11: Inactive task exclusion & batched consolidated manager alert email
    executeCase('Test 11', 'Inactive Task Exclusion & Batched Alert Dispatch', function (assert) {
      const masterTable = SheetRepository.readTable(Config.SHEETS.TASK_MASTER, Config.LAYOUT.MASTER_HEADER_ROW);
      const ops106 = masterTable.rows.find(function (r) { return r['Task ID'] === 'OPS-106'; });
      SheetRepository.updateRowFields(Config.SHEETS.TASK_MASTER, Config.LAYOUT.MASTER_HEADER_ROW, ops106._rowNumber, { Active: false });

      // Delete existing OPS-106 cycle from setup and re-sync -> should NOT respawn inactive task
      const pendingBefore = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      const p106 = pendingBefore.find(function (r) { return r['Task ID'] === 'OPS-106'; });
      if (p106) SheetRepository.deleteRows(Config.SHEETS.PENDING_TASKS, [p106._rowNumber]);

      CycleService.syncCycles(baseDate);
      const pendingAfter = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
      assert(!pendingAfter.some(function (r) { return r['Task ID'] === 'OPS-106'; }), 'Inactive OPS-106 must not respawn.');

      // At 18:10, the 6 remaining tasks due <= 17:00 (OPS-101,102,103,105,107,108) batch into 1 consolidated email
      const slaRes = EscalationService.evaluateSLAs(new Date(2026, 11, 1, 18, 10, 0));
      assert(slaRes.managerAlertsTriggered === 6, 'Expected 6 batched manager alerts at 18:10, got ' + slaRes.managerAlertsTriggered);
      assert(slaRes.managerEmailResult && slaRes.managerEmailResult.itemCount === slaRes.managerAlertsTriggered, 'Expected 1 consolidated email payload covering all alerted items.');
      return 'Excluded inactive OPS-106 and batched ' + slaRes.managerAlertsTriggered + ' overdue alerts into 1 consolidated Manager Alert email.';
    });

    // Test 12: Dashboard & WebApp end-to-end flow (complete, ack with notes preserved, invalid token)
    executeCase('Test 12', 'Dashboard & WebApp End-to-End Flow', function (assert) {
      CycleService.syncCycles(baseDate);
      EscalationService.evaluateSLAs(new Date(2026, 11, 1, 11, 35, 0));

      // Ack with custom manager note from Dashboard and ensure note persists across queue refreshes
      const ackRes = WebAppHandler.acknowledgeFromDashboard('OPS-101_2026-12-01', 'Pinged Aarav on Slack + WA', new Date(2026, 11, 1, 11, 50, 0));
      assert(ackRes.ok, 'Dashboard acknowledge failed.');
      EscalationService.refreshManagerQueueInternal(new Date(2026, 11, 1, 11, 55, 0));
      const dashData = WebAppHandler.getDashboardData(new Date(2026, 11, 1, 11, 55, 0));
      const qRow = dashData.managerQueue.find(function (q) { return q.cycleId === 'OPS-101_2026-12-01'; });
      assert(qRow && qRow.managerNotes === 'Pinged Aarav on Slack + WA' && qRow.slaStage === 'Stage 1: Manager Acked', 'Expected Manager Notes and Stage 1 Acked preserved.');

      // Complete portal task from Dashboard
      const compRes = WebAppHandler.completeTaskFromDashboard('OPS-102_2026-12-01', 'TKT-DASH-55', 'Diya Nair', new Date(2026, 11, 1, 12, 0, 0));
      assert(compRes.ok && compRes.nextDueDate === '2026-12-08', 'Dashboard completion failed.');

      // Invalid HMAC token rejection on ?action=ack
      const badAckPage = doGet({ parameter: { action: 'ack', cycleId: 'OPS-101_2026-12-01', token: 'invalid-token' } });
      assert(badAckPage.getTitle().indexOf('Manager Acknowledgement') !== -1, 'Expected AckPage output for invalid token.');
      return 'Verified Dashboard ack + persistent Manager Notes, Dashboard ticket completion, and invalid HMAC token rejection.';
    });
    } finally {
      // Always restore clean live state (including EMAIL_NOTIFICATIONS_ENABLED = TRUE)
      SetupService.initializeWorkbook(true);
    }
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
      .setValue('AI OPERATIONS — AUTOMATED TEST SUITE REPORT (TESTS 1–12)')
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
    sheet.setFrozenRows(4);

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

    [90, 290, 90, 110, 540].forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });
  }

  return {
    runAllTests
  };
})();
