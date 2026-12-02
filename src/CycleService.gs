/**
 * Manages recurring task cycle generation, status updates, and next-cycle scheduling.
 * Guarantees idempotency via deterministic Cycle IDs (TaskID_YYYY-MM-DD).
 */
const CycleService = (function () {
  /**
   * Synchronizes active cycles in Pending Tasks against Task Master for `referenceNow`.
   * - Archives completed cycles older than ARCHIVE_COMPLETED_AFTER_DAYS.
   * - Spawns due cycles without creating duplicates.
   * - Updates live Status (Pending, Due Today, Overdue, Escalated).
   */
  function syncCycles(referenceNow) {
    return SheetRepository.withScriptLock(function () {
      const now = referenceNow ? new Date(referenceNow) : new Date();
      const settings = SheetRepository.getSettings();
      const tz = DateUtils.getTimeZone(settings);
      const workingDaysCsv = settings.WORKING_DAYS || 'Mon,Tue,Wed,Thu,Fri';
      const archiveDays = Number(settings.ARCHIVE_COMPLETED_AFTER_DAYS || 1);
      const todayDate = DateUtils.parseDateOnly(now, tz);
      const todayStr = DateUtils.formatDate(todayDate, tz);

      const masterTable = SheetRepository.readTable(Config.SHEETS.TASK_MASTER, Config.LAYOUT.MASTER_HEADER_ROW);
      const pendingTable = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW);
      const logTable = SheetRepository.readTable(Config.SHEETS.COMPLETION_LOG, Config.LAYOUT.LOG_HEADER_ROW);

      // 1. Archive old completed rows from Pending Tasks (already persisted in Completion Log)
      const rowsToDelete = [];
      const completedLogIds = {};
      logTable.rows.forEach(function (r) {
        if (r['Cycle ID']) completedLogIds[String(r['Cycle ID']).trim()] = true;
      });

      const remainingPendingRows = [];
      pendingTable.rows.forEach(function (row) {
        const status = String(row['Status'] || '').trim();
        const cycleId = String(row['Cycle ID'] || '').trim();
        if (status === Config.STATUS.COMPLETED && completedLogIds[cycleId]) {
          const completedAt = row['Completed At'] ? new Date(row['Completed At']) : null;
          if (completedAt && DateUtils.diffDays(todayDate, completedAt, tz) >= archiveDays) {
            rowsToDelete.push(row._rowNumber);
            return;
          }
        }
        remainingPendingRows.push(row);
      });

      if (rowsToDelete.length > 0) {
        SheetRepository.deleteRows(Config.SHEETS.PENDING_TASKS, rowsToDelete);
      }

      // Re-index existing cycles after archiving
      const existingPendingByCycleId = {};
      const openCyclesByTaskId = {};
      remainingPendingRows.forEach(function (row) {
        const cId = String(row['Cycle ID'] || '').trim();
        const tId = String(row['Task ID'] || '').trim();
        if (cId) existingPendingByCycleId[cId] = row;
        if (tId && String(row['Status']).trim() !== Config.STATUS.COMPLETED) {
          openCyclesByTaskId[tId] = true;
        }
      });

      // 2. Refresh status on currently open rows in Pending Tasks
      const refreshedTable = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW);
      refreshedTable.rows.forEach(function (row) {
        const status = String(row['Status'] || '').trim();
        if (status === Config.STATUS.COMPLETED || status === Config.STATUS.ESCALATED) {
          return;
        }
        const computedStatus = computeCycleStatus(row['Due Date'], row['Due Time'], now, tz);
        if (computedStatus !== status) {
          SheetRepository.updateRowFields(
            Config.SHEETS.PENDING_TASKS,
            Config.LAYOUT.PENDING_HEADER_ROW,
            row._rowNumber,
            { Status: computedStatus }
          );
        }
      });

      // 3. Spawn new due cycles from Task Master (batched for fast Sheets I/O)
      const pendingSheet = SheetRepository.getSheet(Config.SHEETS.PENDING_TASKS);
      const rowsToAppend = [];

      masterTable.rows.forEach(function (task) {
        if (!isTruthy(task['Active'])) return;

        const taskId = String(task['Task ID'] || '').trim();
        if (!taskId) return;

        const cycleDays = Number(task['Cycle Days']) || 1;
        const workingDaysOnly = isTruthy(task['Working Days Only']);
        const dueTime = DateUtils.formatTime(task['Due Time'], tz);

        let targetDueDate = null;
        if (cycleDays === 1) {
          // Daily task: spawn one cycle per working day once start date is reached
          const startDate = DateUtils.parseDateOnly(task['Start Date'] || todayDate, tz);
          if (startDate && todayDate.getTime() < startDate.getTime()) return;
          if (workingDaysOnly && !DateUtils.isWorkingDay(todayDate, workingDaysCsv, tz)) return;
          targetDueDate = todayDate;
        } else {
          // Periodic task (7, 15, 30 days): spawn only when Next Due Date <= today and no open cycle exists
          if (openCyclesByTaskId[taskId]) return;
          const nextDue = DateUtils.parseDateOnly(task['Next Due Date'] || task['Start Date'] || todayDate, tz);
          if (!nextDue || nextDue.getTime() > todayDate.getTime()) return;
          targetDueDate = workingDaysOnly
            ? DateUtils.snapToWorkingDay(nextDue, workingDaysCsv, tz)
            : nextDue;
        }

        const cycleId = DateUtils.buildCycleId(taskId, targetDueDate, tz);
        if (existingPendingByCycleId[cycleId] || completedLogIds[cycleId]) {
          return; // Idempotent guard: never create duplicate cycles
        }

        const dueDateStr = DateUtils.formatDate(targetDueDate, tz);
        const initialStatus = computeCycleStatus(dueDateStr, dueTime, now, tz);

        const newRow = {
          'Cycle ID': cycleId,
          'Task ID': taskId,
          'Task Name': task['Task Name'],
          'Assigned To': task['Assigned To'],
          'Priority': task['Priority'] || 'P2 - Normal',
          'Frequency': task['Frequency'],
          'Due Date': dueDateStr,
          'Due Time': dueTime,
          'Status': initialStatus,
          'Required Proof': task['Proof Type'],
          'Ticket ID / Proof': '',
          'Mark Done': false,
          'Completed By': '',
          'Completed At': '',
          'Verification Status': '',
          'Alert / Ack Status': Config.ALERT_STATUS.NONE,
          'Manager Ack': false,
          'Manager Alert Sent At': '',
          'Manager Ack At': '',
          'Escalated At': ''
        };

        rowsToAppend.push(newRow);
        existingPendingByCycleId[cycleId] = newRow;
        openCyclesByTaskId[taskId] = true;
      });

      if (rowsToAppend.length > 0) {
        const batchRes = SheetRepository.appendRecords(
          Config.SHEETS.PENDING_TASKS,
          Config.LAYOUT.PENDING_HEADER_ROW,
          rowsToAppend
        );
        applyCheckboxesToPendingRange(pendingSheet, batchRes.startRow, batchRes.count);
      }

      EscalationService.refreshManagerQueueInternal(now);

      return {
        syncedAt: DateUtils.formatDateTime(now, tz),
        today: todayStr,
        archivedCount: rowsToDelete.length,
        spawnedCount: rowsToAppend.length
      };
    });
  }

  /**
   * Closes the current cycle in Task Master and schedules the next due date automatically.
   */
  function advanceTaskCycle(taskId, completedAt, proofValue) {
    const settings = SheetRepository.getSettings();
    const tz = DateUtils.getTimeZone(settings);
    const workingDaysCsv = settings.WORKING_DAYS || 'Mon,Tue,Wed,Thu,Fri';
    const masterTable = SheetRepository.readTable(Config.SHEETS.TASK_MASTER, Config.LAYOUT.MASTER_HEADER_ROW);
    const taskRow = masterTable.rows.find(function (r) {
      return String(r['Task ID']).trim() === String(taskId).trim();
    });
    if (!taskRow) return null;

    const cycleDays = Number(taskRow['Cycle Days']) || 1;
    const workingDaysOnly = isTruthy(taskRow['Working Days Only']);
    const completionDate = new Date(completedAt);
    const nextDue = DateUtils.computeNextDueDate(
      completionDate,
      cycleDays,
      workingDaysOnly,
      workingDaysCsv,
      tz
    );
    const nextDueStr = DateUtils.formatDate(nextDue, tz);

    SheetRepository.updateRowFields(
      Config.SHEETS.TASK_MASTER,
      Config.LAYOUT.MASTER_HEADER_ROW,
      taskRow._rowNumber,
      {
        'Next Due Date': nextDueStr,
        'Last Completed At': DateUtils.formatDateTime(completionDate, tz),
        'Last Proof / Ticket ID': proofValue || ''
      }
    );

    return {
      taskId: taskId,
      nextDueDate: nextDueStr
    };
  }

  function computeCycleStatus(dueDateVal, dueTimeStr, now, tz) {
    const dueDate = DateUtils.parseDateOnly(dueDateVal, tz);
    const today = DateUtils.parseDateOnly(now, tz);
    if (!dueDate || !today) return Config.STATUS.PENDING;

    if (dueDate.getTime() > today.getTime()) {
      return Config.STATUS.PENDING;
    }
    const dueDateTime = DateUtils.combineDateAndTime(dueDate, dueTimeStr, tz);
    if (dueDateTime && now.getTime() > dueDateTime.getTime()) {
      return Config.STATUS.OVERDUE;
    }
    if (dueDate.getTime() < today.getTime()) {
      return Config.STATUS.OVERDUE;
    }
    return Config.STATUS.DUE_TODAY;
  }

  function applyCheckboxesToPendingRange(sheet, startRow, numRows) {
    if (!numRows || numRows <= 0) return;
    const headers = Config.HEADERS.PENDING_TASKS;
    const markDoneCol = headers.indexOf('Mark Done') + 1;
    const mgrAckCol = headers.indexOf('Manager Ack') + 1;
    if (markDoneCol > 0) sheet.getRange(startRow, markDoneCol, numRows, 1).insertCheckboxes();
    if (mgrAckCol > 0) sheet.getRange(startRow, mgrAckCol, numRows, 1).insertCheckboxes();
  }

  function applyCheckboxesToPendingRow(sheet, rowNumber) {
    applyCheckboxesToPendingRange(sheet, rowNumber, 1);
  }

  function isTruthy(val) {
    return val === true || String(val).trim().toUpperCase() === 'TRUE';
  }

  return {
    syncCycles,
    advanceTaskCycle,
    computeCycleStatus,
    applyCheckboxesToPendingRow
  };
})();
