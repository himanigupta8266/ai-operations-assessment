/**
 * Builds clean HTML alert emails and dispatches them via MailApp.
 * Supports safe dry-run mode when EMAIL_NOTIFICATIONS_ENABLED is FALSE or in automated tests.
 */
const NotificationService = (function () {
  function sendManagerAlertEmail(items, settings, tz) {
    const recipient = String(settings.MANAGER_EMAIL || '').trim();
    const sheetUrl = getSpreadsheetUrl();
    const webAppUrl = resolveWebAppUrl(settings);
    const subject = '[AI Operations] Action Required: ' + items.length + ' Pending Recurring Task(s)';

    const rowsHtml = items.map(function (item) {
      const ackButton = webAppUrl
        ? '<a href="' + escapeHtml(buildAckUrl(webAppUrl, item.cycleId)) + '" ' +
          'style="display:inline-block;padding:6px 12px;background:#0F766E;color:#FFFFFF;text-decoration:none;border-radius:6px;font-size:12px;font-weight:600;">Acknowledge</a>'
        : '<span style="color:#64748B;font-size:12px;">Check "Manager Ack" in Sheet</span>';

      return (
        '<tr>' +
          '<td style="padding:10px 12px;border-bottom:1px solid #E2E8F0;font-weight:600;color:#0F172A;">' + escapeHtml(item.taskName) + '</td>' +
          '<td style="padding:10px 12px;border-bottom:1px solid #E2E8F0;color:#334155;">' + escapeHtml(item.assignedTo) + '</td>' +
          '<td style="padding:10px 12px;border-bottom:1px solid #E2E8F0;color:#334155;">' + escapeHtml(item.dueDate + ' ' + item.dueTime) + '</td>' +
          '<td style="padding:10px 12px;border-bottom:1px solid #E2E8F0;"><span style="background:#FEF3C7;color:#92400E;padding:3px 8px;border-radius:12px;font-size:12px;font-weight:600;">' + escapeHtml(item.status) + '</span></td>' +
          '<td style="padding:10px 12px;border-bottom:1px solid #E2E8F0;text-align:center;">' + ackButton + '</td>' +
        '</tr>'
      );
    }).join('');

    const htmlBody = wrapEmailLayout(
      '#1E3A8A',
      'Same-Day Pending Task Alert',
      'The following recurring operational task(s) remain incomplete past their scheduled cutoff:',
      '<table style="width:100%;border-collapse:collapse;margin-top:16px;font-size:13px;">' +
        '<thead>' +
          '<tr style="background:#F8FAFC;text-align:left;color:#475569;">' +
            '<th style="padding:10px 12px;border-bottom:2px solid #CBD5E1;">Task</th>' +
            '<th style="padding:10px 12px;border-bottom:2px solid #CBD5E1;">Owner</th>' +
            '<th style="padding:10px 12px;border-bottom:2px solid #CBD5E1;">Due Cutoff</th>' +
            '<th style="padding:10px 12px;border-bottom:2px solid #CBD5E1;">Status</th>' +
            '<th style="padding:10px 12px;border-bottom:2px solid #CBD5E1;text-align:center;">Review Action</th>' +
          '</tr>' +
        '</thead>' +
        '<tbody>' + rowsHtml + '</tbody>' +
      '</table>' +
      '<p style="margin-top:16px;font-size:13px;color:#475569;">Please follow up with the assigned owner(s) and acknowledge review either via the button above or in the <strong>Manager Dashboard</strong> tab. Unresolved or unacknowledged items will escalate automatically to leadership per SLA.</p>',
      sheetUrl,
      'Open Manager Dashboard'
    );

    const res = dispatchEmail(recipient, '', subject, htmlBody, settings);
    res.itemCount = items.length;
    return res;
  }

  function sendLeadershipEscalationEmail(items, settings) {
    const recipient = String(settings.LEADERSHIP_EMAIL || '').trim();
    const cc = String(settings.MANAGER_EMAIL || '').trim();
    const sheetUrl = getSpreadsheetUrl();
    const subject = '[ESCALATION] ' + items.length + ' Unresolved Recurring Task(s) Past SLA';

    const rowsHtml = items.map(function (item) {
      const ackLabel = item.managerAcked
        ? '<span style="color:#0F766E;font-weight:600;">Ack\'d (' + escapeHtml(item.managerAckAt) + ')</span>'
        : '<span style="color:#B91C1C;font-weight:700;">UNACKNOWLEDGED</span>';

      return (
        '<tr>' +
          '<td style="padding:10px 12px;border-bottom:1px solid #E2E8F0;font-weight:600;color:#0F172A;">' + escapeHtml(item.taskName) + '</td>' +
          '<td style="padding:10px 12px;border-bottom:1px solid #E2E8F0;color:#334155;">' + escapeHtml(item.assignedTo) + '</td>' +
          '<td style="padding:10px 12px;border-bottom:1px solid #E2E8F0;color:#334155;">' + escapeHtml(item.dueDate + ' ' + item.dueTime) + '</td>' +
          '<td style="padding:10px 12px;border-bottom:1px solid #E2E8F0;">' + ackLabel + '</td>' +
          '<td style="padding:10px 12px;border-bottom:1px solid #E2E8F0;color:#991B1B;font-size:12px;">' + escapeHtml(item.reason) + '</td>' +
        '</tr>'
      );
    }).join('');

    const htmlBody = wrapEmailLayout(
      '#991B1B',
      'Leadership SLA Escalation Notice',
      'The following recurring operational task(s) breached SLA without resolution:',
      '<table style="width:100%;border-collapse:collapse;margin-top:16px;font-size:13px;">' +
        '<thead>' +
          '<tr style="background:#FEF2F2;text-align:left;color:#7F1D1D;">' +
            '<th style="padding:10px 12px;border-bottom:2px solid #FECACA;">Task</th>' +
            '<th style="padding:10px 12px;border-bottom:2px solid #FECACA;">Owner</th>' +
            '<th style="padding:10px 12px;border-bottom:2px solid #FECACA;">Due Cutoff</th>' +
            '<th style="padding:10px 12px;border-bottom:2px solid #FECACA;">Manager Review</th>' +
            '<th style="padding:10px 12px;border-bottom:2px solid #FECACA;">Escalation Reason</th>' +
          '</tr>' +
        '</thead>' +
        '<tbody>' + rowsHtml + '</tbody>' +
      '</table>',
      sheetUrl,
      'Review Escalation Log'
    );

    const res = dispatchEmail(recipient, cc, subject, htmlBody, settings);
    res.itemCount = items.length;
    return res;
  }

  function dispatchEmail(to, cc, subject, htmlBody, settings) {
    const enabled = String(settings.EMAIL_NOTIFICATIONS_ENABLED || 'TRUE').trim().toUpperCase() === 'TRUE';
    if (!enabled || !to || to.indexOf('.example') !== -1) {
      return {
        sent: false,
        dryRun: true,
        to: to,
        cc: cc,
        subject: subject
      };
    }

    const payload = {
      to: to,
      subject: subject,
      htmlBody: htmlBody
    };
    if (cc && cc.indexOf('.example') === -1 && cc !== to) {
      payload.cc = cc;
    }

    try {
      MailApp.sendEmail(payload);
      return {
        sent: true,
        dryRun: false,
        to: to,
        cc: cc,
        subject: subject
      };
    } catch (err) {
      return {
        sent: false,
        dryRun: false,
        error: err && err.message ? err.message : String(err),
        to: to,
        cc: cc,
        subject: subject
      };
    }
  }

  function resolveWebAppUrl(settings) {
    const configured = String((settings && settings.WEB_APP_URL) || '').trim();
    if (configured) return configured;
    try {
      if (typeof ScriptApp !== 'undefined' && typeof ScriptApp.getService === 'function') {
        return String(ScriptApp.getService().getUrl() || '').trim();
      }
    } catch (e) {}
    return '';
  }

  function sendTestAlertEmail() {
    const settings = SheetRepository.getSettings();
    const tz = DateUtils.getTimeZone(settings);
    const pending = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
    const openItems = pending
      .filter(function (r) { return String(r['Status']).trim() !== Config.STATUS.COMPLETED; })
      .slice(0, 2)
      .map(function (r) {
        return {
          cycleId: String(r['Cycle ID']),
          taskId: String(r['Task ID']),
          taskName: String(r['Task Name']),
          assignedTo: String(r['Assigned To']),
          dueDate: r['Due Date'] instanceof Date ? DateUtils.formatDate(r['Due Date'], tz) : String(r['Due Date']),
          dueTime: DateUtils.formatTime(r['Due Time'], tz),
          status: String(r['Status'] || Config.STATUS.OVERDUE)
        };
      });

    if (openItems.length === 0) {
      openItems.push({
        cycleId: 'OPS-101_' + DateUtils.formatDate(new Date(), tz),
        taskId: 'OPS-101',
        taskName: 'Morning Shift Handoff Update (Test Alert)',
        assignedTo: 'Aarav Mehta',
        dueDate: DateUtils.formatDate(new Date(), tz),
        dueTime: '10:30',
        status: Config.STATUS.OVERDUE
      });
    }

    return sendManagerAlertEmail(openItems, settings, tz);
  }

  function buildAckUrl(webAppUrl, cycleId) {
    const token = EscalationService.buildAckToken(cycleId);
    const sep = webAppUrl.indexOf('?') === -1 ? '?' : '&';
    return webAppUrl + sep + 'action=ack&cycleId=' + encodeURIComponent(cycleId) + '&token=' + encodeURIComponent(token);
  }

  function getSpreadsheetUrl() {
    try {
      return SheetRepository.getSpreadsheet().getUrl();
    } catch (e) {
      return '';
    }
  }

  function wrapEmailLayout(accentColor, title, intro, bodyHtml, ctaUrl, ctaLabel) {
    const ctaBlock = ctaUrl
      ? '<div style="margin-top:20px;"><a href="' + escapeHtml(ctaUrl) + '" ' +
        'style="display:inline-block;padding:10px 18px;background:' + accentColor + ';color:#FFFFFF;text-decoration:none;border-radius:6px;font-size:13px;font-weight:600;">' +
        escapeHtml(ctaLabel) + '</a></div>'
      : '';

    return (
      '<div style="font-family:Inter,Arial,sans-serif;background:#F1F5F9;padding:24px;">' +
        '<div style="max-width:680px;margin:0 auto;background:#FFFFFF;border-radius:10px;overflow:hidden;border:1px solid #E2E8F0;">' +
          '<div style="background:' + accentColor + ';padding:18px 24px;color:#FFFFFF;">' +
            '<div style="font-size:11px;letter-spacing:1px;text-transform:uppercase;opacity:0.85;">AI Operations • Operations Tracker</div>' +
            '<div style="font-size:18px;font-weight:700;margin-top:4px;">' + escapeHtml(title) + '</div>' +
          '</div>' +
          '<div style="padding:24px;color:#1E293B;font-size:14px;line-height:1.5;">' +
            '<p style="margin:0 0 8px 0;">' + escapeHtml(intro) + '</p>' +
            bodyHtml +
            ctaBlock +
          '</div>' +
          '<div style="background:#F8FAFC;padding:12px 24px;border-top:1px solid #E2E8F0;font-size:11px;color:#64748B;">' +
            'Automated alert generated by AI Operations Recurring Task Tracker. Duplicate alerts are suppressed per cycle.' +
          '</div>' +
        '</div>' +
      '</div>'
    );
  }

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  return {
    sendManagerAlertEmail,
    sendLeadershipEscalationEmail,
    sendTestAlertEmail
  };
})();
