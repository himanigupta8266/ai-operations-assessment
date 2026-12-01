/**
 * Local Interactive Dashboard & Simulator Server for AI Operations Recurring Task Tracker.
 * Runs the actual Google Apps Script (.gs) modules in Node.js so you can inspect and test
 * the entire workflow live in a browser (npm start / npm run dashboard).
 */
const http = require('http');
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const { URL } = require('url');
const { loadAppsScriptRuntime } = require('../tests/gas-mock');

const PORT = Number(process.env.PORT || 4173);

function createSimulatorSession() {
  const runtime = loadAppsScriptRuntime();
  let simNow = new Date();
  let lastTestSummary = null;

  function resetDemo() {
    runtime.sentEmails.length = 0;
    runtime.toastLog.length = 0;

    vm.runInContext(`
      SetupService.initializeWorkbook(true);
      SheetRepository.setSetting('MANAGER_EMAIL', 'aiops.manager@gmail.com');
      SheetRepository.setSetting('LEADERSHIP_EMAIL', 'aiops.leadership@gmail.com');
      SheetRepository.setSetting('EMAIL_NOTIFICATIONS_ENABLED', 'TRUE');
      SheetRepository.setSetting('WEB_APP_URL', 'http://localhost:${PORT}/webapp');
    `, runtime.context);

    const startDateMs = vm.runInContext(`
      (function () {
        var settings = SheetRepository.getSettings();
        var tz = DateUtils.getTimeZone(settings);
        var master = SheetRepository.readTable(Config.SHEETS.TASK_MASTER, Config.LAYOUT.MASTER_HEADER_ROW).rows;
        var dailyStart = (master[0] && master[0]['Next Due Date']) || DateUtils.formatDate(new Date(), tz);
        var dt = DateUtils.combineDateAndTime(dailyStart, '10:00', tz);
        return dt.getTime();
      })()
    `, runtime.context);

    simNow = new Date(startDateMs);
    syncAtCurrentTime();
  }

  function syncAtCurrentTime() {
    runtime.context.__simNowMs = simNow.getTime();
    return vm.runInContext(`
      (function () {
        var now = new Date(__simNowMs);
        var sync = CycleService.syncCycles(now);
        var sla = EscalationService.evaluateSLAs(now);
        return { sync: sync, sla: sla };
      })()
    `, runtime.context);
  }

  function advanceTime(action) {
    if (action === 'plus_1h') {
      simNow = new Date(simNow.getTime() + 3600 * 1000);
    } else if (action === 'plus_1d') {
      simNow = new Date(simNow.getTime() + 24 * 3600 * 1000);
    } else if (action === '10:00' || action === '12:05' || action === '16:10' || action === '18:05') {
      runtime.context.__targetTime = action;
      runtime.context.__simNowMs = simNow.getTime();
      const nextMs = vm.runInContext(`
        (function () {
          var tz = DateUtils.getTimeZone(SheetRepository.getSettings());
          var curDate = DateUtils.formatDate(new Date(__simNowMs), tz);
          return DateUtils.combineDateAndTime(curDate, __targetTime, tz).getTime();
        })()
      `, runtime.context);
      simNow = new Date(nextMs);
    } else if (action === 'next_day_09:00') {
      runtime.context.__simNowMs = simNow.getTime();
      const nextMs = vm.runInContext(`
        (function () {
          var tz = DateUtils.getTimeZone(SheetRepository.getSettings());
          var nextDay = DateUtils.addDays(new Date(__simNowMs), 1, tz);
          return DateUtils.combineDateAndTime(nextDay, '09:00', tz).getTime();
        })()
      `, runtime.context);
      simNow = new Date(nextMs);
    }
    return syncAtCurrentTime();
  }

  function completeTask(cycleId, proofValue, completedBy) {
    runtime.context.__payload = {
      cycleId: String(cycleId || ''),
      proofValue: proofValue === undefined ? '' : String(proofValue),
      completedBy: completedBy || null,
      nowMs: simNow.getTime()
    };
    const result = vm.runInContext(`
      (function () {
        var p = __payload;
        var pending = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW).rows;
        var row = pending.find(function (r) { return String(r['Cycle ID']).trim() === p.cycleId; });
        if (!row) return { ok: false, error: 'Cycle not found: ' + p.cycleId };
        var channel = row['Required Proof'] === Config.PROOF_TYPE.WHATSAPP_UPDATE
          ? '1-Click Daily Check-In'
          : 'In-Sheet (Pending Tasks)';
        return TaskService.completeTaskRow(row._rowNumber, {
          proofValue: p.proofValue,
          completedBy: p.completedBy,
          channel: channel,
          completedAt: new Date(p.nowMs)
        });
      })()
    `, runtime.context);
    return result;
  }

  function acknowledgeTask(cycleId, notes) {
    runtime.context.__ackPayload = {
      cycleId: String(cycleId || ''),
      notes: String(notes || 'Acknowledged via Operations Dashboard'),
      nowMs: simNow.getTime()
    };
    return vm.runInContext(`
      EscalationService.acknowledgeCycle(
        __ackPayload.cycleId,
        'Operations Manager',
        __ackPayload.notes,
        new Date(__ackPayload.nowMs)
      )
    `, runtime.context);
  }

  function runTestsIsolated() {
    const testRuntime = loadAppsScriptRuntime();
    lastTestSummary = vm.runInContext('TestSuite.runAllTests()', testRuntime.context);
    return lastTestSummary;
  }

  function handleWebAppAck(cycleId, token) {
    runtime.context.__webParams = { action: 'ack', cycleId: cycleId || '', token: token || '' };
    const result = vm.runInContext(`
      (function () {
        var p = __webParams;
        if (!p.cycleId || !EscalationService.verifyAckToken(p.cycleId, p.token)) {
          return {
            ok: false,
            heading: 'Invalid or Expired Acknowledgement Link',
            message: 'Verification token failed.',
            details: p.cycleId ? 'Cycle ID: ' + p.cycleId : ''
          };
        }
        var res = EscalationService.acknowledgeCycle(p.cycleId, 'Operations Manager (Email Link)', 'Acknowledged via 1-Click Email');
        if (!res.ok) {
          return { ok: false, heading: 'Cycle Not Found', message: res.error || 'Cycle missing.', details: p.cycleId };
        }
        return {
          ok: true,
          heading: res.alreadyAcknowledged ? 'Already Acknowledged' : 'Acknowledgement Recorded',
          message: res.alreadyAcknowledged
            ? 'This task alert was already acknowledged earlier.'
            : 'Thank you. Your review has been logged in the Manager Dashboard and Escalation Log.',
          details: res.taskName + ' (' + res.cycleId + ') • ' + res.acknowledgedAt
        };
      })()
    `, runtime.context);
    return result;
  }

  function getState() {
    runtime.context.__simNowMs = simNow.getTime();
    const data = vm.runInContext('WebAppHandler.getDashboardData(new Date(__simNowMs))', runtime.context);
    return {
      ...data,
      simNowIso: simNow.toISOString(),
      emails: runtime.sentEmails.map((mail, idx) => ({
        id: idx + 1,
        to: mail.to,
        cc: mail.cc || '',
        subject: mail.subject,
        htmlBody: mail.htmlBody
      })).reverse(),
      lastTestSummary
    };
  }

  resetDemo();

  return {
    resetDemo,
    syncAtCurrentTime,
    advanceTime,
    completeTask,
    acknowledgeTask,
    runTestsIsolated,
    handleWebAppAck,
    getState
  };
}

function readJsonBody(req) {
  return new Promise((resolve, reject) => {
    let raw = '';
    req.on('data', (chunk) => {
      raw += chunk;
      if (raw.length > 1e6) reject(new Error('Body too large'));
    });
    req.on('end', () => {
      if (!raw) return resolve({});
      try {
        resolve(JSON.parse(raw));
      } catch (err) {
        reject(err);
      }
    });
    req.on('error', reject);
  });
}

function sendJson(res, statusCode, payload) {
  const body = JSON.stringify(payload);
  res.writeHead(statusCode, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store'
  });
  res.end(body);
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function startServer() {
  const session = createSimulatorSession();
  const htmlPath = path.join(__dirname, 'index.html');

  const server = http.createServer(async (req, res) => {
    const parsedUrl = new URL(req.url, `http://localhost:${PORT}`);
    const pathname = parsedUrl.pathname;

    try {
      if (req.method === 'GET' && pathname === '/') {
        const html = fs.readFileSync(htmlPath, 'utf8');
        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        res.end(html);
        return;
      }

      if (req.method === 'GET' && pathname === '/api/state') {
        sendJson(res, 200, { ok: true, state: session.getState() });
        return;
      }

      if (req.method === 'POST' && pathname === '/api/sync') {
        const body = await readJsonBody(req);
        const out = body.action ? session.advanceTime(body.action) : session.syncAtCurrentTime();
        sendJson(res, 200, { ok: true, sync: out.sync, sla: out.sla, state: session.getState() });
        return;
      }

      if (req.method === 'POST' && pathname === '/api/complete') {
        const body = await readJsonBody(req);
        const result = session.completeTask(body.cycleId, body.proofValue, body.completedBy);
        sendJson(res, 200, { ok: Boolean(result && result.ok), result, state: session.getState() });
        return;
      }

      if (req.method === 'POST' && pathname === '/api/ack') {
        const body = await readJsonBody(req);
        const result = session.acknowledgeTask(body.cycleId, body.notes);
        sendJson(res, 200, { ok: Boolean(result && result.ok), result, state: session.getState() });
        return;
      }

      if (req.method === 'POST' && pathname === '/api/reset') {
        session.resetDemo();
        sendJson(res, 200, { ok: true, state: session.getState() });
        return;
      }

      if (req.method === 'POST' && pathname === '/api/tests') {
        const summary = session.runTestsIsolated();
        sendJson(res, 200, { ok: summary.failed === 0, summary, state: session.getState() });
        return;
      }

      if (req.method === 'GET' && pathname === '/webapp') {
        const action = (parsedUrl.searchParams.get('action') || '').toLowerCase();
        if (action === 'ack') {
          const ackRes = session.handleWebAppAck(
            parsedUrl.searchParams.get('cycleId'),
            parsedUrl.searchParams.get('token')
          );
          const badgeCls = ackRes.ok ? 'background:#DCFCE7;color:#166534;' : 'background:#FEE2E2;color:#991B1B;';
          const badgeTxt = ackRes.ok ? 'MANAGER REVIEW LOGGED' : 'ACTION NEEDED';
          const page = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>AI Operations — Manager Acknowledgement</title>
            <style>body{margin:0;font-family:Inter,-apple-system,sans-serif;background:#F1F5F9;display:flex;align-items:center;justify-content:center;min-height:100vh;padding:16px;}
            .card{max-width:460px;width:100%;background:#fff;border-radius:14px;border:1px solid #E2E8F0;padding:28px;text-align:center;box-shadow:0 10px 25px rgba(15,23,42,.08);}
            .badge{display:inline-block;padding:6px 14px;border-radius:999px;font-size:12px;font-weight:700;margin-bottom:14px;${badgeCls}}
            h1{font-size:20px;margin:0 0 10px;}p{font-size:14px;color:#475569;margin:0 0 14px;}
            .meta{background:#F8FAFC;border:1px solid #E2E8F0;border-radius:8px;padding:10px 12px;font-size:12px;color:#334155;margin-bottom:20px;}
            .btn{display:inline-block;padding:10px 18px;background:#0F766E;color:#fff;text-decoration:none;border-radius:8px;font-size:13px;font-weight:600;}</style></head>
            <body><div class="card"><div class="badge">${badgeTxt}</div><h1>${escapeHtml(ackRes.heading)}</h1>
            <p>${escapeHtml(ackRes.message)}</p>${ackRes.details ? `<div class="meta">${escapeHtml(ackRes.details)}</div>` : ''}
            <a class="btn" href="/">Back to AI Operations Dashboard</a></div></body></html>`;
          res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
          res.end(page);
          return;
        }
        res.writeHead(302, { Location: '/' });
        res.end();
        return;
      }

      sendJson(res, 404, { ok: false, error: 'Not found' });
    } catch (err) {
      sendJson(res, 500, { ok: false, error: err && err.message ? err.message : String(err) });
    }
  });

  server.listen(PORT, () => {
    console.log(`\nAI Operations Dashboard running at http://localhost:${PORT}`);
    console.log('Press Ctrl+C to stop.\n');
  });
}

if (require.main === module) {
  startServer();
}

module.exports = { createSimulatorSession, startServer };
