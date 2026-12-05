// Background sender for Power Automate mode (experiment).
// The popup closes as soon as it loses focus, so the send loop runs here instead.
// Progress lives in chrome.storage.local under JOB_KEY; the popup reads it to show progress.
//
// Job shape:
//   { id, signature, items: [{ index, payload }], next, sent: [index], delayMs,
//     status: 'running' | 'done' | 'stopped' | 'failed', inflight: index | null,
//     error: { kind, status?, detail?, index? } | null, startedAt, updatedAt }

const JOB_KEY = 'paJob';
const PA_URL_KEY = 'powerAutomateFlowUrl';
const TIMEOUT_MS = 120000;
const KEEPALIVE_MS = 20000;

let running = false;
let stopRequested = false;

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

async function getJob() {
  return (await chrome.storage.local.get(JOB_KEY))[JOB_KEY] || null;
}

async function saveJob(job) {
  job.updatedAt = Date.now();
  await chrome.storage.local.set({ [JOB_KEY]: job });
}

function flowError(kind, extra = {}) {
  const error = new Error(kind);
  error.info = { kind, ...extra };
  return error;
}

// A failed flow run answers with JSON like {"error":{"code":..,"message":..}}.
function errorDetail(text) {
  try {
    const parsed = JSON.parse(text);
    const detail = parsed?.error?.message || parsed?.message;
    if (detail) return String(detail).slice(0, 300);
  } catch { /* not JSON */ }
  return String(text || '').trim().slice(0, 300) || '-';
}

async function postToFlow(payload) {
  const url = String((await chrome.storage.local.get(PA_URL_KEY))[PA_URL_KEY] || '').trim();
  if (!/^https:\/\//.test(url) || !url.includes('sig=')) throw flowError('nourl');

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), TIMEOUT_MS);
  let response;
  try {
    response = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
      signal: controller.signal
    });
  } catch (e) {
    if (e.name === 'AbortError') throw flowError('timeout', { seconds: TIMEOUT_MS / 1000 });
    throw flowError('network', { detail: e.message });
  } finally {
    clearTimeout(timer);
  }
  if (!response.ok) {
    const text = await response.text().catch(() => '');
    throw flowError('http', { status: response.status, detail: errorDetail(text) });
  }
}

async function runJob() {
  if (running) return;
  running = true;
  stopRequested = false;
  // Extension API calls keep the service worker alive while a slow flow run is pending.
  const keepAlive = setInterval(() => chrome.runtime.getPlatformInfo(() => {}), KEEPALIVE_MS);
  try {
    const job = await getJob();
    while (job && job.status === 'running' && job.next < job.items.length) {
      if (stopRequested) {
        job.status = 'stopped';
        break;
      }
      const item = job.items[job.next];
      // Marked before the request: if the worker dies mid-request we cannot know whether it was sent.
      job.inflight = item.index;
      await saveJob(job);
      try {
        await postToFlow(item.payload);
      } catch (e) {
        job.inflight = null;
        job.status = 'failed';
        job.error = { ...(e.info || { kind: 'network', detail: e.message }), index: item.index };
        break;
      }
      job.inflight = null;
      job.sent.push(item.index);
      job.next += 1;
      await saveJob(job);
      if (job.next < job.items.length) await sleep(job.delayMs);
    }
    if (job) {
      if (job.status === 'running') job.status = stopRequested ? 'stopped' : 'done';
      await saveJob(job);
    }
  } finally {
    clearInterval(keepAlive);
    running = false;
  }
}

// A job still marked running while nothing runs means the worker was restarted mid-job.
async function recoverJob() {
  if (running) return;
  const job = await getJob();
  if (!job || job.status !== 'running') return;
  if (job.inflight !== null && job.inflight !== undefined) {
    job.status = 'failed';
    job.error = { kind: 'interrupted', index: job.inflight };
    job.inflight = null;
    await saveJob(job);
    return;
  }
  runJob();
}

chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
  if (message?.type === 'pa-start') {
    (async () => {
      const current = await getJob();
      if (running || current?.status === 'running') return sendResponse({ ok: false, busy: true });
      await saveJob({
        id: Date.now(),
        signature: message.signature,
        items: message.items,
        next: 0,
        sent: [],
        delayMs: message.delayMs,
        status: 'running',
        inflight: null,
        error: null,
        startedAt: Date.now()
      });
      sendResponse({ ok: true });
      runJob();
    })();
    return true;
  }

  if (message?.type === 'pa-stop') {
    stopRequested = true;
    sendResponse({ ok: true });
    return false;
  }

  // One email outside any job, e.g. the test email to yourself.
  if (message?.type === 'pa-send-one') {
    postToFlow(message.payload)
      .then(() => sendResponse({ ok: true }))
      .catch(e => sendResponse({ ok: false, error: e.info || { kind: 'network', detail: e.message } }));
    return true;
  }

  if (message?.type === 'pa-wake') {
    recoverJob().then(() => sendResponse({ ok: true }));
    return true;
  }
  return false;
});

recoverJob();
