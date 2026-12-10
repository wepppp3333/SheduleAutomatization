const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const source = fs.readFileSync(path.join(__dirname, '..', 'ingest_queue_observer.js'), 'utf8');

function page() {
    class XHR {
        open() { return 'opened'; }
        send() { return 'sent'; }
        addEventListener(name, callback) { this.callback = callback; }
    }
    const window = {location: {href: 'https://projector.test/', origin: 'https://projector.test'}};
    vm.runInNewContext(source, {window, XMLHttpRequest: XHR, WeakMap, URL, performance: {now: () => 123}});
    return {window, XHR};
}
function request(p, url, body) {
    const xhr = new p.XHR();
    assert.equal(xhr.open('POST', url), 'opened');
    assert.equal(xhr.send(body), 'sent');
    return xhr;
}
function finish(xhr, payload, status = 200) {
    xhr.status = status;
    xhr.responseText = typeof payload === 'string' ? payload : JSON.stringify(payload);
    xhr.callback?.();
}

for (const payload of [[], {jobs: []}, {result: []}, {result: {jobs: []}}]) {
    const p = page();
    const xhr = request(p, '/api/getIngestJobs');
    assert.equal(p.window.__barcoQueueReceipt, null);
    finish(xhr, payload);
    assert.equal(p.window.__barcoQueueReceipt.count, 0);
    assert.equal(Object.keys(p.window.__barcoQueueReceipt).sort().join(','), 'at,count,version');
}
for (const payload of [{}, {success: false, jobs: []}, {error: 'failed', jobs: []}, '<html>error</html>']) {
    const p = page();
    finish(request(p, '/api/getIngestJobs'), payload);
    assert.equal(p.window.__barcoQueueReceipt, null);
}
{
    const p = page();
    finish(request(p, '/api/getIngestJobs'), [], 500);
    assert.equal(p.window.__barcoQueueReceipt, null);
    finish(request(p, '/api/content'), []);
    assert.equal(p.window.__barcoQueueReceipt, null);
    finish(request(p, 'https://other.test/api/getIngestJobs'), []);
    assert.equal(p.window.__barcoQueueReceipt, null);
}
{
    const p = page();
    const old = request(p, '/api/getIngestJobs');
    const latest = request(p, '/api/getIngestJobs');
    finish(latest, {jobs: [{id: 'running'}]});
    finish(old, []);
    assert.equal(p.window.__barcoQueueReceipt.count, 1);
    request(p, '/api/getIngestJobs');
    assert.equal(p.window.__barcoQueueReceipt, null);
}
{
    const p = page();
    finish(request(p, '/rpc', '{"method":"get_ingest_jobs"}'), []);
    assert.equal(p.window.__barcoQueueReceipt.count, 0);
}
console.log('Queue observer checks passed (offline; no network).');
