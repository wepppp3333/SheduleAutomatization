// Passive observation only: no extra requests and no retained payloads/URLs.
(() => {
    let generation = 0;
    window.__barcoQueueReceipt = null;
    function queueRequest(url, body) {
        try {
            if (new URL(url, window.location.href).origin !== window.location.origin) return false;
        } catch (_) { return false; }
        const description = String(url || '') + ' ' + (typeof body === 'string' ? body : '');
        return /ingest[\w/.-]*jobs?|jobs?[\w/.-]*ingest|\/jobs(?:[/?]|$)/i.test(description);
    }
    function begin(url, body) {
        if (!queueRequest(url, body)) return null;
        generation += 1;
        window.__barcoQueueReceipt = null;
        return generation;
    }
    function finish(token, status, value) {
        if (token === null || token !== generation || status < 200 || status >= 300) return;
        if (value && (value.success === false || value.error || value.errors)) return;
        let rows = null;
        if (Array.isArray(value)) rows = value;
        else if (value && typeof value === 'object') {
            if (Array.isArray(value.jobs)) rows = value.jobs;
            else if (Array.isArray(value.result)) rows = value.result;
            else if (value.result && Array.isArray(value.result.jobs)) rows = value.result.jobs;
        }
        if (!rows) return;
        window.__barcoQueueReceipt = {version: 1, count: rows.length, at: performance.now()};
    }
    const open = XMLHttpRequest.prototype.open;
    const send = XMLHttpRequest.prototype.send;
    const urls = new WeakMap();
    XMLHttpRequest.prototype.open = function(method, url, ...rest) {
        urls.set(this, url);
        return open.call(this, method, url, ...rest);
    };
    XMLHttpRequest.prototype.send = function(body) {
        const token = begin(urls.get(this), body);
        if (token !== null) {
            this.addEventListener('loadend', () => {
                try {
                    const value = this.responseType === 'json' ? this.response : JSON.parse(this.responseText);
                    finish(token, this.status, value);
                } catch (_) { /* Unrecognised responses never confirm an empty queue. */ }
            }, {once: true});
        }
        return send.call(this, body);
    };
    if (window.fetch) {
        const fetch = window.fetch;
        window.fetch = function(input, init) {
            const token = begin(typeof input === 'string' ? input : input.url, init?.body);
            const result = fetch.apply(this, arguments);
            if (token !== null) {
                result.then(response => response.clone().json().then(value => {
                    finish(token, response.status, value);
                }).catch(() => {})).catch(() => {});
            }
            return result;
        };
    }
})();
