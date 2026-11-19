// Multipart transport stays identical after assembly, including companion files and notes.
// Hash only one 64 MiB slice at a time; never hash a whole bundle in browser memory.
window.portalUpload = async function (url, data, options = {}) {
  const threshold = 90 * 1000 * 1000;
  const partSize = 64 * 1024 * 1024;
  const signal = options.signal;
  function send(target, body, headers, offset, total) {
    return new Promise((resolve, reject) => {
      const xhr = new XMLHttpRequest();
      const abort = () => xhr.abort();
      if (signal?.aborted) { reject(new Error('Cancelled. Retry to send this item again.')); return; }
      xhr.open('POST', target);
      xhr.setRequestHeader('Accept', 'application/json');
      for (const [name, value] of Object.entries(headers)) xhr.setRequestHeader(name, value);
      signal?.addEventListener('abort', abort, {once: true});
      xhr.upload.onprogress = event => {
        if (event.lengthComputable) options.progress?.(offset + event.loaded, total || event.total);
      };
      xhr.onload = () => {
        signal?.removeEventListener('abort', abort);
        if (!xhr.status) { reject(new Error('Network error. Retry the upload.')); return; }
        resolve(new Response(xhr.responseText, {status: xhr.status, headers: {'Content-Type': xhr.getResponseHeader('Content-Type') || 'text/plain'}}));
      };
      xhr.onerror = () => { signal?.removeEventListener('abort', abort); reject(new Error('Network error. Check your connection and retry.')); };
      xhr.onabort = () => { signal?.removeEventListener('abort', abort); reject(new Error('Cancelled. Retry to send this item again.')); };
      xhr.send(body);
    });
  }
  const size = Array.from(data.values()).reduce((sum, value) => sum + (value instanceof Blob ? value.size : String(value).length), 0);
  if (size <= threshold) return send(url, data, {}, 0, 0);
  // A Blob made from File references stays sliceable without reading a whole bundle.
  const boundary = '----fixture' + crypto.randomUUID().replaceAll('-', '');
  const quote = value => String(value).replaceAll('\r', '%0D').replaceAll('\n', '%0A').replaceAll('"', '%22');
  const fields = [];
  for (const [name, value] of data.entries()) {
    let head = '--' + boundary + '\r\nContent-Disposition: form-data; name="' + quote(name) + '"';
    if (value instanceof Blob) {
      head += '; filename="' + quote(value.name || 'blob') + '"\r\nContent-Type: application/octet-stream';
    }
    fields.push(head + '\r\n\r\n', value, '\r\n');
  }
  fields.push('--' + boundary + '--\r\n');
  const contentType = 'multipart/form-data; boundary=' + boundary;
  const blob = new Blob(fields);
  const id = crypto.randomUUID();
  const total = Math.ceil(blob.size / partSize);
  for (let index = 0; index < total; index++) {
    if (signal?.aborted) throw new Error('Cancelled. Retry to send this item again.');
    const offset = index * partSize;
    const part = blob.slice(offset, offset + partSize);
    const digest = await crypto.subtle.digest('SHA-256', await part.arrayBuffer());
    const sha = Array.from(new Uint8Array(digest), b => b.toString(16).padStart(2, '0')).join('');
    const response = await send(url + '/part', part, {
      'Content-Type': contentType, 'X-Upload-Id': id, 'X-Upload-Index': String(index),
      'X-Upload-Total': String(total), 'X-Upload-Size': String(blob.size), 'X-Upload-SHA256': sha
    }, offset, blob.size);
    if (!response.ok || index === total - 1) return response;
    const result = await response.json();
    if (!result.partial) throw new Error('Unexpected chunk response. Retry the upload.');
  }
};
