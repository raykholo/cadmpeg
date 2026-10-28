(() => {
  'use strict';
  const local = new Intl.DateTimeFormat(undefined, {month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit'});
  function updateTimes() {
    document.querySelectorAll('time[data-local-time]').forEach(node => {
      const date = new Date(node.dataset.localTime);
      if (!Number.isFinite(date.getTime())) return;
      node.title = date.toLocaleString();
      if (node.dataset.relative === 'true') {
        const seconds = Math.max(0, (Date.now() - date.getTime()) / 1000);
        const [amount, unit] = seconds < 60 ? [0, ''] : seconds < 3600 ? [Math.floor(seconds / 60), 'minute'] : seconds < 86400 ? [Math.floor(seconds / 3600), 'hour'] : [Math.floor(seconds / 86400), 'day'];
        node.textContent = amount ? `${amount} ${unit}${amount === 1 ? '' : 's'} ago` : 'just now';
      } else {
        node.textContent = local.format(date);
      }
    });
  }
  updateTimes();
  document.addEventListener('received-updated', updateTimes);
  const offer = document.getElementById('volunteer-request');
  if (offer) offer.addEventListener('submit', event => {
    event.preventDefault();
    if (location.hash === '#demo') return;
    const button = offer.querySelector('button');
    const message = document.getElementById('volunteer-message');
    button.disabled = true;
    const xhr = new XMLHttpRequest();
    xhr.open('POST', offer.action);
    xhr.setRequestHeader('Accept', 'application/json');
    xhr.onload = () => {
      let result;
      try { result = JSON.parse(xhr.responseText); } catch (_) { /* Proxy error. */ }
      if (xhr.status === 200 && result && result.ok) {
        message.textContent = result.message; offer.remove();
      } else {
        message.textContent = (result && result.error) || 'Could not send your request. Please try again.';
        button.disabled = false;
      }
    };
    xhr.onerror = () => { message.textContent = 'Connection lost. Please try again.'; button.disabled = false; };
    xhr.send();
  });
  const filters = document.getElementById('owner-filters');
  if (filters) filters.addEventListener('change', () => filters.requestSubmit());
})();
