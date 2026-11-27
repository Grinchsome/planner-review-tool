const query = new URLSearchParams(location.search);
history.replaceState(null, '', location.pathname);
window.opener?.postMessage({
  type: 'planner-outlook-oauth',
  code: query.get('code'),
  state: query.get('state'),
  error: query.get('error_description') || query.get('error'),
}, location.origin);
