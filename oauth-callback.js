if (window.opener && typeof window.opener.postMessage === 'function') {
  window.opener.postMessage(
    {
      type: 'TRAKWEL_MS_OAUTH_CALLBACK',
      href: window.location.href
    },
    window.location.origin
  );
}
window.close();
