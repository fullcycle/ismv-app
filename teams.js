(function () {
  'use strict';
  const app = document.getElementById('teams-app');
  const status = document.getElementById('teams-status');
  function explain() {
    status.textContent = 'Une demande d’ouverture a été envoyée. Si Teams ne s’ouvre pas, choisissez le navigateur ou l’installation ci-dessous.';
  }
  app.addEventListener('click', explain);
  // The tile first opens this ordinary HTTPS page in the user's browser.
  // Only an explicit tile visit requests the registered Teams protocol once.
  // Browsers cannot reliably disclose whether an external app is installed:
  // never infer that from focus, visibility or a timeout, or auto-install it.
  if (new URLSearchParams(window.location.search).get('open') === 'app') {
    explain();
    try { window.location.assign(app.href); }
    catch { status.textContent = 'Cliquez sur « Ouvrir l’application », ou choisissez une autre option ci-dessous.'; }
  }
})();
