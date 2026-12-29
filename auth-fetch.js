/* Sécurité CRM HECG — chargé en premier par toutes les pages connectées.
   Depuis nov. 2026, le serveur (doPost) n'accepte plus que des appels portant un jeton de session
   valide (sauf login / publicRegister). Ce script ajoute automatiquement le jeton de l'utilisateur
   connecté (localStorage « user ».sessionToken) à chaque appel fetch vers l'Apps Script,
   sans avoir à modifier chaque appel des pages.
   Session expirée → retour à la page de connexion (sauf si window.AUTH_FETCH_NO_REDIRECT, ex. salon.html
   qui garde ses saisies hors ligne et affiche son propre bandeau). */
(function () {
  if (window.__hecgAuthFetch) return;
  window.__hecgAuthFetch = true;
  const nativeFetch = window.fetch.bind(window);
  let redirige = false;
  const estApi = url => typeof url === 'string' && /^https:\/\/script\.google\.com\/(a\/)?macros\//.test(url);   // jeton jamais envoyé ailleurs
  // Poste partagé : les données gardées en mémoire par la page sont effacées dès que l'utilisateur change ou se déconnecte
  try {
    const u0 = JSON.parse(localStorage.getItem('user') || '{}'), qui = String(u0.ref || u0.email || u0.nom || ''), avant = sessionStorage.getItem('hecg_proprio');
    if (avant !== qui) { const apres = sessionStorage.getItem('apresConnexion'); sessionStorage.clear(); if (apres) sessionStorage.setItem('apresConnexion', apres); sessionStorage.setItem('hecg_proprio', qui); }
  } catch (e) {}

  window.fetch = function (input, init) {
    const url = typeof input === 'string' ? input : (input && input.url) || '';
    if (!estApi(url)) return nativeFetch(input, init);
    try {
      if (init && typeof init.body === 'string' && init.body.charAt(0) === '{') {
        const u = JSON.parse(localStorage.getItem('user') || '{}');
        if (u.sessionToken) {
          const b = JSON.parse(init.body);
          if (b && (!b.sessionToken || !b._page)) {
            if (!b.sessionToken) b.sessionToken = u.sessionToken;
            if (!b._page) b._page = (location.pathname.split('/').pop() || 'index.html');   // page d'origine (mouchard)
            init = Object.assign({}, init, { body: JSON.stringify(b) });
          }
        }
      }
    } catch (e) { /* corps non JSON : envoyé tel quel */ }
    return nativeFetch(input, init).then(function (res) {
      if (!window.AUTH_FETCH_NO_REDIRECT && !redirige) {
        res.clone().text().then(function (t) {
          if (t.length < 400 && t.indexOf('"sessionExpired":true') !== -1 && !redirige && !/index\.html$|\/$/.test(location.pathname)) {
            redirige = true;
            try { localStorage.removeItem('user'); } catch (e) {}
            alert('Votre session a expiré ou n\'est plus valide. Merci de vous reconnecter.');
            location.href = 'index.html';
          }
        }).catch(function () {});
      }
      return res;
    });
  };
})();
