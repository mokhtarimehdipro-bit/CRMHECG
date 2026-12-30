/* Carnet d'échange des entreprises — démarche datée (déplacement, mail, téléphone), reprise par le tableau de pilotage.
   Réservé au compte maître tant que le module est en bêta. */
(function () {
  var u = {}; try { u = JSON.parse(localStorage.getItem('user') || '{}') || {}; } catch (e) {}
  var ouv = {}; try { ouv = JSON.parse(localStorage.getItem('hecg_inde') || '{}') || {}; } catch (e) {}
  if (String(u.email || '').toLowerCase() !== 'm.mokhtari@hecg.fr' && !(ouv.saisie && ouv.m === u.email)) return;
  function lancer() {
    var n = document.getElementById('newNote') || document.getElementById('noteTexte'), origine = window.addNote;
    if (!n || !origine || document.getElementById('demType')) return;
    var j = new Date(), auj = j.getFullYear() + '-' + ('0' + (j.getMonth() + 1)).slice(-2) + '-' + ('0' + j.getDate()).slice(-2);
    var b = document.createElement('div'); b.className = 'flex flex-wrap gap-2 items-center mb-2';
    b.innerHTML = '<select id="demType" aria-label="Type d’échange" class="border border-slate-300 rounded-lg px-2 py-2 text-xs font-bold bg-white text-slate-700"><option value="">Note simple</option><option value="physique">Démarche : déplacement sur place</option><option value="mail">Démarche : mail</option><option value="téléphone">Démarche : téléphone</option></select><input id="demDate" type="date" aria-label="Date de la démarche" class="hidden border border-slate-300 rounded-lg px-2 py-2 text-xs bg-white text-slate-700">';
    n.parentNode.parentNode.insertBefore(b, n.parentNode);
    var t = document.getElementById('demType'), d = document.getElementById('demDate'); d.max = auj; d.value = auj;
    t.onchange = function () { d.classList.toggle('hidden', !t.value); };
    window.addNote = function () {
      if (t.value) {
        if (!d.value || d.value > auj) { alert('Indiquez la date de la démarche (aujourd’hui au plus tard).'); return; }
        var x = n.value.trim().replace(/^🤝 Démarche \S+ du \d{2}\/\d{2}\/\d{4}(?: — )?/, '');
        n.value = '🤝 Démarche ' + t.value + ' du ' + d.value.split('-').reverse().join('/') + (x ? ' — ' + x : '');
        t.value = ''; d.classList.add('hidden');
      }
      return origine.apply(this, arguments);
    };
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', lancer); else lancer();
})();
