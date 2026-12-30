/* Fonctions communes au tableau de pilotage et à la page Lycées (données servies par inde.gs). */
const API_URL="https://script.google.com/macros/s/AKfycbwfwxfVa2968AgKLdwwV8VIazVACVPVypKXrEUTc-zTuQ08gda8m5_qPfC2BgMyJMwb/exec";
const U=JSON.parse(localStorage.getItem('user')||'{}'),$=i=>document.getElementById(i);
const esc=v=>String(v==null?'':v).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const fr=d=>d?d.slice(8,10)+'/'+d.slice(5,7)+'/'+d.slice(0,4):'';
const plus=(d,n)=>{const x=new Date(d+'T12:00:00Z');x.setUTCDate(x.getUTCDate()+n);return x.toISOString().slice(0,10)};
const lundi=d=>{const x=new Date(d+'T12:00:00Z');return plus(d,-((x.getUTCDay()+6)%7))};
const pc=(a,b)=>b?Math.round(100*a/b):null,s=n=>n>1?'s':'';
let T=null,NOM={},SEC={};
function msg(t,ok=true){const m=$('msg');m.textContent=t;m.style.background=ok?'#166534':'#b91c1c';m.style.display='block';clearTimeout(msg.t);msg.t=setTimeout(()=>m.style.display='none',ok?3500:8000)}
async function api(action,d){try{const r=await fetch(API_URL,{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify(Object.assign({action},d))});const j=await r.json();if(j.sessionExpired){location.href='index.html'}return j}catch(e){return{success:false,message:'Connexion impossible. Réessayez.'}}}
const nom=r=>NOM[r]||r||'Sans responsable',sec=i=>i&&SEC[i]?SEC[i].nom:'Hors secteurs';
// ── Potentiel des secteurs : entreprises de la base HECG rapportées aux établissements employeurs recensés par l'INSEE (annuaire/potentiel.json) ──
let POT=null;const potPret=fetch('annuaire/potentiel.json?v=1').then(r=>r.ok?r.json():null).then(j=>{POT=j&&j.cp}).catch(()=>{});
const nf=n=>n.toLocaleString('fr-FR'),potDe=cps=>cps.reduce((a,c)=>{const x=POT[c]||[0,0];return[a[0]+x[0],a[1]+x[1]]},[0,0]);
// L : [{ n: libellé, st: sous-titre, cps, ents, clic }], tot : libellé de la ligne d'ensemble
function cartePot(L,titre,col,tot){
  if(!POT||!L.length)return'';if(tot&&L.length>1)L=[{n:tot,cps:L.flatMap(x=>x.cps),ents:L.reduce((a,x)=>a+x.ents,0),t:1}].concat(L);
  return'<div class="carte pot"><h3>'+esc(titre)+'</h3><p class="sous">Repère indicatif. Potentielles : établissements ouverts avec au moins un salarié, d’après l’INSEE. Prioritaires : 6 salariés et plus, ou cabinet comptable.</p><div class="def"><table class="t"><tr><th>'+col+'</th><th>Référencées HECG</th><th>Potentielles</th><th>Part référencée</th><th>Restent à chercher</th><th>Prioritaires</th><th></th></tr>'
   +L.map(x=>{const p=potDe(x.cps),t=p[0]?Math.min(100,100*x.ents/p[0]):0,v=t&&t<.1?'< 0,1':String(+t.toFixed(t<10?1:0)).replace('.',',');return'<tr'+(x.t?' class="pt"':'')+'><td><b>'+esc(x.n)+'</b>'+(x.st?'<br><small class="gris">'+esc(x.st)+'</small>':'')+'</td><td>'+nf(x.ents)+'</td><td><b>'+nf(p[0])+'</b></td><td>'+(p[0]?'<div class="j"><i style="--p:'+t+'%;--c:#1A4E8A"></i><b>'+v+' %</b></div>':'—')+'</td><td>'+nf(Math.max(0,p[0]-x.ents))+'</td><td>'+nf(p[1])+'</td><td>'+(p[0]?'<a href="partenaires.html?cps='+x.cps.join(',')+'#insee">Voir la liste</a>':'')+'</td></tr>'}).join('')+'</table></div></div>'}
function jauge(a,b){const p=pc(a,b);if(p===null)return'<span class="gris">—</span>';const c=p>=80?'#15803d':p>=50?'#d97706':'#dc2626';return'<div class="j"><i style="--p:'+Math.min(100,p)+'%;--c:'+c+'"></i><b>'+p+' %</b><small>'+a+'/'+b+'</small></div>'}
const contacte=l=>l.s.etat&&l.s.etat!=='À contacter';
// Tiroirs empilés : on revient au détail précédent sans perdre sa place
let pile=[];
function ouvre(fn){pile.push(fn);fn()}
function retour(){pile.pop();if(pile.length)pile[pile.length-1]();else fermer()}
function fermer(){pile=[];$('vol').innerHTML=''}
const boutons=()=>'<div style="display:flex;gap:6px;flex-shrink:0">'+(pile.length>1?'<button class="b" onclick="retour()">Retour</button>':'')+'<button class="b" onclick="fermer()">Fermer</button></div>';
const CANAL={physique:'Déplacement',mail:'Mail',tel:'Téléphone'},CANAUX=['physique','mail','tel'];
const optC=v=>CANAUX.map(c=>'<option value="'+c+'"'+(c===v?' selected':'')+'>'+CANAL[c]+'</option>').join('');
const parCanal=(l,c)=>(l.s.notes||[]).some(n=>n.c===c),obtenue=l=>l.s.etat==='Présentation obtenue';
const LE=['À contacter','Contacté','À relancer','Présentation obtenue','Refusé'],LC={'À contacter':'','Contacté':'bl','À relancer':'o','Présentation obtenue':'v','Refusé':'r'};
const le=l=>l.s.etat||'À contacter';
let LF=null;
function ficheLycee(u){const l=T.lycees.find(x=>x.uai===u);LF={uai:u,s:JSON.parse(JSON.stringify(l.s))};LF.s.contacts=LF.s.contacts||[];ouvre(volLycee)}
function volLycee(){const l=T.lycees.find(x=>x.uai===LF.uai),x=LF.s;
  $('vol').innerHTML='<div class="voile" onclick="fermer()"></div><div class="vol" role="dialog" aria-label="Fiche lycée"><div style="display:flex;justify-content:space-between;align-items:flex-start;gap:12px"><div><h2 style="font-size:18px;font-weight:800;color:#1A4E8A">'+esc(l.nom)+'</h2><p class="sous">'+esc(l.type)+(l.voies?' · '+esc(l.voies):'')+'</p></div>'+boutons()+'</div><p>'+esc(l.adresse)+', '+esc(l.cp+' '+l.ville)+'</p><p>'+[l.tel&&'<a class="l" href="tel:'+esc(l.tel)+'">'+esc(l.tel)+'</a>',l.mail&&'<a class="l" href="mailto:'+esc(l.mail)+'">'+esc(l.mail)+'</a>',/^https?:/i.test(l.web)&&'<a class="l" target="_blank" rel="noopener" href="'+esc(l.web)+'">Site</a>'].filter(Boolean).join(' · ')+'</p>'
  +'<label for="lE">État</label><select id="lE" class="pl" onchange="lireLyc();volLycee()">'+LE.map(e=>'<option'+(e===(x.etat||'À contacter')?' selected':'')+'>'+e+'</option>').join('')+'</select>'
  +(x.etat==='Présentation obtenue'?'<div style="display:flex;gap:12px;flex-wrap:wrap"><div><label for="lP">Date de la présentation</label><input id="lP" type="date" value="'+esc(x.datePres||'')+'"></div><div><label for="lC">Obtenue grâce à</label><select id="lC"><option value="">Choisir…</option>'+optC(x.canal)+'</select></div></div>':'')
  +'<label for="lR">Responsable</label><select id="lR" class="pl"><option value="">Selon le secteur ('+esc(sec(l.sect))+(SEC[l.sect]&&SEC[l.sect].resp?' : '+esc(nom(SEC[l.sect].resp)):'')+')</option>'+T.equipe.map(m=>'<option value="'+esc(m.ref)+'"'+(m.ref===x.resp?' selected':'')+'>'+esc(m.nom)+'</option>').join('')+'</select>'
  +'<label for="lA">Me rappeler le</label><div style="display:flex;gap:8px"><input id="lA" type="date" value="'+esc(x.alerte||'')+'"><input id="lAm" type="text" style="flex:1;min-width:0" placeholder="Objet du rappel" value="'+esc(x.alerteMotif||'')+'"></div>'
  +'<label>Contacts</label>'+x.contacts.map((c,i)=>'<div style="display:grid;grid-template-columns:1fr 1fr;gap:6px;margin-bottom:10px;padding-bottom:10px;border-bottom:1px solid #eef2f7"><input data-c="'+i+'" data-k="nom" aria-label="Nom" placeholder="Prénom et nom" value="'+esc(c.nom||'')+'"><input data-c="'+i+'" data-k="poste" aria-label="Fonction" placeholder="Fonction" value="'+esc(c.poste||'')+'"><input data-c="'+i+'" data-k="tel" aria-label="Téléphone" placeholder="Téléphone" value="'+esc(c.tel||'')+'"><input data-c="'+i+'" data-k="mail" aria-label="Mail" placeholder="Mail" value="'+esc(c.mail||'')+'"><button class="b" style="justify-self:start" onclick="lireLyc();LF.s.contacts.splice('+i+',1);volLycee()">Retirer</button></div>').join('')+'<button class="b" onclick="lireLyc();LF.s.contacts.push({});volLycee()">Ajouter un contact</button>'
  +'<label for="lK">Ajouter au carnet d’échange</label><div style="display:flex;gap:8px;margin-bottom:8px"><select id="lK" aria-label="Type d’échange"><option value="">Note simple</option>'+optC(LF.canal)+'</select><input id="lD" type="date" aria-label="Date de l’échange" max="'+T.auj+'" value="'+esc(LF.date||T.auj)+'"></div><textarea aria-label="Compte rendu" id="lN" class="pl" rows="3" placeholder="Compte rendu d’appel, rendez-vous…">'+esc(LF.note||'')+'</textarea><div style="margin:14px 0"><button class="b p" onclick="sauverLyc(this)">Enregistrer</button></div>'
  +(x.notes||[]).slice().reverse().map(n=>'<div style="border-top:1px solid #eef2f7;padding:9px 0"><small class="gris">'+fr(n.d)+' · '+esc(n.a)+'</small>'+(n.c?' <span class="et bl">'+CANAL[n.c]+'</span>':'')+'<br>'+esc(n.t).replace(/\n/g,'<br>')+'</div>').join('')+'</div>'}
// Consultation seulement (saisies fermées, directeurs) : champs figés, boutons d'enregistrement retirés
const volLyc0=volLycee;volLycee=function(){volLyc0();if(T.saisie!==false)return;document.querySelectorAll('#vol input,#vol select,#vol textarea').forEach(x=>x.disabled=true);document.querySelectorAll('#vol button').forEach(b=>{if(!/fermer|retour/.test(b.getAttribute('onclick')||''))b.remove()})};
function lireLyc(){const x=LF.s;x.etat=$('lE').value;if($('lP')){x.datePres=$('lP').value;x.canal=$('lC').value}LF.canal=$('lK').value;LF.date=$('lD').value;x.resp=$('lR').value;x.alerte=$('lA').value;x.alerteMotif=$('lAm').value;LF.note=$('lN').value;document.querySelectorAll('#vol [data-c]').forEach(i=>x.contacts[+i.dataset.c][i.dataset.k]=i.value.trim())}
async function sauverLyc(b){lireLyc();const x=JSON.parse(JSON.stringify(LF.s));if(x.etat==='Présentation obtenue'&&!x.datePres)return msg('Indiquez la date de la présentation.',false);if(x.etat==='Présentation obtenue'&&!x.canal)return msg('Indiquez si la présentation vient d’un déplacement, d’un mail ou d’un appel.',false);if(x.etat!=='Présentation obtenue'){x.datePres='';x.canal=''}x.noteCanal=LF.canal||'';x.noteDate=LF.date||T.auj;x.contacts=x.contacts.filter(c=>c.nom||c.tel||c.mail);if((LF.note||'').trim())x.note=LF.note.trim();
  b.disabled=true;b.textContent='Enregistrement…';const r=await api('inde',{op:'lycee',uai:LF.uai,suivi:JSON.stringify(x)});if(!r.success){b.disabled=false;b.textContent='Enregistrer';return msg(r.message,false)}
  const l=T.lycees.find(y=>y.uai===LF.uai);if((l.s.resp||'')!==(r.suivi.resp||''))l.resp=r.suivi.resp||(SEC[l.sect]||{}).resp||'';l.s=r.suivi;dessiner();retour();msg('Fiche enregistrée.')}


document.addEventListener('keydown',e=>{if(e.key==='Escape'&&pile.length)retour()});
