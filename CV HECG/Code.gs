// ============================================================
//  GOOGLE APPS SCRIPT — CV HECG v2
//  Remplacez TOUT le contenu de votre script .gs par ce code
//  puis déployez une Nouvelle Version (même URL)
// ============================================================

const SHEET_ID          = '1Vy0VEfR7XeooKMC46PDXb5wlR-BVMTEbppmSGJFe4RM';
const FOLDER_BROUILLONS = '1FYntYgAef6TAaN4DA3i4t7wk4dlHHhR7';
const FOLDER_FINAL      = '1WWCs6isHpUmOQ3YLlvsn0dQFIIeVwOP_';

// ============================================================
//  POINT D'ENTRÉE GET  :  validate | load | list_all | rebuild_pdfs
// ============================================================
function doGet(e) {
  const action = (e.parameter.action || 'validate').toLowerCase();
  const nom    = (e.parameter.nom    || '').trim();
  const mdp    = (e.parameter.mdp    || '').trim();
  const type   = (e.parameter.type   || 'drafts').toLowerCase();

  try {
    switch (action) {
      case 'validate':     return validateUser(nom, mdp);
      case 'load':         return loadCV(nom, type);
      case 'list_all':     return listAllCVs(type);
      case 'rebuild_pdfs': return rebuildAllPdfBackups(type === 'drafts' || type === 'final' ? type : 'both');
      default:             return jsonResp({ ok: false, error: 'Action inconnue : ' + action });
    }
  } catch (err) {
    return jsonResp({ ok: false, error: err.message });
  }
}

// ============================================================
//  POINT D'ENTRÉE POST  :  save | save_pdf
// ============================================================
function doPost(e) {
  try {
    const params = JSON.parse(e.postData.contents);
    const { nom, action, type, list } = params;

    // Sauvegarde du PDF visuel (base64 envoyé depuis le navigateur)
    if (action === 'save_pdf' && nom && params.pdfBase64) {
      const t = type || 'drafts';
      savePdfFromBase64(nom, t, params.pdfBase64, params.pdfFilename);
      return jsonResp({ ok: true });
    }

    if (action === 'save' && nom) {
      const t = type || 'drafts';
      saveCV(nom, t, list || []);
      // Fallback : générer le PDF côté serveur si aucun PDF visuel n'a été envoyé
      if (list && list.length > 0) {
        try { createPdfBackup(nom, t, list[0]); } catch(err) { Logger.log('PDF backup error: ' + err.message); }
      }
      return jsonResp({ ok: true });
    }

    return jsonResp({ ok: false, error: 'Paramètres invalides' });
  } catch (err) {
    return jsonResp({ ok: false, error: err.message });
  }
}

// ============================================================
//  AUTHENTIFICATION  — lecture du Google Sheet
// ============================================================
function validateUser(nom, mdp) {
  if (!nom || !mdp) return jsonResp({ valid: false });

  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName('User');
  const rows  = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    const [rowNom, rowPrenom, rowMdp, rowType] = rows[i].map(v => String(v).trim());

    if (rowNom.toLowerCase() === nom.toLowerCase() && rowMdp === mdp) {
      // Compte démo HECG → pas de sauvegarde
      const isDemo   = rowNom.toUpperCase() === 'ETUDIANT' && rowPrenom.toUpperCase() === 'HECG';
      const userType = isDemo ? 'EtudiantHECG' : rowType;

      return jsonResp({
        valid:  true,
        nom:    rowNom,
        prenom: rowPrenom,
        type:   userType   // 'Personnel' | 'Etudiant' | 'EtudiantHECG'
      });
    }
  }

  return jsonResp({ valid: false });
}

// ============================================================
//  SAUVEGARDE DRIVE  — un fichier JSON par utilisateur
// ============================================================
function saveCV(nom, type, list) {
  const folder   = DriveApp.getFolderById(type === 'final' ? FOLDER_FINAL : FOLDER_BROUILLONS);
  const filename = sanitizeFilename(nom) + '.json';

  // Supprimer l'ancien fichier s'il existe
  const existing = folder.getFilesByName(filename);
  while (existing.hasNext()) existing.next().setTrashed(true);

  // Créer le nouveau
  folder.createFile(filename, JSON.stringify(list), MimeType.PLAIN_TEXT);
}

// ============================================================
//  CHARGEMENT DRIVE  — CV d'un utilisateur donné
// ============================================================
function loadCV(nom, type) {
  if (!nom) return jsonResp({ ok: true, list: [] });

  const folder   = DriveApp.getFolderById(type === 'final' ? FOLDER_FINAL : FOLDER_BROUILLONS);
  const filename = sanitizeFilename(nom) + '.json';
  const files    = folder.getFilesByName(filename);

  if (files.hasNext()) {
    try {
      const content = files.next().getBlob().getDataAsString();
      return jsonResp({ ok: true, list: JSON.parse(content) });
    } catch (err) {
      return jsonResp({ ok: false, error: 'Fichier corrompu : ' + err.message });
    }
  }

  return jsonResp({ ok: true, list: [] });
}

// ============================================================
//  LISTE COMPLÈTE  — tous les CV (compte Personnel uniquement)
// ============================================================
function listAllCVs(type) {
  const folder  = DriveApp.getFolderById(type === 'final' ? FOLDER_FINAL : FOLDER_BROUILLONS);
  const files   = folder.getFiles();
  const result  = [];

  while (files.hasNext()) {
    const file = files.next();
    if (!file.getName().endsWith('.json')) continue;
    try {
      const content = JSON.parse(file.getBlob().getDataAsString());
      if (Array.isArray(content) && content.length > 0) {
        result.push({
          student: file.getName().replace('.json', '').toUpperCase(),
          cvs:     content
        });
      }
    } catch (e) {
      // Ignorer les fichiers non-JSON ou corrompus
    }
  }

  // Tri alphabétique par nom étudiant
  result.sort((a, b) => a.student.localeCompare(b.student, 'fr'));
  return jsonResp({ ok: true, all: result });
}

// ============================================================
//  SAUVEGARDE PDF  — copie de sécurité automatique au format PDF
// ============================================================
function createPdfBackup(nom, type, cvEntry) {
  const folder = DriveApp.getFolderById(type === 'final' ? FOLDER_FINAL : FOLDER_BROUILLONS);
  const d      = (cvEntry && cvEntry.data) ? cvEntry.data : (cvEntry || {});

  // Convention : {créateur}_{nomEtudiant}_{prenomEtudiant}_{date}.pdf
  const savedBy      = sanitizeFilename((cvEntry && cvEntry.savedBy) ? cvEntry.savedBy : nom);
  const studentNom   = sanitizeFilename((d.nom    || '').trim()) || 'inconnu';
  const studentPreno = sanitizeFilename((d.prenom || '').trim()) || 'inconnu';
  const date         = ((cvEntry && cvEntry.savedAt) || new Date().toLocaleDateString('fr-FR')).replace(/\//g, '-');
  const pdfName      = savedBy + '_' + studentNom + '_' + studentPreno + '_' + date + '.pdf';

  // Écrase seulement le fichier portant exactement le même nom (même date)
  const existing = folder.getFilesByName(pdfName);
  while (existing.hasNext()) existing.next().setTrashed(true);

  // Construire le contenu du document temporaire
  const doc  = DocumentApp.create('_tmp_cv_' + sanitizeFilename(nom));
  const body = doc.getBody();

  // En-tête
  const fullName = ((d.nom || '') + ' ' + (d.prenom || '')).trim() || 'Sans nom';
  body.appendParagraph(fullName).setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph('Diplôme : ' + (d.diplome || '') + '   |   Date de naissance : ' + (d.dob || ''));
  body.appendParagraph('Enregistré le : ' + (cvEntry.savedAt || new Date().toLocaleDateString('fr-FR')));
  body.appendHorizontalRule();

  // Contact
  body.appendParagraph('Contact').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  [
    ['Téléphone',    d.tel],
    ['Email',        d.email],
    ['Ville',        d.ville],
    ['LinkedIn',     d.linkedin],
    ['Véhiculé(e)',  d.vehicule],
  ].forEach(([lbl, val]) => { if (val) body.appendParagraph(lbl + ' : ' + val); });
  body.appendHorizontalRule();

  // Formation
  body.appendParagraph('Formation').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  (d.edu_blocks || []).filter(b => b.diplome).forEach(b => {
    body.appendParagraph(b.diplome + (b.lieu ? ' — ' + b.lieu : '') + (b.annee ? ' (' + b.annee + ')' : ''));
  });
  body.appendHorizontalRule();

  // Expériences
  body.appendParagraph('Expériences Professionnelles').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  (d.exp_blocks || []).filter(b => b.poste).forEach(b => {
    body.appendParagraph(b.poste + (b.entreprise ? ' — ' + b.entreprise : '') + (b.annee ? ' (' + b.annee + ')' : ''))
      .setHeading(DocumentApp.ParagraphHeading.HEADING3);
    (b.missions || []).filter(m => m).forEach(m => body.appendListItem(m));
  });
  body.appendHorizontalRule();

  // Soft Skills
  const soft = [...(d.soft_checks || []), d.soft_extra1, d.soft_extra2, d.soft_extra3].filter(Boolean);
  if (soft.length) { body.appendParagraph('Soft Skills').setHeading(DocumentApp.ParagraphHeading.HEADING2); body.appendParagraph(soft.join(' · ')); }

  // Compétences métier
  const hard = [...(d.hard_checks || []), d.hard_extra1, d.hard_extra2, d.hard_extra3].filter(Boolean);
  if (hard.length) { body.appendParagraph('Compétences Métier').setHeading(DocumentApp.ParagraphHeading.HEADING2); body.appendParagraph(hard.join(' · ')); }

  // Informatique
  const info = [d.check_office !== false ? 'Pack Office' : '', d.info_extra1, d.info_extra2, d.info_extra3].filter(Boolean);
  if (info.length) { body.appendParagraph('Informatique').setHeading(DocumentApp.ParagraphHeading.HEADING2); body.appendParagraph(info.join(' · ')); }

  // Langues
  const langs = (d.lang_blocks || []).filter(l => l.langue);
  if (langs.length) {
    body.appendParagraph('Langues').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    langs.forEach(l => body.appendParagraph(l.langue + ' — ' + (l.niveau || '')));
  }

  // Centres d'intérêt
  const hobbies = [...(d.hobby_checks || []), d.hobby_extra1, d.hobby_extra2, d.hobby_extra3].filter(Boolean);
  if (hobbies.length) { body.appendParagraph("Centres d'intérêt").setHeading(DocumentApp.ParagraphHeading.HEADING2); body.appendParagraph(hobbies.join(' · ')); }

  doc.saveAndClose();

  // Exporter en PDF et enregistrer dans le dossier Drive
  const docFile = DriveApp.getFileById(doc.getId());
  folder.createFile(docFile.getAs(MimeType.PDF).setName(pdfName));
  docFile.setTrashed(true); // supprimer le doc temporaire
}

// ============================================================
//  SAUVEGARDE PDF DEPUIS BASE64  — reçu depuis le navigateur
//  pdfFilename : nom sans extension, ex. "velcker_russo_marie_03-06-2026"
// ============================================================
function savePdfFromBase64(nom, type, base64, pdfFilename) {
  const folder  = DriveApp.getFolderById(type === 'final' ? FOLDER_FINAL : FOLDER_BROUILLONS);
  const pdfName = (pdfFilename ? sanitizeFilename(pdfFilename) : sanitizeFilename(nom)) + '.pdf';

  // Écrase seulement le fichier portant exactement le même nom (même date)
  const existing = folder.getFilesByName(pdfName);
  while (existing.hasNext()) existing.next().setTrashed(true);

  const bytes = Utilities.base64Decode(base64);
  const blob  = Utilities.newBlob(bytes, MimeType.PDF, pdfName);
  folder.createFile(blob);
}

// ============================================================
//  RECONSTRUCTION RÉTROACTIVE — génère les PDF pour tous les
//  JSON existants dans les dossiers Drive
//  Appel : GET ?action=rebuild_pdfs&type=both|drafts|final
// ============================================================
function rebuildAllPdfBackups(type) {
  const results = { processed: 0, skipped: 0, errors: [] };

  const targets = type === 'both'
    ? [['drafts', FOLDER_BROUILLONS], ['final', FOLDER_FINAL]]
    : [[type,     type === 'final' ? FOLDER_FINAL : FOLDER_BROUILLONS]];

  for (const [t, folderId] of targets) {
    const folder = DriveApp.getFolderById(folderId);
    const files  = folder.getFiles();

    while (files.hasNext()) {
      const file = files.next();
      if (!file.getName().endsWith('.json')) continue;

      try {
        const content = JSON.parse(file.getBlob().getDataAsString());
        if (!Array.isArray(content) || content.length === 0) { results.skipped++; continue; }
        const baseName = file.getName().replace('.json', '');
        createPdfBackup(baseName, t, content[0]);
        results.processed++;
      } catch (err) {
        results.errors.push(file.getName() + ' : ' + err.message);
      }
    }
  }

  return jsonResp({ ok: results.errors.length === 0, ...results });
}

// ============================================================
//  UTILITAIRES
// ============================================================

// Nom de fichier sûr (pas de caractères spéciaux)
function sanitizeFilename(nom) {
  return nom.toLowerCase()
    .normalize('NFD').replace(/[̀-ͯ]/g, '') // supprimer accents
    .replace(/[^a-z0-9_\-]/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_|_$/g, '');
}

// Réponse JSON avec headers CORS
function jsonResp(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
