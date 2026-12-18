/* ═══════════ NOUVEAUTÉS DE L'APPLICATION ═══════════
   RÈGLE : chaque mise à jour du CRM ajoute une entrée EN TÊTE de cette liste (id unique croissant
   « AAAA-MM-JJ-n »), avec les guides concernés (ids de guides.js, dont la version a été incrémentée).
   hecg-nav.js affiche une fois à chaque membre de l'équipe les entrées qu'il n'a pas encore lues. */
window.HECG_NOUVEAUTES = [
  { id: '2026-12-18-20', date: '18/12/2026', titre: 'Historique beaucoup plus fluide',
    points: [
      'Affichage par lots de 150 lignes : la suite s\'ajoute automatiquement en descendant.',
      'Recherche et filtres instantanés, même sur des dizaines de milliers d\'actions.',
      'Moins de bruit : l\'audit automatique de l\'espace recruteurs n\'écrit plus une ligne toutes les 5 minutes.'],
    guides: ['historique'] },
  { id: '2026-12-18-19', date: '18/12/2026', titre: 'Assistant : notes d\'examens',
    points: [
      'Demandez à l\'assistant : « qui a eu plus de 10/20 au DSCG cette année ? », « moins de 8 à l\'UE 4 du DSCG », « admis en DCG 2025-2026 ». Réponse gratuite, selon vos droits sur les notes.',
      'Gemini surchargé : l\'assistant réessaie tout seul, puis passe sur un modèle de secours.'],
    guides: ['assistant'] },
  { id: '2026-12-18-18', date: '18/12/2026', titre: 'Notes examens : export .xlsx avec répartition par UE',
    points: [
      'L\'export « Excel mis en forme » produit maintenant un fichier .xlsx standard, sans message d\'avertissement à l\'ouverture.',
      'Nouvel onglet « Répartition par UE » : pour chaque UE (ou l\'UE filtrée), candidats, moyenne, taux de réussite, et nombre et % d\'étudiants par tranche (N<6, 6-8, 8-10, 10-12, 12-14, 14-16, ≥16), selon les filtres année et classe.'],
    guides: ['vie-scolaire'] },
  { id: '2026-12-18-17', date: '18/12/2026', titre: 'Notes examens : répartition des notes par tranches',
    points: [
      'Vie scolaire › Notes examens officiels : en filtrant sur une UE, un tableau donne le nombre d\'étudiants et le pourcentage par tranche de notes (N<6, 6-8, 8-10, 10-12, 12-14, 14-16, ≥16).',
      'Il se met à jour selon les filtres année et classe.'],
    guides: ['vie-scolaire'] },
  { id: '2026-12-18-16', date: '18/12/2026', titre: 'Assistant IA : moteur Mistral gratuit',
    points: [
      'L\'assistant peut fonctionner avec Mistral AI, gratuitement : entreprise française, serveurs en Europe.',
      'Offre gratuite : débit limité (environ une requête par seconde) ; une question qui fait plusieurs recherches peut prendre quelques secondes de plus.',
      'L\'assistant reste réservé aux membres du personnel.'],
    guides: ['assistant'] },
  { id: '2026-12-18-15', date: '18/12/2026', titre: 'Assistant IA : compteur de jetons de l\'équipe',
    points: [
      'Paramètres › Assistant IA : requêtes et jetons consommés par l\'équipe (minute en cours, jour, mois), refus du moteur et jauge sur la limite quotidienne.',
      'Compte maître : le compteur de l\'équipe s\'affiche aussi en bas de la bulle de l\'assistant.',
      'La clé Gemini est maintenant vérifiée directement auprès de Google lors de l\'enregistrement.'],
    guides: ['assistant'] },
  { id: '2026-12-18-14', date: '18/12/2026', titre: 'Assistant IA : moteur Google Gemini gratuit',
    points: [
      'L\'assistant peut fonctionner avec Google Gemini (offre gratuite) à la place de Claude Haiku : choix dans Paramètres › Assistant IA.',
      'Avec l\'offre gratuite, des quotas par minute et par jour s\'appliquent : en cas de message « quota atteint », réessayez un peu plus tard.',
      'L\'assistant reste réservé aux membres du personnel.'],
    guides: ['assistant'] },
  { id: '2026-12-18-13', date: '18/12/2026', titre: 'Assistant : beaucoup plus de réponses, toujours gratuites',
    points: [
      'Formateurs : « qui sont les formateurs en mathématiques ? », « formateurs de DSCG1A ».',
      'Fiches express : « infos sur Cabinet Clere », « coordonnées de Dupont » (étudiants, entreprises, formateurs, selon vos droits).',
      'Offres et chiffres : « offres de comptable à Aix », « chiffres clés ».',
      'Mode d\'emploi : « comment partager une offre ? », « où trouver l\'historique ? » — réponse tirée des guides.'],
    guides: ['assistant'] },
  { id: '2026-12-18-12', date: '18/12/2026', titre: 'Contacts MA : étudiants déjà rattachés cochés',
    points: ['En modifiant un contact maître d\'apprentissage, les étudiants qui lui sont déjà rattachés sont cochés et affichés en tête de la liste.'],
    guides: ['entreprises'] },
  { id: '2026-12-18-11', date: '18/12/2026', titre: 'Assistant : il vous emmène où vous voulez',
    points: ['Demandez « amène-moi sur le dossier du partenaire Cabinet Clere », « ouvre le dossier de Dupont » ou « va sur les offres » : l\'assistant ouvre directement la fiche ou la page (gratuit, sans IA). S\'il trouve plusieurs dossiers, il les liste pour que vous choisissiez.'],
    guides: ['assistant'] },
  { id: '2026-12-18-10', date: '18/12/2026', titre: 'Export des offres : ville détaillée',
    points: ['L\'export des offres contient la ville en colonne dédiée, avec le code postal et le département.'],
    guides: ['offres'] },
  { id: '2026-12-18-9', date: '18/12/2026', titre: 'Dossier partenaire : retour à l\'accueil',
    points: ['Le bouton « Fermer la fiche » d\'un dossier partenaire ramène maintenant à l\'accueil des partenaires.'],
    guides: ['entreprises'] },
  { id: '2026-12-18-8', date: '18/12/2026', titre: 'Offres : tri, compteur, réinitialisation et export',
    points: [
      'Tri des offres par date (plus récentes ou plus anciennes d\'abord), par entreprise ou par ville.',
      'Le nombre d\'offres affichées dans la vue actuelle est indiqué au-dessus de la liste.',
      'Nouveaux boutons « Réinitialiser les filtres » et « Exporter la vue » (fichier CSV pour Excel).'],
    guides: ['offres'] },
  { id: '2026-12-18-7', date: '18/12/2026', titre: 'Assistant gratuit et itinéraire corrigé',
    points: [
      'Assistant : mode gratuit sans IA — « exporte les DSCG d\'Aix et de Marseille », « combien d\'inscrits sans alternance ? », « qui a été le plus actif cette semaine ? ». Tapez « aide ».',
      'Dossier étudiant : l\'itinéraire de démarchage trouve désormais les cabinets comptables en direct autour du code postal saisi.'],
    guides: ['assistant', 'etudiants'] },
  { id: '2026-12-18-6', date: '18/12/2026', titre: 'Assistant IA : passage au modèle Haiku',
    points: ['L\'assistant IA utilise désormais Claude Haiku, bien moins coûteux. Pour une demande complexe, précisez-la ou découpez-la en étapes.'],
    guides: ['assistant'] },
  { id: '2026-12-18-5', date: '18/12/2026', titre: 'Carte simplifiée et itinéraire centré sur l\'Ordre des experts-comptables',
    points: [
      'Carte du dossier étudiant : plus de pastilles vertes, toutes les entreprises en bleu (orange si un alternant HECG y est).',
      'Itinéraire de démarchage : les cabinets inscrits à l\'Ordre des experts-comptables sont privilégiés et numérotés en vert ; option « uniquement l\'Ordre ».'],
    guides: ['etudiants', 'entreprises'] },
  { id: '2026-12-18-4', date: '18/12/2026', titre: 'Cabinets comptables sur la carte et itinéraire de démarchage',
    points: [
      'Dossier étudiant : la carte affiche en vert tous les cabinets comptables à 20 km de Marseille.',
      'Nouveau : itinéraire de démarchage — l\'étudiant tape un code postal, le CRM choisit les cabinets les plus proches et l\'ordre de visite le plus court (liens Google Maps, feuille de route à imprimer).',
      'Entreprises : les cabinets comptables rejoignent la base (sans doublon avec les fiches existantes) ; nouveau filtre « Activité ».'],
    guides: ['etudiants', 'entreprises'] },
  { id: '2026-12-18-3', date: '18/12/2026', titre: 'Assistant IA : export de listes',
    points: ['Demandez une liste à l\'assistant (ex. « exporte la liste des DSCG d\'Aix et de Marseille ») : un bouton « Télécharger » donne le fichier, qui s\'ouvre dans Excel. Chaque export est tracé dans l\'Historique.'],
    guides: ['assistant'] },
  { id: '2026-12-18-2', date: '18/12/2026', titre: 'Offres : les annonces republiées ne sont plus perdues',
    points: [
      'Quand une entreprise republie la même annonce (ex. Sonepar, « Apprenti Comptable », republiée le 17/12), elle est de nouveau collectée si l\'ancienne copie est obsolète ou pourvue.',
      'Concerne toutes les sources : France Travail, La Bonne Alternance, alertes Google, alertes et recherche HelloWork.'],
    guides: ['offres'] },
  { id: '2026-12-18-1', date: '18/12/2026', titre: 'Refonte du CRM : menu commun, droits, CV, assistant IA et guides',
    points: [
      'Un menu identique et plus sobre sur toutes les pages (Historique accessible depuis la Vie scolaire, etc.).',
      'Entreprises : tri par note dans les deux sens ; outils SIRENE / SIRET / adresses rangés dans « Configuration avancée ».',
      'Communication : campagnes e-mailing et réseaux sociaux & signature réunis ; relance hebdo en configuration avancée.',
      'Vie scolaire : modules d\'administration regroupés derrière « Configuration avancée ».',
      'Offres : les plus récentes en haut des dossiers étudiants ; passage automatique en « Obsolète » après 2 semaines.',
      'Nouveau : l\'outil CV HECG intégré au CRM (mêmes identifiants, envoi pour validation, dépôt dans le dossier).',
      'Nouveau : l\'Assistant IA, en bas à gauche de chaque page.',
      'Nouveau : les Guides de chaque rubrique (menu « Guides »), mis à jour à chaque évolution.'],
    guides: ['prise-en-main', 'etudiants', 'entreprises', 'offres', 'communication', 'vie-scolaire', 'cv', 'assistant', 'historique', 'pilotage', 'parametres'] }
];
