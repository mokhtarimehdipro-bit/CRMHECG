/* ═══════════ GUIDES DES PROCESS DU CRM (page guide.html) ═══════════
   Un guide par rubrique, versionné. RÈGLE : à chaque mise à jour de l'application, incrémenter la version
   des guides concernés (champ version + date + entrée en tête de « historique ») et ajouter une entrée
   dans nouveautes.js (alerte « Nouveautés » affichée dans l'application). */
window.HECG_GUIDES = [
{
  id: 'prise-en-main', titre: 'Prise en main du CRM', public: 'Toute l\'équipe', page: 'dashboard.html',
  version: '1.6', date: '31/12/2026',
  resume: 'Se connecter, se repérer dans le menu et utiliser les outils présents sur toutes les pages.',
  sections: [
    { t: 'À quoi sert le CRM', p: [
      'Le CRM HECG centralise tout le suivi de l\'école : les étudiants (de la prospection à la sortie), les entreprises partenaires, les offres d\'alternance, les relances, la communication et la vie scolaire.',
      'Une seule règle : ce qui n\'est pas noté dans le CRM n\'existe pas pour le reste de l\'équipe. Chaque échange, chaque relance, chaque document y est tracé.'] },
    { t: 'Se connecter', l: [
      'Ouvrez la page de connexion du CRM et saisissez votre identifiant (référence ou adresse @hecg.fr) et votre mot de passe.',
      'La session reste ouverte 7 jours sur le même navigateur. Si un message « session expirée » apparaît, reconnectez-vous simplement.',
      'Mot de passe oublié : demandez à m.mokhtari@hecg.fr de le réinitialiser (Paramètres).'] },
    { t: 'Le menu', l: [
      'Le même menu est présent sur toutes les pages : Étudiants, Entreprises, Alertes, Offres, Statistiques, Communication, Tâches, CV, Vie scolaire, puis les rubriques réservées (Pilotage Workspace, Historique, Paramètres) selon vos droits, Trophées et Guides.',
      'Nouvelle présentation : le menu est à gauche. En bas du menu, « Ancienne présentation » revient au menu du haut et aux thèmes d\'apparence ; le bouton « Nouvelle présentation » fait le chemin inverse. Le choix est gardé sur l\'ordinateur.',
      'Objectifs : vos chiffres par catégorie (admission, suivi, visites, ateliers, entreprises, lycées). Survolez une ligne ou cliquez sur « ? » pour lire ce qui est attendu, cliquez sur un chiffre pour voir la liste. « Mon périmètre attitré » rappelle vos classes et vos secteurs ; « Mon périmètre en suppléance », ceux que vous suppléez. Ce que vous faites en suppléance compte dans vos objectifs (ligne « Dont fait en suppléance »), pas dans ceux du titulaire.',
      'Lycées : les fiches de tous les lycées des secteurs. Ouvrez-en une pour noter un échange, ajouter un contact ou programmer un rappel.',
      'Suivi des étudiants sans alternance : un contact est compté quand le responsable de l\'étudiant écrit une note dans le carnet d\'échange. La note d\'un suppléant de la classe compte dans les objectifs du suppléant. Les notes de l\'étudiant ou d\'un autre collègue restent visibles mais ne comptent pas.',
      'Appels en série (dans Objectifs) : affichez toutes les entreprises, tous les lycées ou tous les étudiants de votre périmètre, avec leur numéro. Après chaque appel, cliquez sur « Appel fait » : la date et l\'heure sont inscrites dans la fiche. Vous pouvez aussi cocher plusieurs lignes, ajouter un compte rendu et annuler un appel pendant une heure. L\'onglet « Liste INSEE » montre les entreprises de vos secteurs qui n\'ont pas encore de fiche : « Appel fait » crée la fiche HECG et y note l\'appel, pendant que vous continuez.',
      'Saisie guidée (dans Objectifs) : choisissez une tâche, remplissez la fiche affichée, puis « Enregistrer et suivant ». L\'échange est ajouté au dossier de l\'étudiant, à la fiche de l\'entreprise ou à celle du lycée, et vos objectifs se mettent à jour. « Passer » laisse la fiche pour plus tard.',
      'Carte du dossier étudiant : la case « Afficher les autres entreprises du secteur » affiche en jaune les entreprises des secteurs HECG (source : INSEE). Elles ne sont pas dans la base HECG tant que vous ne les ajoutez pas depuis leur bulle.',
      'La rubrique où vous êtes est surlignée. Si une rubrique n\'apparaît pas, c\'est qu\'elle ne fait pas partie de vos accès.',
      'Un bandeau jaune « lecture seule » signifie que vous pouvez consulter la rubrique sans la modifier.'] },
    { t: 'Les outils présents partout', l: [
      'En bas à gauche : le bouton rond de personnalisation (thèmes d\'apparence, débloqués avec les niveaux) et, juste à côté, le bouton « Assistant IA ».',
      'En bas à droite : la pastille de présence et la messagerie interne (voir qui est connecté, écrire à un collègue ; un message non lu est relancé par mail au bout de 10 minutes).',
      'Après chaque mise à jour du CRM, une fenêtre « Nouveautés » s\'affiche une fois : lisez-la, elle renvoie vers les guides modifiés.'] },
    { t: 'Usages du quotidien', l: [
      'En arrivant : ouvrez Alertes pour voir vos relances du jour, puis Tâches.',
      'Après chaque appel ou rendez-vous : notez l\'échange dans le carnet de route de l\'étudiant ou l\'historique de l\'entreprise.',
      'Une question rapide (« qui est sans alternance en DCG 1 ? ») : posez-la à l\'Assistant IA.'] }
  ],
  historique: [{ version: '1.6', date: '31/12/2026', changements: ['Appels en série : « Appel fait » en un clic, daté dans la fiche.', 'Suppléances : périmètre distinct, et chaque action compte dans les objectifs du suppléant.', 'Tableau de pilotage : les responsables de secteur sans classe apparaissent.'] }, { version: '1.5', date: '30/12/2026', changements: ['Objectifs, Lycées et saisie guidée ouverts à toute l\'équipe.'] }, { version: '1.4', date: '30/12/2026', changements: ['Contact avec un étudiant : seules les notes de son responsable comptent dans les indicateurs.'] }, { version: '1.3', date: '30/12/2026', changements: ['Saisie guidée, suppléances par classe ou par secteur et entreprises du secteur sur la carte.'] }, { version: '1.2', date: '30/12/2026', changements: ['Périmètre et suppléances dans Objectifs.'] }, { version: '1.1', date: '30/12/2026', changements: ['Nouvelle présentation au choix et onglet Objectifs.'] }, { version: '1.0', date: '18/12/2026', changements: ['Première version : menu commun, outils partagés, nouveautés.'] }]
},
{
  id: 'etudiants', titre: 'Étudiants : base et dossiers', public: 'Toute l\'équipe', page: 'dashboard.html',
  version: '1.3', date: '18/12/2026',
  resume: 'Retrouver, créer et suivre un étudiant, de la prospection à la sortie (Alumni).',
  sections: [
    { t: 'À quoi ça sert', p: ['La base Étudiants est le cœur du CRM : chaque personne (prospect, préinscrit, inscrit, sorti, alumni) a une fiche et un dossier complet avec son parcours, ses échanges, ses candidatures et ses documents.'] },
    { t: 'Ce que l\'on peut faire — la liste', l: [
      'Filtrer par typologie (Actifs, Inscrits, Préinscrits, Prospects, Sorties, Refusés, Alumni), par campus, par classe, par statut (En recherche, En initial, En alternance, En contrat, Non su) et par référent HECG.',
      '« + Ajouter un étudiant » : créer une fiche (nom, prénom, mail, téléphone, campus, classe, statut, typologie, référent, entreprise, CV…).',
      '« Exporter CSV » : exporter la liste filtrée (l\'export est tracé dans l\'Historique).',
      'Supprimer une fiche demande un motif ; elle part aux Archives et peut être restaurée.'] },
    { t: 'Ce que l\'on peut faire — le dossier', l: [
      'Coordonnées, comptes de l\'étudiant (mail @hecg.fr, mot de passe de son espace), entreprise actuelle et anciennes entreprises (« + Lier » / « Retirer »).',
      'Carnet de route : noter chaque échange ; cochez « Visible pour l\'étudiant » si la note peut apparaître dans son espace.',
      'Programmer une alerte étudiant : date, répétition, destinataire et message — elle apparaîtra dans Alertes.',
      'Offres d\'alternance ciblées : les offres partagées avec l\'étudiant, les plus récentes en haut ; une offre de plus de 2 semaines passe automatiquement « Obsolète ».',
      'Suivi des candidatures : tableau des démarches de l\'étudiant (société, contact, type de candidature, suites).',
      'Curriculum Vitae : consulter le CV déposé ou ouvrir l\'outil CV HECG.',
      'Documents (GED) : déposer un document dans le dossier Drive de l\'étudiant, lier ou scanner un dossier.',
      'Carte des entreprises : toutes les entreprises de la base, orange si elles accueillent un alternant HECG, bleu sinon.',
      'Itinéraire de démarchage : l\'étudiant tape son code postal, choisit le nombre de cabinets (5 à 12) et le mode (à pied, transports, voiture) ; le CRM choisit les cabinets comptables les plus proches en privilégiant ceux inscrits à l\'Ordre des experts-comptables (numéros verts), propose l\'ordre de visite le plus court, le trace sur la carte, donne les liens Google Maps et une feuille de route à imprimer.'] },
    { t: 'Usages du quotidien', l: [
      'Un prospect appelle : cherchez-le par son nom ; s\'il n\'existe pas, créez la fiche en typologie Prospect et notez l\'échange dans le carnet de route.',
      'Un étudiant signe son contrat : liez l\'entreprise dans « Entreprise actuelle », passez le statut à « En alternance », notez la date dans le carnet.',
      'Relancer un étudiant sans nouvelles : programmez une alerte à J+7 depuis son dossier.',
      'Préparer un entretien : ouvrez le dossier, relisez le carnet de route et les candidatures en cours.',
      'Un étudiant sans alternance veut démarcher : ouvrez la carte avec lui, lancez un itinéraire depuis son code postal, imprimez la feuille de route ; il note ensuite chaque visite dans son suivi des candidatures.'] },
    { t: 'Bon à savoir', l: [
      'Typologie « SORTIE ALUMNI » = fin d\'études (diplôme obtenu ou non) ; les autres sorties gardent leur motif.',
      'Le référent pédagogique est fixé par classe.',
      'Toute modification est tracée dans l\'Historique avec votre nom.'] }
  ],
  historique: [{ version: '1.3', date: '18/12/2026', changements: ['Itinéraire de démarchage : les cabinets sont cherchés en direct dans le registre officiel autour du code postal (fonctionne même pour les cabinets pas encore dans la base).'] },
    { version: '1.2', date: '18/12/2026', changements: ['Carte : retour au bleu / orange pour toutes les entreprises. Itinéraire : cabinets inscrits à l\'Ordre privilégiés et affichés en vert, option « uniquement l\'Ordre ».'] },
    { version: '1.1', date: '18/12/2026', changements: ['Cabinets comptables en vert sur la carte du dossier ; itinéraire de démarchage à partir d\'un code postal.'] },
    { version: '1.0', date: '18/12/2026', changements: ['Première version. Offres du dossier triées des plus récentes aux plus anciennes ; obsolescence automatique à 2 semaines.'] }]
},
{
  id: 'entreprises', titre: 'Entreprises partenaires', public: 'Toute l\'équipe', page: 'partenaires.html',
  version: '1.7', date: '31/12/2026',
  resume: 'Gérer les entreprises, leurs interlocuteurs, les alternants placés et l\'historique des échanges.',
  sections: [
    { t: 'À quoi ça sert', p: ['La rubrique Entreprises regroupe toutes les entreprises en relation avec HECG : partenaires qui accueillent des alternants, prospects, entreprises qui publient des offres. Chaque entreprise a une note (score) qui reflète la relation.'] },
    { t: 'Ce que l\'on peut faire', l: [
      'Rechercher, trier par note (meilleures ou moins bonnes d\'abord) ou par nom.',
      '« Carte et itinéraire » : les partenaires (en orange, ceux qui ont un alternant), les autres entreprises des secteurs en jaune, et un itinéraire de démarchage des cabinets comptables depuis un code postal. Les filtres de la page s\'appliquent aussi à la carte.',
      '« Nouvelle entreprise (SIRET) » : créer l\'entreprise à partir de son SIRET (adresse officielle récupérée automatiquement).',
      '« + Nouveau contact » : ajouter un interlocuteur (coordonnées pro et perso, poste, case « Maître d\'apprentissage »). Le CRM vérifie les doublons.',
      'Onglet « Toutes les entreprises des secteurs » : 57 428 établissements employeurs (source INSEE) avec SIRET, adresse, code postal, ville, activité et effectif. Filtrez, exportez, et cliquez sur « Créer » pour ouvrir une fiche HECG déjà remplie, ou cochez plusieurs lignes pour créer un lot (50 à la fois, 500 pour un administrateur). Une entreprise déjà présente n\'est jamais recréée.',
      'Fiche entreprise : interlocuteurs, alternants HECG en poste, anciens alternants, offres, historique des échanges, relance (Demain, J+7, 1 mois).',
      'Exporter le dossier d\'une entreprise ou la liste (CSV).',
      'Filtre « Activité » : afficher seulement les cabinets comptables, ou tout sauf eux.',
      'Configuration avancée (administrateurs) : recaler les adresses via SIRENE, compléter les SIRET, normaliser les adresses, importer les cabinets comptables à 20 km de Marseille (registre SIRENE, code 69.20Z — les doublons sont vérifiés avant tout ajout, et l\'import peut être relancé pour récupérer les nouveaux cabinets).'] },
    { t: 'Cabinets comptables importés', l: [
      'Ils arrivent sans interlocuteur : ajoutez le contact dès le premier échange.',
      'La colonne « Ordre des experts-comptables » vaut Oui pour les cabinets qui appliquent la convention collective des experts-comptables (IDCC 787) : ce sont les cabinets inscrits à l\'Ordre, privilégiés dans l\'itinéraire de démarchage des étudiants.',
      'La colonne « Opposition prospection » indique les cabinets qui ont refusé la prospection commerciale dans le registre SIRENE : ne leur envoyez pas de campagne commerciale ; une candidature d\'étudiant reste possible.'] },
    { t: 'Le score', l: [
      '100 points d\'office pour toute entreprise, puis des points chaque jour pour chaque alternant présent (plus il y a d\'alternants, plus le gain est fort).',
      'Trier par note permet de repérer les partenaires clés à soigner et les entreprises à relancer.'] },
    { t: 'Usages du quotidien', l: [
      'Après un appel à un tuteur : ouvrez la fiche, ajoutez l\'échange dans l\'historique et programmez la prochaine relance.',
      'Un étudiant signe chez une nouvelle entreprise : créez-la par son SIRET, ajoutez le maître d\'apprentissage, puis liez l\'étudiant.',
      'Avant un salon : triez par note décroissante pour inviter vos meilleurs partenaires.'] }
  ],
  historique: [{ version: '1.7', date: '31/12/2026', changements: ['Carte et itinéraire de démarchage, comme dans le dossier étudiant.'] }, { version: '1.6', date: '30/12/2026', changements: ['Potentiel de chaque secteur dans l\'onglet Objectifs : entreprises référencées, potentielles et restantes, avec un lien vers la liste.'] },
    { version: '1.5', date: '30/12/2026', changements: ['Onglet « Toutes les entreprises des secteurs » (INSEE) et création de fiches en un clic.'] },
    { version: '1.4', date: '18/12/2026', changements: ['Modifier un contact MA : les étudiants déjà rattachés à ce maître d\'apprentissage sont cochés et affichés en tête de liste.'] },
    { version: '1.3', date: '18/12/2026', changements: ['« Fermer la fiche » ramène désormais à l\'accueil des partenaires.'] },
    { version: '1.2', date: '18/12/2026', changements: ['Repérage des cabinets inscrits à l\'Ordre des experts-comptables lors de l\'import.'] },
    { version: '1.1', date: '18/12/2026', changements: ['Import des cabinets comptables (SIRENE, 20 km) avec vérification des doublons ; filtre par activité.'] },
    { version: '1.0', date: '18/12/2026', changements: ['Première version. Tri par note dans les deux sens ; boutons SIRENE / SIRET / adresses déplacés dans « Configuration avancée ».'] }]
},
{
  id: 'alertes', titre: 'Alertes et relances', public: 'Toute l\'équipe', page: 'alertes.html',
  version: '1.0', date: '18/12/2026',
  resume: 'Ne jamais oublier une relance : étudiants et entreprises.',
  sections: [
    { t: 'À quoi ça sert', p: ['Les alertes sont des rappels datés programmés depuis un dossier étudiant ou une fiche entreprise. Le jour venu, un mail part au destinataire et une tâche est créée.'] },
    { t: 'Ce que l\'on peut faire', l: [
      'Voir « Mes relances & alertes » séparées en Entreprises et Étudiants, et l\'historique des alertes passées.',
      'Modifier une alerte (date, fréquence, destinataire, message), la marquer faite ou l\'annuler.',
      'Fréquences : unique ou répétée (chaque semaine, chaque mois…).'] },
    { t: 'Usages du quotidien', l: [
      'Chaque matin : traitez les alertes du jour, notez le résultat dans le dossier concerné, puis marquez l\'alerte comme faite.',
      'Une relance ne peut pas être faite : décalez la date plutôt que de laisser l\'alerte en retard.'] }
  ],
  historique: [{ version: '1.0', date: '18/12/2026', changements: ['Première version.'] }]
},
{
  id: 'offres', titre: 'Offres d\'alternance', public: 'Toute l\'équipe', page: 'offres.html',
  version: '1.3', date: '18/12/2026',
  resume: 'La bourse aux offres : collecte automatique, qualification et partage aux étudiants.',
  sections: [
    { t: 'À quoi ça sert', p: ['La Bourse aux offres rassemble les offres d\'alternance collectées automatiquement chaque jour (France Travail, HelloWork et autres sources) ou ajoutées à la main, pour les partager aux étudiants qui cherchent.'] },
    { t: 'Ce que l\'on peut faire', l: [
      'Rechercher par mot-clé ; la barre propose aussi directement les entreprises (sans tenir compte des accents).',
      'Voir les offres partagées, les obsolètes, la carte.',
      'Compteur « X offres affichées sur Y » au-dessus des offres, tri par date (plus récentes ou plus anciennes d\'abord), par entreprise ou par ville.',
      '« Réinitialiser les filtres » : remet la recherche, tous les filtres, le tri et les boutons partagées/obsolètes à zéro.',
      '« Exporter la vue » : télécharge un fichier CSV (ouvrable dans Excel) contenant exactement les offres affichées, avec la ville, le code postal et le département.',
      'Fiche de l\'offre : titre, entreprise, source, lien, ville, qualité (À qualifier, Vérifiée, Obsolète…), notes internes.',
      '« Partager l\'offre » : cibler une classe ou des étudiants, ajouter un message ; l\'expéditeur reçoit un récapitulatif unique par mail.',
      'Sélection multiple : appliquer une qualité ou un statut à plusieurs offres d\'un coup.',
      '« + Ajouter une offre » : saisir une offre reçue directement d\'une entreprise.'] },
    { t: 'Règles automatiques', l: [
      'Les annonces des écoles et CFA concurrents sont écartées à la collecte.',
      'Toute offre de plus de 2 semaines passe automatiquement en « Obsolète », partagée ou non.',
      'Une annonce republiée par une entreprise (même intitulé, nouvelle publication) est de nouveau collectée si l\'ancienne copie est obsolète ou pourvue ; seule une copie encore active compte comme doublon.'] },
    { t: 'Usages du quotidien', l: [
      'Chaque jour : qualifiez les nouvelles offres « À qualifier » (vérifiez le lien et l\'alternance), puis partagez les bonnes aux classes concernées.',
      'Un étudiant cherche dans un secteur précis : recherchez par mot-clé ou entreprise et partagez-lui directement.'] }
  ],
  historique: [{ version: '1.3', date: '18/12/2026', changements: ['Export : colonnes Ville, Code postal et Département.'] },
    { version: '1.2', date: '18/12/2026', changements: ['Tri par date, compteur des offres affichées, bouton de réinitialisation des filtres et export de la vue.'] },
    { version: '1.1', date: '18/12/2026', changements: ['Les annonces republiées (même intitulé, même entreprise) ne sont plus écartées comme doublons quand l\'ancienne copie est obsolète ou pourvue.'] },
    { version: '1.0', date: '18/12/2026', changements: ['Première version. Recherche HelloWork directe ajoutée ; suggestion d\'entreprises dans la recherche ; obsolescence automatique à 2 semaines.'] }]
},
{
  id: 'statistiques', titre: 'Statistiques (centre de pilotage)', public: 'Toute l\'équipe', page: 'statistiques.html',
  version: '1.0', date: '18/12/2026',
  resume: 'Les chiffres clés de l\'école en un coup d\'œil.',
  sections: [
    { t: 'À quoi ça sert', p: ['Le centre de pilotage 360 donne les indicateurs de l\'année : scolarité, pipe commercial des futures rentrées, placement en alternance par classe, réseau d\'entreprises et offres, sorties.'] },
    { t: 'Ce que l\'on peut faire', l: [
      'Lire chaque bloc (1. Scolarité, 2. Pipe commercial, 3. Placement par classe, 3bis. Préinscrits placés, 4. Réseau & offres, 5. Sorties).',
      '« Détails » : afficher la liste des étudiants ou entreprises derrière un chiffre.'] },
    { t: 'Usages du quotidien', l: [
      'Chaque lundi : vérifier le taux de placement par classe et repérer les classes à prioriser.',
      'En réunion : partir des chiffres puis ouvrir le détail pour agir sur les noms.'] }
  ],
  historique: [{ version: '1.0', date: '18/12/2026', changements: ['Première version.'] }]
},
{
  id: 'communication', titre: 'Communication', public: 'Toute l\'équipe', page: 'campagnes.html',
  version: '1.0', date: '18/12/2026',
  resume: 'Campagnes e-mailing, signature HECG et suivi des posts sur les réseaux.',
  sections: [
    { t: 'À quoi ça sert', p: ['La rubrique Communication réunit deux onglets : « Campagnes e-mailing » (mails groupés aux étudiants, prospects ou entreprises) et « Réseaux sociaux & signature » (signature mail commune et planning des posts).'] },
    { t: 'Campagnes e-mailing', l: [
      '« + Créer une campagne » : choisir les destinataires (étudiants en recherche, préinscrits, prospects, inscrits, entreprises avec ou sans alternants, anciens), affiner avec les filtres avancés (campus, classes, statut, référent, dates, maîtres d\'apprentissage, sources…).',
      'Toujours vérifier l\'« Aperçu des destinataires » avant de lancer.',
      'Rédiger l\'objet et le message, joindre une pièce, choisir la fréquence et la durée.',
      'Configuration avancée : la relance hebdomadaire automatique des étudiants en recherche (réglages, test).'] },
    { t: 'Réseaux sociaux & signature', l: [
      'Signature HECG : changer la bannière, prévisualiser, puis exporter vers toutes les signatures du domaine (une seule signature pour toute l\'équipe).',
      'Suivi des posts : « + Nouveau post » (titre, plateforme, thème, idée, dates), état de publication et validation direction.'] },
    { t: 'Usages du quotidien', l: [
      'Annoncer une journée portes ouvertes : campagne vers prospects et préinscrits du campus concerné, test à votre adresse d\'abord.',
      'Préparer le post de la semaine : créer la fiche, la soumettre à la validation direction, puis passer l\'état à « publié ».'] }
  ],
  historique: [{ version: '1.0', date: '18/12/2026', changements: ['Première version. Campagnes et communication regroupées ; relance hebdo et anciennes campagnes événements en configuration avancée ; comptes des sortis déplacés dans Pilotage Workspace.'] }]
},
{
  id: 'taches', titre: 'Tâches de l\'équipe', public: 'Toute l\'équipe', page: 'missions.html',
  version: '1.0', date: '18/12/2026',
  resume: 'La liste des choses à faire, partagée et suivie.',
  sections: [
    { t: 'À quoi ça sert', p: ['Les tâches regroupent les missions reçues par mail, les tâches créées à la main et celles issues des alertes. Chacune a une échéance, une catégorie (Suivi étudiant, Entreprises, Administratif, Communication, Pédagogie) et peut être liée à un étudiant ou une entreprise.'] },
    { t: 'Ce que l\'on peut faire', l: [
      'Créer une tâche, l\'assigner, fixer l\'échéance, la marquer urgente.',
      'Filtrer par catégorie, voir les tâches terminées.',
      'Commenter, clôturer : la clôture compte pour vos trophées.'] },
    { t: 'Usages du quotidien', l: [
      'Chaque matin : traitez d\'abord les tâches urgentes et celles dont l\'échéance est passée.',
      'Une demande arrive par oral : créez la tâche tout de suite pour qu\'elle ne se perde pas.'] }
  ],
  historique: [{ version: '1.0', date: '18/12/2026', changements: ['Première version.'] }]
},
{
  id: 'cv', titre: 'Outil CV HECG', public: 'Toute l\'équipe (et étudiants)', page: 'cv.html',
  version: '1.0', date: '18/12/2026',
  resume: 'Créer un CV au format HECG, l\'enregistrer, le faire valider et le déposer dans le dossier.',
  sections: [
    { t: 'À quoi ça sert', p: ['L\'outil CV HECG produit des CV homogènes, sur une page, aux couleurs de l\'école. Il est intégré au CRM : on s\'y connecte avec ses identifiants CRM.'] },
    { t: 'Ce que l\'on peut faire', l: [
      'Remplir le formulaire (formation, expériences, compétences, langues, centres d\'intérêt, photo) : l\'aperçu se met à jour en direct.',
      '« Brouillon » : enregistrer sur le Drive de l\'école ; « Mes CV » : retrouver ses versions.',
      'Imprimer / PDF : enregistre aussi le CV finalisé sur le Drive.',
      '« Envoyer pour validation » : le CV part en PDF au pôle pédagogique et au service communication ; l\'auteur est en copie et reçoit les réponses.',
      'Étudiant : « Mettre dans mon dossier » remplace le CV de son dossier CRM.',
      'Équipe : « Tous les CV » permet de consulter les CV de tous les étudiants et de l\'équipe.'] },
    { t: 'Confidentialité', l: ['Un étudiant ne voit que ses propres CV. L\'équipe voit tout. Chaque enregistrement et chaque envoi est tracé.'] },
    { t: 'Usages du quotidien', l: [
      'Atelier CV : chaque étudiant ouvre « Créer ou modifier mon CV » depuis son espace, travaille, puis envoie pour validation.',
      'Validation : le pôle pédagogique répond par mail ; une fois validé, l\'étudiant clique « Mettre dans mon dossier ».'] }
  ],
  historique: [{ version: '1.0', date: '18/12/2026', changements: ['Première version : l\'outil CV est intégré au CRM (mêmes identifiants, envoi pour validation, dépôt dans le dossier).'] }]
},
{
  id: 'assistant', titre: 'Assistant IA', public: 'Toute l\'équipe', page: '',
  version: '1.9', date: '18/12/2026',
  resume: 'Poser une question au CRM en langage naturel ou lui confier une action simple.',
  sections: [
    { t: 'À quoi ça sert', p: ['L\'assistant IA (bouton en bas à gauche de chaque page) interroge le CRM à votre place : il cherche des étudiants, des entreprises, des offres, lit un dossier, donne des chiffres, rédige un mail. Il agit avec vos droits : il ne voit que ce que vous pouvez voir.'] },
    { t: 'Ce que l\'on peut faire', l: [
      'Questions : « Quels étudiants de BTS CG 1 Aix sont sans alternance ? », « Résume le dossier de Léa Dupont », « Quelles offres de comptable à Marseille cette semaine ? ».',
      'Renseignements (gratuit) : « Qui sont les formateurs en mathématiques ? », « formateurs de DSCG1A », « infos sur Cabinet Clere », « coordonnées de Dupont », « offres de comptable à Aix », « chiffres clés ».',
      'Utilisation de l\'application (gratuit) : « comment partager une offre ? », « où trouver l\'historique ? » — la réponse est tirée de ces guides, avec le lien vers le guide et la page.',
      'Navigation (gratuit) : « Amène-moi sur le dossier du partenaire Cabinet Clere », « Ouvre le dossier de Dupont », « Va sur les offres ». Un seul résultat : l\'assistant vous y emmène ; plusieurs : il propose la liste à cliquer.',
      'Rédaction : « Rédige un mail de relance au tuteur de Paul Martin ».',
      'Exports : « Exporte-moi la liste des DSCG d\'Aix et de Marseille » — un bouton « Télécharger » apparaît sous la réponse (fichier qui s\'ouvre dans Excel). Par défaut les inscrits ; précisez « prospects », « sortis » ou un campus si besoin.',
      'Actions (seulement si vous le demandez clairement) : ajouter une note au carnet de route, programmer une alerte, noter un échange sur une entreprise.',
      '« Nouvelle » : repartir d\'une conversation vide.'] },
    { t: 'Règles', l: [
      'Chaque question, chaque recherche et chaque écriture est tracée dans l\'Historique.',
      'Chacun dispose d\'un quota mensuel de jetons (affiché sous la zone de saisie), renouvelé le 1er du mois.',
      'Vérifiez toujours une information importante dans le dossier avant de la transmettre.'] }
  ],
  historique: [{ version: '1.9', date: '18/12/2026', changements: ['Notes d\'examens (gratuit) : « qui a eu plus de 10/20 au DSCG cette année ? », « notes de l\'UE 4 du DSCG », « admis en DCG 2025-2026 », selon vos droits sur Vie scolaire › Notes. Gemini : nouvelles tentatives automatiques et modèle de secours quand Google est surchargé.'] },
    { version: '1.8', date: '18/12/2026', changements: ['Nouveau moteur gratuit : Mistral AI (entreprise française, serveurs en Europe, offre gratuite « Experiment »). Choix du moteur, clé et bouton « Tester » dans Paramètres › Assistant IA.'] },
    { version: '1.7', date: '18/12/2026', changements: ['Compteur de l\'équipe (Paramètres › Assistant IA, et dans la bulle pour le compte maître) : requêtes et jetons à la minute, du jour et du mois, refus du moteur, jauge sur la limite quotidienne. La clé Gemini est vérifiée auprès de Google à l\'enregistrement.'] },
    { version: '1.6', date: '18/12/2026', changements: ['Deux moteurs d\'IA au choix (Paramètres, compte maître) : Claude Haiku (payant à l\'usage) ou Google Gemini (offre gratuite, avec quotas par minute et par jour). L\'assistant reste réservé aux membres du personnel.'] },
    { version: '1.5', date: '18/12/2026', changements: ['Mode gratuit enrichi : formateurs par matière ou classe, fiche express d\'un étudiant, d\'une entreprise ou d\'un formateur, offres actives, chiffres clés, réponses tirées des guides.'] },
    { version: '1.4', date: '18/12/2026', changements: ['Navigation gratuite : l\'assistant ouvre le dossier d\'une entreprise ou d\'un étudiant, ou une page de l\'application.'] },
    { version: '1.3', date: '18/12/2026', changements: ['Mode gratuit, sans IA : exports d\'étudiants (classe, campus, prospects, sans alternance), comptages (« combien de… ») et classement d\'activité de l\'équipe (« qui a été le plus actif cette semaine ? », administrateurs). Tapez « aide » pour la liste. Après un comptage, « exporte-les » donne le fichier.'] },
    { version: '1.2', date: '18/12/2026', changements: ['L\'assistant fonctionne désormais avec le modèle Claude Haiku : beaucoup moins coûteux, un peu moins fin sur les demandes complexes (reformulez ou découpez la demande si besoin).'] },
    { version: '1.1', date: '18/12/2026', changements: ['L\'assistant sait exporter une liste d\'étudiants en fichier téléchargeable (Excel / CSV).'] },
    { version: '1.0', date: '18/12/2026', changements: ['Première version de l\'assistant IA.'] }]
},
{
  id: 'vie-scolaire', titre: 'Vie scolaire', public: 'Équipe pédagogique et vie scolaire', page: 'vie_scolaire.html',
  version: '1.14', date: '29/12/2026',
  resume: 'Tous les outils de suivi pédagogique et administratif, module par module.',
  sections: [
    { t: 'À quoi ça sert', p: ['La Vie scolaire regroupe les modules du suivi pédagogique, administratif et qualité. Les modules visibles dépendent de votre rôle Vie scolaire.'] },
    { t: 'Modules courants', l: [
      'Notes examens : saisie des notes par classe et matière (DSCG : UE 1 à 8, coefficients), statistiques et résultats.',
      'Délégués & PP : délégués de classe et professeurs principaux.',
      'Personnel encadrant : formateurs et équipe, avec un filtre par classe. Les classes et matières reprises des simulations apparaissent en orange.',
      'GED : documents des étudiants et de l\'école sur le Drive.',
      'Qualiopi : les 33 indicateurs, preuves datées et alertes d\'obsolescence.',
      'Salles & Simulations : salles, plans de classe, simulations d\'examens blancs (salles, surveillants, PDF).',
      'Tableaux de suivis Excel : tableaux personnels reliés au CRM.',
      'Suivi des mémoires, Frises chronologiques, Suivi des RDV, Inscriptions examens, Suivi des PC, Tickets maintenance, Formulaires.'] },
    { t: 'Simulations d\'examens : plan d\'une classe et étiquettes de table', l: [
      'Onglet « Plans de classe », bouton « Par classe, sur la semaine » : choisissez la classe pour voir la place de chaque étudiant à chaque demi-journée d\'écrit.',
      'Cliquez sur une place pour échanger ou déplacer l\'étudiant, ou faites-le glisser sur un plan. Le signe 🚫 le note absent sur la demi-journée ; « 🚫 Semaine » le retire de toute la semaine.',
      '« Appliquer à toute la semaine » reprend les places d\'une demi-journée sur les autres, quand la même salle est utilisée.',
      '« Étiquettes de toute la simulation » (papier TownStix A4-24) : choisissez « Par salle » (une feuille par salle, matin et après-midi, plusieurs au-delà de 24 étiquettes), « Par ordre alphabétique » (une étiquette par étudiant et par place) ou « Par jour, puis par salle ». La ligne « Jour » limite l\'impression à une seule journée. Les étiquettes portent la salle, la place, matin ou après-midi, le nom et la classe, sans date ni épreuve. Imprimez d\'abord la page de test sur papier ordinaire et comparez-la à une planche, puis les étiquettes à 100 %. La feuille de pose donne l\'ordre de collage, salle par salle.',
      'Si vous modifiez un plan après l\'impression, un message le signale : « Imprimer seulement les étiquettes modifiées » évite de tout refaire.'] },
    { t: 'Simulations d\'examens : surveillants et backup', l: [
      'Ouvrez Salles & Simulations › Simulations, puis l\'onglet « Vue globale » d\'une simulation.',
      '« Surveillants × jours » : l\'emploi du temps à la semaine de chaque surveillant. La liste déroulante permet de n\'en afficher (et exporter) qu\'un seul.',
      '« Semaine × surveillants » : les surveillants présents chaque jour, matin et après-midi, et les salles sans surveillant.',
      'Couleurs : dans le bandeau « Couleurs », choisissez une couleur par surveillant ou cliquez sur « Attribuer automatiquement ». « Reprendre d\'une autre simulation » recopie les couleurs des surveillants communs aux deux simulations. La couleur est reprise toute la semaine et dans les exports.',
      'Missions annexes : dans la Vue globale, ouvrez « Backup et missions annexes », choisissez la mission, la personne et le jour. « Personnaliser les missions et rôles » permet de les créer, renommer ou supprimer.',
      'Rôles : dans l\'onglet « Surveillants », colonne « Rôles », cliquez sur « + Rôle », choisissez le rôle (backup, responsable de session, accueil… ou rôle libre), puis les demi-journées.',
      'Backup : dans le cadre « Surveillants et personnes en backup », choisissez un surveillant libre dans une case, ou saisissez un nom puis le jour et la demi-journée. Possible aussi une fois la semaine terminée.',
      'Cliquez sur « Enregistrer » pour conserver les backups. Boutons Excel et PDF en haut à droite (PDF : une page par surveillant).'] },
    { t: 'Configuration avancée', l: ['Le bouton « Configuration avancée » ouvre les modules d\'administration : Planning équipes, Inscriptions, Mails, MMOK, Contrôle Charlemagne, Comparatif directeurs, Fiches de positionnement, Recruteurs & relances.'] },
    { t: 'Usages du quotidien', l: [
      'Après un examen blanc : saisissez les notes de la classe puis contrôlez les statistiques.',
      'Un souci matériel : ouvrez un ticket maintenance, suivez-le jusqu\'à la clôture.',
      'Audit qualité : dans Qualiopi, vérifiez les preuves en alerte d\'obsolescence et remplacez-les.'] }
  ],
  historique: [{ version: '1.14', date: '29/12/2026', changements: ['Simulations d\'examens : étiquettes sans date ni nom d\'épreuve.'] },{ version: '1.13', date: '29/12/2026', changements: ['Simulations d\'examens : impression des étiquettes d\'un seul jour.'] },{ version: '1.12', date: '29/12/2026', changements: ['Simulations d\'examens : étiquettes de toute la simulation, par salle ou par ordre alphabétique.'] },{ version: '1.11', date: '29/12/2026', changements: ['Simulations d\'examens : reprise des couleurs des surveillants d\'une autre simulation.'] },{ version: '1.10', date: '29/12/2026', changements: ['Simulations d\'examens : nom et prénom complets sur les plans de classe en PDF.'] },{ version: '1.9', date: '29/12/2026', changements: ['Simulations d\'examens : étiquettes mises à jour avec les plans, réimpression des seules étiquettes modifiées.'] },{ version: '1.8', date: '29/12/2026', changements: ['Simulations d\'examens : missions annexes par jour, avec une liste de missions personnalisable.'] },{ version: '1.7', date: '29/12/2026', changements: ['Simulations d\'examens : étiquettes de bureau (matin et après-midi) et feuille de pose.', 'Personnel encadrant : classes et matières reprises des épreuves des simulations.'] },{ version: '1.6', date: '29/12/2026', changements: ['Simulations d\'examens : plans par classe sur la semaine et étiquettes de table.'] },{ version: '1.5', date: '29/12/2026', changements: ['Simulations d\'examens : rôles des surveillants (backup et autres rôles) dans l\'onglet Surveillants.', 'Personnel encadrant : filtre par classe.', 'Nouvelle présentation des PDF des surveillants, aux couleurs choisies.'] },
    { version: '1.4', date: '29/12/2026', changements: ['Simulations d\'examens : couleur par surveillant, surveillances regroupées par surveillant dans « Semaine × surveillants ».'] },
    { version: '1.3', date: '29/12/2026', changements: ['Simulations d\'examens, vue globale : emplois du temps par surveillant, surveillants par jour, désignation de personnes en backup, exports Excel et PDF.'] },
    { version: '1.2', date: '18/12/2026', changements: ['Notes examens : l\'export « Excel mis en forme » est désormais un vrai fichier .xlsx, avec un 3e onglet « Répartition par UE » (candidats, moyenne, taux de réussite, et nombre et % d\'étudiants par tranche de notes), pour chaque UE ou pour l\'UE filtrée.'] },
    { version: '1.1', date: '18/12/2026', changements: ['Notes examens officiels : quand une UE est filtrée, répartition des notes par tranches (N<6, 6-8, 8-10, 10-12, 12-14, 14-16, ≥16) en nombre d\'étudiants et en pourcentage, mise à jour selon les filtres (année, classe).'] },
    { version: '1.0', date: '18/12/2026', changements: ['Première version. Modules d\'administration regroupés derrière « Configuration avancée ».'] }]
},
{
  id: 'historique', titre: 'Historique (journal d\'audit)', public: 'Administrateurs', page: 'historique.html',
  version: '1.1', date: '18/12/2026',
  resume: 'Qui a fait quoi, quand : traçabilité et rapports d\'activité.',
  sections: [
    { t: 'À quoi ça sert', p: ['Toutes les actions du CRM sont enregistrées : créations, modifications, suppressions, exports, envois, consultations sensibles, actions de l\'assistant IA.'] },
    { t: 'Ce que l\'on peut faire', l: [
      'Rechercher et filtrer par auteur, catégorie, cible, action et période (aujourd\'hui, 7 jours, 30 jours, ce mois).',
      'Onglets : Suppressions, Activité étudiants, Archivage (restaurer un élément supprimé), Rapport.',
      'Rapport d\'activité : choisir des utilisateurs, afficher une courbe par personne, la somme ou la moyenne, et la moyenne mensuelle.',
      'Exporter en CSV.'] },
    { t: 'Usages du quotidien', l: ['Retrouver qui a modifié une fiche, restaurer une suppression faite par erreur, préparer le bilan d\'activité hebdomadaire.'] }
  ],
  historique: [{ version: '1.1', date: '18/12/2026', changements: ['Page beaucoup plus fluide : affichage par lots de 150 lignes (la suite s\'ajoute en descendant), recherche après une courte pause de frappe, filtres instantanés, rafraîchissement automatique sans réaffichage si rien n\'a changé. L\'audit automatique de l\'espace recruteurs n\'écrit plus une ligne toutes les 5 minutes.'] },
    { version: '1.0', date: '18/12/2026', changements: ['Première version. Rapport filtrable par utilisateur, vues multi / somme / moyenne et moyenne mensuelle.'] }]
},
{
  id: 'pilotage', titre: 'Pilotage Workspace', public: 'Direction et administration système', page: 'pilotage.html',
  version: '1.0', date: '18/12/2026',
  resume: 'Comptes Google, groupes de classes, libellés de contacts et annuaire.',
  sections: [
    { t: 'À quoi ça sert', p: ['Pilotage Workspace relie le CRM à Google Workspace : groupes de classes, comptes, contacts partagés et annuaire.'] },
    { t: 'Ce que l\'on peut faire', l: [
      'Audit des groupes et préparation des groupes de classes (etu- / form-).',
      'Libellés Contacts (Gmail) : contacts de l\'équipe classés par libellé (classe, campus…), mis à jour chaque nuit à 2 h ; la date de la dernière mise à jour est affichée par compte.',
      'Drive : rapatriement des documents dans la GED.',
      'Comptes des sortis (étudiants et formateurs) : suspendre ou réactiver.',
      'Contacts Google : une fiche et un numéro par personne ; annuaire des téléphones.'] },
    { t: 'Usages du quotidien', l: ['À la rentrée : préparer les groupes de classes. Après des sorties : traiter les comptes des sortis. Un libellé paraît faux : vérifier la date de dernière mise à jour puis relancer la mise à jour.'] }
  ],
  historique: [{ version: '1.0', date: '18/12/2026', changements: ['Première version. Libellés nettoyés des contacts non justifiés, date de dernière mise à jour affichée, comptes des sortis regroupés ici.'] }]
},
{
  id: 'parametres', titre: 'Paramètres et droits', public: 'Compte direction', page: 'parametres.html',
  version: '1.0', date: '18/12/2026',
  resume: 'Accès de l\'équipe, droits par module et réglages de l\'assistant IA.',
  sections: [
    { t: 'À quoi ça sert', p: ['Les Paramètres sont réservés au compte de direction. Ils gèrent qui peut se connecter et ce que chacun peut voir ou modifier.'] },
    { t: 'Ce que l\'on peut faire', l: [
      'Accès de l\'équipe : rôles, fonctions, mails, révocation, changement de mot de passe, consultation des identifiants (tracée).',
      'Console des droits : pour chaque membre et chaque module ou sous-module, Écriture, Lecture, Aucun ou Par défaut (règles du rôle).',
      'Assistant IA : clé API, quotas mensuels par membre, consommation du mois.'] },
    { t: 'Pour l\'équipe', l: ['Si une rubrique a disparu de votre menu ou affiche « lecture seule », c\'est un réglage de droits : adressez-vous à m.mokhtari@hecg.fr.'] }
  ],
  historique: [{ version: '1.0', date: '18/12/2026', changements: ['Première version : console des droits par module, identifiants, réglages de l\'assistant IA.'] }]
},
{
  id: 'trophees', titre: 'Trophées et niveaux', public: 'Toute l\'équipe', page: 'trophees.html',
  version: '1.0', date: '18/12/2026',
  resume: 'Votre activité récompensée : trophées, niveaux et thèmes.',
  sections: [
    { t: 'À quoi ça sert', p: ['Chaque action utile dans le CRM (notes, relances, placements, tâches clôturées…) rapporte de l\'expérience. Les trophées ont 6 paliers par catégorie et les niveaux débloquent des thèmes d\'apparence.'] },
    { t: 'Ce que l\'on peut faire', l: ['Voir ses trophées, son arbre de compétences et ses actions, choisir un personnage, un emblème et un pseudo.'] }
  ],
  historique: [{ version: '1.0', date: '18/12/2026', changements: ['Première version.'] }]
},
{
 "id": "securite",
 "titre": "Sécurité et bonnes pratiques",
 "public": "Toute l'équipe",
 "page": "",
 "pdf": "guides_pdf/securite-crm-hecg.pdf",
 "version": "1.0",
 "date": "29/12/2026",
 "resume": "Ce que le CRM fait pour protéger les données, et les bons réflexes de chacun.",
 "sections": [
  {
   "t": "Ce qui a changé le 29 décembre 2026",
   "l": [
    "Ordinateur partagé : quand une autre personne se connecte, les données consultées par la précédente sont effacées de la mémoire du navigateur.",
    "Les textes saisis par des personnes extérieures ou par les étudiants (inscriptions aux événements, carnet de route, noms de fichiers du dossier, commentaires des questionnaires) s'affichent désormais comme du simple texte, sans pouvoir déclencher d'action sur votre écran.",
    "Même protection dans l'Historique, le journal des mails et l'aperçu des relances.",
    "Votre connexion n'est transmise qu'au serveur du CRM.",
    "L'application salon n'agit plus que sur sa propre page."
   ]
  },
  {
   "t": "Ce qui ne change pas",
   "p": [
    "Vos écrans, vos droits et vos habitudes restent les mêmes. Vous n'avez rien à installer."
   ]
  },
  {
   "t": "Les bons réflexes",
   "l": [
    "Cliquez sur « Déconnexion » en quittant un poste partagé.",
    "Choisissez un mot de passe long, différent de vos autres comptes, et ne le communiquez à personne, même par mail.",
    "N'envoyez pas de liste d'étudiants hors de l'école ; supprimez les exports Excel dont vous n'avez plus besoin.",
    "Avant d'ouvrir un lien ou une pièce jointe reçus par mail, vérifiez l'expéditeur.",
    "Un comportement étrange, un mail douteux, un poste perdu : prévenez tout de suite m.mokhtari@hecg.fr."
   ]
  }
 ],
 "historique": [
  {
   "version": "1.0",
   "date": "29/12/2026",
   "changements": [
    "Première version : protections ajoutées le 29/12/2026 et bons réflexes."
   ]
  }
 ]
}
];
