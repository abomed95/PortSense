const fs = require('fs');
const D = require('docx');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, AlignmentType,
  LevelFormat, HeadingLevel, BorderStyle, Footer, Header, PageNumber, PageBreak, TableLayoutType } = D;

const SEA = '0B5D6B', ACC = 'FF6A2B', INK = '0C1C1F', MUTE = '4D6366', TINT = 'EEF6F5', LINE = 'CFE0DE';
const OUT = require('path').join(__dirname, '..', 'documents') + '/';
const W = 9638; // A4 largeur utile avec marges de 2 cm (11906 - 2*1134)

const styles = {
  default: { document: { run: { font: 'Arial', size: 22, color: INK }, paragraph: { spacing: { after: 120, line: 290 } } } },
  paragraphStyles: [
    { id: 'Title', name: 'Title', basedOn: 'Normal', run: { font: 'Arial', size: 52, bold: true, color: SEA }, paragraph: { spacing: { before: 0, after: 120 }, keepNext: true } },
    { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: 'Arial', size: 30, bold: true, color: SEA }, paragraph: { spacing: { before: 320, after: 120 }, keepNext: true, outlineLevel: 0 } },
    { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: 'Arial', size: 24, bold: true, color: INK }, paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, outlineLevel: 1 } },
  ]
};
const numbering = { config: [
  { reference: 'b', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 260 } } } }] },
  { reference: 'n', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 300 } } } }] },
]};

// texte enrichi : **gras**, [[à compléter]] surligné
function runs(t, base = {}) {
  const out = [];
  t.split(/(\*\*[^*]+\*\*|\[\[[^\]]+\]\])/).forEach(s => {
    if (!s) return;
    if (s.startsWith('**')) out.push(new TextRun({ text: s.slice(2, -2), bold: true, ...base }));
    else if (s.startsWith('[[')) out.push(new TextRun({ text: '[' + s.slice(2, -2) + ']', highlight: 'yellow', ...base }));
    else out.push(new TextRun({ text: s, ...base }));
  });
  return out;
}
const P = (t, o = {}) => new Paragraph({ children: runs(t, o.run || {}), alignment: o.align, spacing: o.spacing, keepNext: o.keepNext });
const H1 = t => (restart(), new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] }));
const H2 = t => (restart(), new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] }));
const B = t => new Paragraph({ numbering: { reference: 'b', level: 0 }, children: runs(t), spacing: { after: 60 } });
let INST=1;const restart=()=>INST++;
const N = (t, ref = 'n') => new Paragraph({ numbering: { reference: ref, level: 0, instance: INST }, children: runs(t), spacing: { after: 60 } });
const Small = t => new Paragraph({ children: runs(t, { size: 18, color: MUTE }), spacing: { after: 80 } });
const Break = () => new Paragraph({ children: [new PageBreak()] });
const Rule = () => new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 4 } }, spacing: { after: 160 } });

function table(rows, widths, opt = {}) {
  const tw = widths.reduce((a, b) => a + b, 0);
  const brd = { style: BorderStyle.SINGLE, size: 4, color: LINE };
  return new Table({
    width: { size: tw, type: WidthType.DXA }, columnWidths: widths, layout: TableLayoutType.FIXED,
    rows: rows.map((r, i) => new TableRow({
      tableHeader: i === 0 && !opt.noHead, cantSplit: true,
      children: r.map((c, j) => {
        const head = i === 0 && !opt.noHead, keyCol = opt.keyCol && j === 0;
        return new TableCell({
          width: { size: widths[j], type: WidthType.DXA },
          shading: head ? { type: ShadingType.CLEAR, fill: SEA, color: 'auto' } : keyCol ? { type: ShadingType.CLEAR, fill: TINT, color: 'auto' } : undefined,
          margins: { top: 80, bottom: 80, left: 110, right: 110 },
          borders: { top: brd, bottom: brd, left: brd, right: brd },
          children: String(c).split('\n').map(line => new Paragraph({ spacing: { after: 40 }, alignment: opt.right && opt.right.includes(j) && !head ? AlignmentType.RIGHT : AlignmentType.LEFT,
            children: runs(line, head ? { bold: true, color: 'FFFFFF', size: 20 } : { size: 20, bold: keyCol || undefined }) }))
        });
      })
    }))
  });
}
// encadré coloré (tableau 1 cellule)
function box(paras, fill = TINT) {
  const brd = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [new TableRow({ children: [new TableCell({
    width: { size: W, type: WidthType.DXA }, shading: { type: ShadingType.CLEAR, fill, color: 'auto' }, margins: { top: 160, bottom: 120, left: 220, right: 220 },
    borders: { top: brd, bottom: brd, left: brd, right: brd }, children: paras })] })] });
}
const sp = () => new Paragraph({ spacing: { after: 60 }, children: [] });

function doc(title, children, headerText) {
  return new Document({
    title, creator: 'AMD Digital', styles, numbering,
    sections: [{
      properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } } },
      headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: headerText, size: 16, color: MUTE })] })] }) },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: 'AMD Digital · Djibouti · page ', size: 16, color: MUTE }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTE })] })] }) },
      children
    }]
  });
}
const save = async (d, f) => { fs.writeFileSync(OUT + f, await Packer.toBuffer(d)); console.log('ok', f); };

/* ======================= 1. PROFIL D'ENTREPRISE ======================= */
const profil = [
  new Paragraph({ style: 'Title', children: [new TextRun('AMD Digital')] }),
  P('Services numériques et intelligence artificielle appliquée, Djibouti', { run: { size: 28, color: MUTE } }),
  P('Profil d\'entreprise, décembre 2026', { run: { size: 20, color: MUTE } }),
  Rule(),
  box([
    P('**En bref.** AMD Digital conçoit des logiciels et des solutions d\'intelligence artificielle adaptés au contexte de Djibouti et de la Corne de l\'Afrique : logistique et opérations portuaires, assistants conversationnels en langues locales, tableaux de bord et automatisation. Nous travaillons sur place, avec les équipes du client, et nous livrons des outils mesurables.'),
  ]),
  H1('Fiche d\'identité'),
  table([
    ['Raison sociale', 'AMD Digital'],
    ['Forme juridique', '[[à compléter : SARL, EURL, entreprise individuelle…]]'],
    ['Siège', '[[adresse complète]], Djibouti'],
    ['Registre de commerce / ODEPIC', '[[numéro]]'],
    ['Numéro d\'identification fiscale', '[[NIF]]'],
    ['Patente', '[[numéro et année 2026]]'],
    ['Date de création', '[[date]]'],
    ['Dirigeant', '[[Prénom Nom]], fondateur, ingénieur en intelligence artificielle'],
    ['Téléphone', '[[+253 …]]'],
    ['E-mail', '[[adresse professionnelle]]'],
    ['Site web', '[[site, si existant]]'],
    ['Langues de travail', 'Français, anglais, arabe, somali'],
  ], [3000, 6638], { noHead: true, keyCol: true }),
  H1('Ce que nous faisons'),
  table([
    ['Domaine', 'Exemples de réalisations possibles'],
    ['Intelligence artificielle appliquée', 'Prévision (arrivées de navires, volumes, saturation), optimisation (planification, affectation de ressources), vision par ordinateur (lecture de numéros, contrôle visuel), traitement du langage en français, arabe, somali et afar'],
    ['Développement logiciel', 'Applications web et mobiles, API, intégration avec les systèmes existants (ERP, TOS, bases de données)'],
    ['Données et pilotage', 'Tableaux de bord de direction, indicateurs opérationnels, nettoyage et structuration de données'],
    ['Assistants conversationnels', 'Assistants clients et internes reliés à une base documentaire, disponibles sur le web ou sur WhatsApp'],
    ['Formation', 'Formation des équipes à l\'usage des outils, à la culture des données et à l\'intelligence artificielle'],
  ], [3000, 6638]),
  H1('Notre offre pour le secteur portuaire : PortSense'),
  P('PortSense est un copilote d\'intelligence artificielle pour terminal à conteneurs, développé par AMD Digital. Il est modulaire : chaque module se déploie seul, et le client choisit par où commencer.'),
  B('**Arrivées des navires** : heure d\'arrivée prédite à partir des signaux AIS, de la météo et de l\'historique de chaque ligne.'),
  B('**Postes à quai** : planification optimisée qui réduit l\'attente en rade.'),
  B('**Gate** : contrôle automatique des numéros de conteneurs (norme ISO 6346) et correction des erreurs de lecture.'),
  B('**Parc** : prévision de saturation à 14 jours et scénarios.'),
  B('**Assistant clients** : réponses en quatre langues aux transitaires et transporteurs.'),
  P('Un prototype fonctionnel est disponible en démonstration.'),
  H1('Notre méthode'),
  table([
    ['Étape', 'Durée indicative', 'Résultat'],
    ['1. Diagnostic', '2 semaines', 'Données disponibles, irritants prioritaires, indicateurs de référence'],
    ['2. Pilote', '90 jours', 'Un ou deux modules en conditions réelles, gains mesurés'],
    ['3. Déploiement', '3 à 6 mois', 'Mise en production, intégration, formation'],
    ['4. Accompagnement', 'Continu', 'Maintenance, amélioration des modèles, support local'],
  ], [2400, 2000, 5238]),
  H1('Pourquoi AMD Digital'),
  B('**Proximité** : une équipe basée à Djibouti, disponible sur site, qui connaît le contexte local et les langues des utilisateurs.'),
  B('**Double compétence** : ingénierie en intelligence artificielle et pédagogie. Le fondateur est aussi enseignant de mathématiques, ce qui facilite la formation et l\'adoption par les équipes.'),
  B('**Maîtrise des données** : hébergement possible dans les locaux du client, accès en lecture seule, accord de confidentialité systématique.'),
  B('**Résultats mesurés** : chaque projet démarre par des indicateurs de référence et se juge sur des gains chiffrés.'),
  B('**Coûts adaptés** : des pilotes courts et ciblés avant tout engagement important.'),
  H1('Moyens techniques'),
  P('Python, PyTorch, LightGBM, OR-Tools (optimisation), PostgreSQL, Docker. Grands modèles de langage pour les assistants. Déploiement sur serveur du client ou dans le cloud de son choix.'),
  H1('Références et équipe'),
  P('[[Lister ici uniquement des projets réels : client, année, ce qui a été livré. Si aucun projet client n\'est encore livré, indiquer les prototypes réalisés : PortSense, prototypes en langues locales, assistants conversationnels.]]'),
  P('[[Équipe : fondateur, collaborateurs, partenaires techniques éventuels, avec leurs compétences clés.]]'),
  sp(),
  box([P('**Contact** : [[Prénom Nom]], fondateur · [[téléphone]] · [[e-mail]]')], 'FFF1EA'),
];

/* ======================= 2. PROPOSITION ======================= */
const prop = [
  new Paragraph({ style: 'Title', children: [new TextRun('PortSense pour le terminal')] }),
  P('Proposition de projet pilote : intelligence artificielle au service des opérations', { run: { size: 28, color: MUTE } }),
  table([
    ['À l\'attention de', 'Direction des Achats et Direction des Opérations, SGTD'],
    ['Émise par', 'AMD Digital, [[Prénom Nom]], fondateur'],
    ['Date', '9 décembre 2026, SGTD Suppliers\' Day'],
    ['Référence', 'AMD-SGTD-2026-01'],
    ['Validité', '90 jours'],
    ['Statut', 'Document confidentiel. Proposition indicative, à affiner après le diagnostic.'],
  ], [2600, 7038], { noHead: true, keyCol: true }),
  H1('1. Résumé'),
  box([
    P('Nous proposons un **pilote de 90 jours**, sur un ou deux modules choisis par le terminal, pour mesurer sur ses propres données ce que l\'intelligence artificielle apporte à ses opérations. Le pilote est précédé d\'un **diagnostic de 2 semaines** et se juge sur des **indicateurs chiffrés fixés ensemble au départ**.'),
    P('Modules recommandés pour commencer : **la prédiction des arrivées de navires** et **le contrôle des numéros de conteneurs au gate**. Ils demandent peu d\'intégration, s\'appuient sur des données déjà produites et donnent des résultats visibles rapidement.'),
  ]),
  H1('2. Enjeux à confirmer avec vos équipes'),
  P('Les points ci-dessous sont fréquents dans les terminaux à conteneurs. Ce sont des hypothèses : le diagnostic servira à vérifier lesquelles s\'appliquent au terminal et à les chiffrer.'),
  B('**Arrivées imprécises** : les heures d\'arrivée annoncées par les agents s\'écartent souvent de plusieurs heures de la réalité, ce qui désorganise le plan de quai, les équipes et les portiques.'),
  B('**Attente en rade** : chaque heure d\'attente d\'un navire coûte à l\'armateur et pèse sur l\'image du terminal.'),
  B('**Erreurs de saisie au gate** : une erreur de lecture du numéro de conteneur ralentit le camion et crée des incohérences dans le système.'),
  B('**Saturation du parc** : les conteneurs à long séjour, notamment ceux en transit vers l\'Éthiopie, réduisent la capacité et multiplient les remaniements.'),
  B('**Demandes clients répétitives** : les transitaires et transporteurs appellent pour connaître le statut d\'un conteneur ou l\'arrivée d\'un navire.'),
  H1('3. La solution PortSense'),
  table([
    ['Module', 'Ce que fait l\'IA', 'Indicateur de succès'],
    ['Arrivées navires', 'Prédit l\'heure d\'arrivée à partir des signaux AIS, de la météo et de l\'historique, et explique chaque écart', 'Erreur moyenne de prédiction (heures), comparée aux ETA annoncées'],
    ['Postes à quai', 'Propose un plan de quai optimisé à partir des arrivées prédites', 'Heures d\'attente en rade, taux d\'occupation du quai'],
    ['Gate', 'Vérifie le chiffre de contrôle ISO 6346, détecte et corrige les erreurs de lecture', 'Taux d\'erreurs détectées, temps de passage par camion'],
    ['Parc', 'Prévoit l\'occupation à 14 jours et simule des scénarios', 'Précision de la prévision, nombre de remaniements'],
    ['Assistant clients', 'Répond en français, anglais, arabe et somali à partir des données du terminal', 'Part des demandes traitées sans intervention humaine'],
  ], [2000, 4400, 3238]),
  P('Démonstration interactive disponible : le prototype PortSense montre chacun de ces modules avec des données simulées.'),
  H1('4. Démarche et calendrier'),
  table([
    ['Phase', 'Durée', 'Contenu', 'Livrables'],
    ['0. Cadrage', '1 semaine', 'Réunion de lancement, accord de confidentialité, choix des modules', 'Note de cadrage'],
    ['1. Diagnostic', '2 semaines', 'Analyse des données disponibles, mesure de la situation de référence', 'Rapport de diagnostic et indicateurs de référence'],
    ['2. Pilote', '90 jours', 'Développement, tests en parallèle des outils actuels, ajustements', 'Modules opérationnels, tableau de bord, formation des utilisateurs'],
    ['3. Bilan', '1 semaine', 'Mesure des gains, recommandations', 'Rapport de résultats, proposition de déploiement'],
  ], [1700, 1300, 3800, 2838]),
  P('Pendant le pilote, PortSense fonctionne **en parallèle** des outils actuels : aucune décision opérationnelle ne dépend de lui tant que ses résultats ne sont pas validés par vos équipes.'),
  H1('5. Données et sécurité'),
  H2('Données nécessaires (indicatif)'),
  B('Historique des escales : heures annoncées et heures réelles d\'arrivée, d\'accostage et de départ (12 à 24 mois si possible).'),
  B('Signaux AIS : fournis par un prestataire spécialisé ou un récepteur local.'),
  B('Transactions du gate et images des caméras, si elles sont disponibles.'),
  B('Extraits du système d\'exploitation du terminal : mouvements et séjours des conteneurs.'),
  H2('Engagements'),
  B('Accord de confidentialité signé avant tout échange de données.'),
  B('Accès en lecture seule, sans modification des systèmes existants.'),
  B('Hébergement dans les locaux du terminal ou dans l\'environnement de son choix.'),
  B('Données utilisées uniquement pour le projet, restituées ou détruites à la fin.'),
  H1('6. Organisation'),
  table([
    ['Rôle', 'AMD Digital', 'Terminal'],
    ['Pilotage', 'Chef de projet, interlocuteur unique', 'Référent opérations'],
    ['Technique', 'Ingénieur IA, développeur', 'Référent informatique pour l\'accès aux données'],
    ['Utilisateurs', 'Formation et support sur site', '2 à 4 utilisateurs clés (planification, gate, service client)'],
    ['Comité', 'Point d\'avancement toutes les 2 semaines', 'Validation des étapes'],
  ], [2000, 3819, 3819]),
  H1('7. Conditions financières indicatives'),
  P('Montants hors taxes, en francs Djibouti, **à confirmer après le diagnostic** selon le périmètre retenu.'),
  table([
    ['Phase', 'Montant indicatif', 'Modalités'],
    ['Cadrage et diagnostic', '[[à fixer, par ex. offert ou 500 000 DJF]]', 'À la remise du rapport de diagnostic'],
    ['Pilote 90 jours (1 ou 2 modules)', '[[à fixer, par ex. 3 500 000 à 5 000 000 DJF]]', '40 % au lancement, 60 % au bilan'],
    ['Déploiement', 'Sur devis après le bilan', 'Selon le nombre de modules et l\'intégration'],
    ['Maintenance et support', '[[à fixer, par ex. forfait mensuel]]', 'Contrat annuel, renouvelable'],
  ], [3200, 3400, 3038]),
  P('**Option partage des gains** : une partie du prix du déploiement peut être liée aux gains mesurés pendant le pilote. AMD Digital assume ainsi une part du risque.'),
  H1('8. Pourquoi AMD Digital'),
  B('Une entreprise djiboutienne, présente sur site, qui parle les langues des équipes et des clients.'),
  B('Une compétence en ingénierie de l\'intelligence artificielle et en formation des équipes.'),
  B('Une démarche progressive : on mesure avant d\'investir.'),
  B('Un prototype déjà fonctionnel, présentable dès aujourd\'hui.'),
  H1('9. Prochaines étapes proposées'),
  N('Réunion de cadrage d\'une heure avec les Opérations et l\'Informatique, sous 15 jours.'),
  N('Signature d\'un accord de confidentialité.'),
  N('Transmission d\'un échantillon de données (par exemple 3 mois d\'escales) pour un premier test.'),
  N('Proposition définitive, chiffrée sur le périmètre retenu.'),
  box([P('**Contact** : [[Prénom Nom]], fondateur d\'AMD Digital · [[téléphone]] · [[e-mail]]')], 'FFF1EA'),
];

/* ======================= 3. FICHE A4 ======================= */
const fiche = [
  new Paragraph({ style: 'Title', children: [new TextRun('PortSense')] }),
  P('Le copilote d\'intelligence artificielle pour terminal à conteneurs, conçu à Djibouti par AMD Digital', { run: { size: 26, color: MUTE } }),
  new Paragraph({ spacing: { before: 120, after: 60, line: 240, lineRule: D.LineRuleType.AUTO }, children: [new D.ImageRun({ type: 'png', data: fs.readFileSync(__dirname + '/img/map.png'), transformation: { width: 642, height: 238 } })] }),
  Small('Vue d\'ensemble du prototype PortSense : rade, quai, parc et gate sur un seul écran (données simulées).'),
  table([
    ['Module', 'Ce qu\'il apporte'],
    ['Arrivées navires', 'L\'heure d\'arrivée prédite, et non déclarée, avec l\'explication de chaque écart'],
    ['Postes à quai', 'Un plan de quai optimisé qui réduit l\'attente en rade'],
    ['Gate', 'Contrôle ISO 6346 automatique, correction des erreurs de lecture, aucun camion bloqué'],
    ['Parc', 'Saturation prévue 14 jours à l\'avance, scénarios'],
    ['Assistant clients', 'Réponses en français, anglais, arabe et somali, sur le web ou WhatsApp'],
  ], [2600, 7038]),
  H1('Commencer petit, mesurer, puis déployer'),
  table([
    ['2 semaines', '90 jours', 'Ensuite'],
    ['**Diagnostic**\nvos données, vos indicateurs de référence', '**Pilote**\n1 ou 2 modules en parallèle de vos outils, gains mesurés', '**Déploiement**\nintégration, formation, support local'],
  ], [3212, 3213, 3213]),
  H1('Vos données restent chez vous'),
  P('Accord de confidentialité, accès en lecture seule, hébergement dans vos locaux possible.'),
  H1('Pourquoi AMD Digital'),
  B('Équipe djiboutienne présente sur site, quatre langues de travail.'),
  B('Ingénierie en intelligence artificielle et formation des équipes.'),
  B('Un prototype fonctionnel, à voir en démonstration.'),
  sp(),
  box([P('**Contact** : [[Prénom Nom]], fondateur · [[téléphone]] · [[e-mail]]', { run: { size: 24 } })], 'FFF1EA'),
];

/* ======================= 4. GUIDE DE LA JOURNÉE ======================= */
const guide = [
  new Paragraph({ style: 'Title', children: [new TextRun('Guide du Suppliers\' Day')] }),
  P('Stratégie, discours et checklist pour le mercredi 9 décembre 2026, Djibouti Palace Kempinski, 8 h 00', { run: { size: 26, color: MUTE } }),
  P('Document interne, à ne pas remettre à la SGTD.', { run: { size: 20, color: 'C62828', bold: true } }),
  Rule(),
  H1('1. Le bon objectif pour la journée'),
  box([
    P('**On ne signe pas un contrat le jour d\'un Suppliers\' Day.** Les achats d\'une société comme la SGTD passent par une procédure : inscription fournisseur, consultation ou appel d\'offres, validation interne. L\'objectif réaliste et gagnant de la journée est triple :'),
    N('**Être inscrit** sur la plateforme fournisseurs, dans les bonnes catégories (informatique, logiciels, services numériques, conseil).', 'n'),
    N('**Obtenir un rendez-vous** de cadrage avec un responsable des Opérations ou de l\'Informatique, avec une date.', 'n'),
    N('**Laisser une impression concrète** : une démonstration qui marche et une proposition de pilote à faible risque.', 'n'),
  ], 'FFF1EA'),
  H1('2. À faire avant le 9 décembre'),
  H2('Mardi 8 décembre au plus tard'),
  B('**Retirer le badge** : immeuble Dar Al Karam, rue de Marseille, 2e étage, de 8 h 00 à 16 h 30. C\'est le dernier jour ouvré avant l\'événement.'),
  B('Scanner en PDF : **patente 2026**, **attestation ODEPIC ou registre de commerce**, **attestation générale**, **profil d\'entreprise** (fichier fourni, à compléter). Nommer les fichiers clairement, par exemple AMD_Digital_Patente_2026.pdf.'),
  B('Compléter tous les champs surlignés en jaune dans le profil, la proposition et la fiche. **Ne rien inventer** : si une référence n\'existe pas, la retirer.'),
  B('Fixer les prix dans la proposition (section 7), ou les retirer et annoncer « sur devis après diagnostic ».'),
  B('Imprimer : 15 fiches A4 PortSense, 3 propositions complètes, 3 profils d\'entreprise. Prévoir des cartes de visite.'),
  H2('Le matériel'),
  B('Ordinateur portable chargé, avec chargeur et rallonge.'),
  B('Le prototype ouvert **hors connexion** (fichier PortSense.html sur le bureau) et aussi en ligne, au cas où.'),
  B('Clé USB contenant les PDF, et partage de connexion du téléphone prêt.'),
  B('Répéter la démonstration 3 fois en entier, chronomètre en main.'),
  H1('3. Le discours'),
  H2('En 30 secondes (à la rencontre)'),
  box([P('« Bonjour, [[Prénom Nom]], fondateur d\'AMD Digital, une entreprise djiboutienne spécialisée en intelligence artificielle. Nous avons développé PortSense, un copilote pour terminal à conteneurs : il prédit l\'heure réelle d\'arrivée des navires, optimise le plan de quai et vérifie automatiquement les numéros de conteneurs au gate. Je peux vous le montrer en deux minutes sur mon ordinateur ? »')]),
  H2('En 2 minutes (si l\'interlocuteur est intéressé)'),
  N('**Le problème** : « Les heures d\'arrivée annoncées s\'écartent souvent de plusieurs heures. Cela désorganise le quai, les équipes et les portiques. »'),
  N('**La solution** : montrer l\'onglet Arrivées navires, puis l\'explication d\'un écart.'),
  N('**La preuve** : onglet Postes à quai, basculer entre le plan classique et le plan optimisé.'),
  N('**La démarche** : « Nous ne demandons pas de grand projet : un diagnostic de 2 semaines puis un pilote de 90 jours, jugé sur vos chiffres. »'),
  N('**La demande** : « Qui serait la bonne personne aux Opérations pour une réunion d\'une heure dans les 15 jours ? »'),
  H2('La démonstration en 5 minutes'),
  table([
    ['Ordre', 'Onglet', 'Ce qu\'il faut montrer et dire'],
    ['1', 'Vue d\'ensemble', 'Tout le terminal sur un écran. Pointer les alertes.'],
    ['2', 'Arrivées navires', 'Cliquer sur un navire en rouge : « voici pourquoi il arrivera 4 heures plus tard que prévu ». Cliquer sur « Simuler un nouveau signal AIS ».'],
    ['3', 'Postes à quai', 'Passer du plan optimisé au plan classique, et montrer l\'écart d\'attente. Bouger la productivité.'],
    ['4', 'Gate', 'Cliquer sur les 3 cas d\'essai. Insister : « aucun camion bloqué ».'],
    ['5', 'Parc', 'Monter le curseur des escales : le seuil de 85 % est franchi, l\'alerte arrive 10 jours avant.'],
    ['6', 'Assistant', 'Passer en arabe ou en somali. C\'est souvent le moment qui marque.'],
    ['7', 'Gains estimés', 'Laisser l\'interlocuteur modifier lui-même une hypothèse.'],
  ], [900, 2000, 6738]),
  P('Toujours dire clairement : « **Ce sont des données simulées. Le pilote sert à mesurer les vrais gains sur vos données.** » Cette honnêteté inspire confiance.'),
  H1('4. Questions à poser à la SGTD'),
  B('Quels sont vos trois principaux irritants opérationnels aujourd\'hui ?'),
  B('Comment sont planifiés les postes à quai, et avec quelles informations d\'arrivée ?'),
  B('Quel système d\'exploitation du terminal utilisez-vous, et peut-on en extraire des données ?'),
  B('Le gate est-il déjà équipé de caméras de lecture des numéros ?'),
  B('Avez-vous des projets de digitalisation prévus pour 2027 ? Quel est le calendrier des consultations ?'),
  B('Qui décide de ce type de projet : Opérations, Informatique, Direction générale ?'),
  B('Quelles catégories d\'achat choisir sur la plateforme pour recevoir les consultations informatiques ?'),
  H1('5. Objections fréquentes et réponses'),
  table([
    ['Objection', 'Réponse'],
    ['« Nous avons déjà un système. »', 'PortSense ne le remplace pas : il s\'y branche en lecture seule et ajoute la prédiction. Le pilote tourne en parallèle.'],
    ['« Vous êtes une petite structure. »', 'C\'est pour cela que nous proposons un pilote court et mesuré. Vous jugez sur résultats, avec un risque limité. Et nous sommes à 15 minutes du terminal.'],
    ['« Nos données sont confidentielles. »', 'Accord de confidentialité avant tout échange, hébergement dans vos locaux possible, accès en lecture seule.'],
    ['« L\'IA, c\'est cher. »', 'Le pilote coûte une fraction du gain potentiel, et l\'option de partage des gains lie notre rémunération aux résultats.'],
    ['« Quelles sont vos références ? »', 'Répondre honnêtement. Présenter le prototype comme la preuve de compétence et proposer le diagnostic comme test.'],
    ['« Envoyez-nous une offre. »', 'Oui, et demander dans la foulée le nom et l\'e-mail du destinataire, ainsi qu\'une date pour en discuter.'],
  ], [3200, 6438]),
  H1('6. Les erreurs à éviter'),
  B('Promettre des chiffres de gains précis : tout est à mesurer pendant le pilote.'),
  B('Utiliser le logo ou la charte de la SGTD dans vos documents sans autorisation.'),
  B('Laisser croire que les données de la démonstration sont réelles.'),
  B('Parler technique trop tôt : commencer par le problème opérationnel, pas par l\'algorithme.'),
  B('Repartir sans nom, sans carte de visite et sans date de rendez-vous.'),
  H1('7. Après l\'événement'),
  H2('Jeudi 10 décembre : e-mail de remerciement'),
  box([
    P('**Objet** : Suite au SGTD Suppliers\' Day : PortSense, pilote IA pour le terminal'),
    P('Madame, Monsieur [[Nom]],'),
    P('Merci pour notre échange d\'hier lors du Suppliers\' Day. Comme convenu, vous trouverez ci-joint notre proposition de pilote PortSense ainsi que le profil d\'AMD Digital.'),
    P('Nous proposons de commencer par un diagnostic de deux semaines sur [[le module évoqué, par ex. la prédiction des arrivées de navires]], pour mesurer les gains sur vos propres données, en toute confidentialité.'),
    P('Seriez-vous disponible pour une réunion d\'une heure la semaine du [[date]] ? Je m\'adapte à votre agenda.'),
    P('Bien cordialement,'),
    P('[[Prénom Nom]], fondateur, AMD Digital, [[téléphone]]'),
  ]),
  H2('Jeudi 17 décembre : relance'),
  P('Si pas de réponse, appel téléphonique court, puis un e-mail de deux lignes avec la fiche PortSense en pièce jointe.'),
  H2('Suivi'),
  P('Tenir un tableau simple : nom, fonction, intérêt exprimé, prochaine action, date. Vérifier chaque semaine la plateforme fournisseurs pour les consultations publiées.'),
];

(async () => {
  await save(doc('AMD Digital, profil d\'entreprise', profil, 'AMD Digital · Profil d\'entreprise'), '01_Profil_entreprise_AMD_Digital.docx');
  await save(doc('PortSense, proposition de pilote', prop, 'Proposition AMD-SGTD-2026-01 · Confidentiel'), '02_Proposition_pilote_PortSense.docx');
  await save(doc('PortSense, fiche de présentation', fiche, 'PortSense · AMD Digital'), '03_Fiche_PortSense_A4.docx');
  await save(doc('Guide du Suppliers\' Day', guide, 'Document interne · AMD Digital'), '05_Guide_de_la_journee_INTERNE.docx');
})();
