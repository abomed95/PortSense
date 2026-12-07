const pptxgen = require('pptxgenjs');
// Application optionnelle des couleurs du thème (sinon : palette Office par défaut pour les couleurs de thème)
let applyTheme = async () => console.warn('apply_theme.js absent : thème non appliqué');
try { ({ applyTheme } = require(process.env.APPLY_THEME || './apply_theme.js')); } catch (e) {}
const IMG = __dirname + '/img/';
const OUT = require('path').join(__dirname, '..', 'documents', '04_Presentation_PortSense.pptx');

const THEME = { name: 'PortSense', headFontFace: 'Arial', bodyFontFace: 'Arial',
  colors: { dk1: '0C1C1F', lt1: 'FFFFFF', dk2: '073F49', lt2: 'EEF6F5', accent1: '0B5D6B', accent2: 'FF6A2B', accent3: '11815A', accent4: 'E39A1C', accent5: 'C62828', accent6: '4D6366', hlink: '0B5D6B', folHlink: '4D6366' } };

const pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = 'PortSense, copilote IA pour terminal à conteneurs';
pres.author = 'AMD Digital';
const C = pres.SchemeColor;

pres.defineSlideMaster({ title: 'DARK', background: { color: C.text2 },
  objects: [{ placeholder: { options: { name: 'title', type: 'title', x: 0.6, y: 1.5, w: 8.8, h: 1.3, fontSize: 40, bold: true, color: C.background1, valign: 'bottom', align: 'left', margin: 0 }, text: '' } },
            { placeholder: { options: { name: 'body', type: 'body', x: 0.6, y: 2.95, w: 8.8, h: 1.2, fontSize: 18, color: C.background2, valign: 'top', align: 'left', margin: 0 }, text: '' } },
            { text: { text: 'AMD Digital · Djibouti', options: { x: 0.6, y: 5.0, w: 5, h: 0.3, fontSize: 11, color: C.background2, margin: 0 } } }] });
pres.defineSlideMaster({ title: 'CONTENT', background: { color: C.background1 },
  objects: [{ placeholder: { options: { name: 'title', type: 'title', x: 0.5, y: 0.3, w: 9, h: 0.75, fontSize: 24, bold: true, color: C.accent1, valign: 'top', align: 'left', margin: 0 }, text: '' } },
            { text: { text: 'PortSense · AMD Digital', options: { x: 0.5, y: 5.25, w: 5, h: 0.25, fontSize: 10, color: C.accent6, margin: 0 } } }],
  slideNumber: { x: 9.0, y: 5.25, w: 0.5, h: 0.25, fontSize: 10, color: C.accent6, align: 'right' } });

const T = (s, text, o) => s.addText(text, { isTextBox: true, margin: 0, ...o });
const card = (s, x, y, w, h, fill) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.12, fill: { color: fill || C.background2 }, line: { type: 'none' } });
const dot = (s, x, y, n, fill) => { s.addShape(pres.shapes.OVAL, { x, y, w: 0.42, h: 0.42, fill: { color: fill || C.accent2 }, line: { type: 'none' } }); T(s, String(n), { x, y, w: 0.42, h: 0.42, align: 'center', valign: 'middle', fontSize: 14, bold: true, color: C.background1 }); };

// 1. Titre
pres.addSection({ title: 'Ouverture' });
let s = pres.addSlide({ masterName: 'DARK', sectionTitle: 'Ouverture' });
s.addText('PortSense', { placeholder: 'title' });
s.addText('Le copilote d\'intelligence artificielle pour terminal à conteneurs, conçu à Djibouti', { placeholder: 'body' });
s.addNotes('Se présenter en 20 secondes : fondateur d\'AMD Digital, ingénieur en IA, basé à Djibouti. Annoncer : 5 minutes, une démonstration en direct, une proposition simple.');

// 2. Constat
s = pres.addSlide({ masterName: 'CONTENT', sectionTitle: 'Ouverture' });
s.addText('Quatre irritants qui coûtent des heures chaque jour', { placeholder: 'title' });
[['Arrivées imprécises', 'Les ETA annoncées s\'écartent souvent de plusieurs heures de la réalité.'],
 ['Attente en rade', 'Un plan de quai bâti sur des ETA fausses fait attendre les navires.'],
 ['Erreurs au gate', 'Un numéro de conteneur mal lu ralentit le camion et pollue le système.'],
 ['Parc saturé', 'Les longs séjours, dont le transit Éthiopie, multiplient les remaniements.']]
.forEach(([h, t], i) => { const x = 0.5 + (i % 2) * 4.6, y = 1.3 + Math.floor(i / 2) * 1.85; card(s, x, y, 4.4, 1.65);
  dot(s, x + 0.25, y + 0.28, i + 1); T(s, h, { x: x + 0.85, y: y + 0.25, w: 3.3, h: 0.45, fontSize: 18, bold: true, color: C.text1 });
  T(s, t, { x: x + 0.85, y: y + 0.72, w: 3.3, h: 0.8, fontSize: 14, color: C.text1, valign: 'top' }); });
T(s, 'Hypothèses fréquentes dans les terminaux, à vérifier avec vos équipes.', { x: 0.5, y: 4.95, w: 9, h: 0.25, fontSize: 10, italic: true, color: C.accent6 });
s.addNotes('Ne pas affirmer que la SGTD a ces problèmes : demander lequel les concerne le plus.');

// 3. Vue d'ensemble
pres.addSection({ title: 'Solution' });
s = pres.addSlide({ masterName: 'CONTENT', sectionTitle: 'Solution' });
s.addText('Tout le terminal sur un écran, avec des alertes', { placeholder: 'title' });
s.addImage({ path: IMG + 'map.png', x: 0.5, y: 1.2, w: 9, h: 3.33, altText: 'Vue d\'ensemble du prototype PortSense', rounding: false });
T(s, 'Rade, quai, parc et gate réunis. Prototype fonctionnel, données simulées.', { x: 0.5, y: 4.65, w: 9, h: 0.35, fontSize: 14, color: C.text1 });
s.addNotes('Basculer ici sur la démonstration en direct si l\'interlocuteur est disponible.');

// 4. Modules
s = pres.addSlide({ masterName: 'CONTENT', sectionTitle: 'Solution' });
s.addText('Cinq modules, déployables un par un', { placeholder: 'title' });
[['Arrivées navires', 'ETA prédite à partir de l\'AIS, de la météo et de l\'historique, avec l\'explication de chaque écart'],
 ['Postes à quai', 'Plan de quai optimisé sur les arrivées prédites'],
 ['Gate', 'Contrôle ISO 6346 automatique et correction des erreurs de lecture'],
 ['Parc', 'Saturation prévue 14 jours à l\'avance, scénarios'],
 ['Assistant clients', 'Réponses en français, anglais, arabe et somali, sur le web ou WhatsApp']]
.forEach(([h, t], i) => { const y = 1.25 + i * 0.76; dot(s, 0.5, y + 0.06, i + 1, i < 2 ? C.accent2 : C.accent1);
  T(s, h, { x: 1.1, y, w: 2.4, h: 0.55, fontSize: 17, bold: true, color: C.text1, valign: 'middle' });
  T(s, t, { x: 3.5, y, w: 6.0, h: 0.55, fontSize: 14, color: C.text1, valign: 'middle' }); });
T(s, 'En orange : les deux modules recommandés pour le pilote.', { x: 0.5, y: 5.0, w: 9, h: 0.25, fontSize: 10, italic: true, color: C.accent6 });

// 5. ETA
s = pres.addSlide({ masterName: 'CONTENT', sectionTitle: 'Solution' });
s.addText('L\'heure d\'arrivée prédite, et non déclarée', { placeholder: 'title' });
s.addImage({ path: IMG + 'eta_top.png', x: 0.5, y: 1.5, w: 4.85, h: 2.18, altText: 'Module de prédiction des arrivées' });
card(s, 5.55, 1.15, 3.95, 3.87);
T(s, 'Ce que voit le planificateur', { x: 5.8, y: 1.35, w: 3.5, h: 0.4, fontSize: 18, bold: true, color: C.text1 });
s.addText([
  { text: 'L\'écart entre ETA annoncée et ETA prédite, navire par navire', options: { bullet: true, breakLine: true } },
  { text: 'Pourquoi : vent, historique de la ligne, attente au pilotage', options: { bullet: true, breakLine: true } },
  { text: 'Un niveau de confiance qui monte à l\'approche du navire', options: { bullet: true, breakLine: true } },
  { text: 'Mise à jour à chaque nouveau signal AIS', options: { bullet: true } }],
  { isTextBox: true, x: 5.8, y: 1.85, w: 3.5, h: 3.0, fontSize: 14, color: C.text1, paraSpaceAfter: 8, valign: 'top', margin: 0 });

// 6. Quai + gate
s = pres.addSlide({ masterName: 'CONTENT', sectionTitle: 'Solution' });
s.addText('Moins d\'attente au quai, aucun camion bloqué', { placeholder: 'title' });
s.addImage({ path: IMG + 'gantt.png', x: 0.5, y: 1.2, w: 5.6, h: 1.28, altText: 'Plan des postes à quai' });
T(s, 'Plan de quai optimisé : l\'attente en rade (hachures) se réduit quand le plan repose sur les arrivées prédites.', { x: 0.5, y: 2.6, w: 5.6, h: 0.7, fontSize: 13, color: C.text1, valign: 'top' });
s.addImage({ path: IMG + 'gate.png', x: 6.4, y: 1.2, w: 3.1, h: 2.45, altText: 'Contrôle des numéros de conteneurs' });
T(s, 'Le chiffre de contrôle ISO 6346 détecte toute erreur de lecture d\'un caractère. L\'IA propose la correction, l\'agent valide d\'un clic.', { x: 6.4, y: 3.75, w: 3.1, h: 1.2, fontSize: 13, color: C.text1, valign: 'top' });
s.addImage({ path: IMG + 'chat.png', x: 0.5, y: 3.4, w: 4.19, h: 1.55, altText: 'Assistant clients en somali' });

// 7. Démarche
pres.addSection({ title: 'Démarche' });
s = pres.addSlide({ masterName: 'CONTENT', sectionTitle: 'Démarche' });
s.addText('Commencer petit, mesurer, puis déployer', { placeholder: 'title' });
[['2 semaines', 'Diagnostic', 'Vos données, vos irritants, vos indicateurs de référence'],
 ['90 jours', 'Pilote', '1 ou 2 modules en parallèle de vos outils, gains mesurés'],
 ['3 à 6 mois', 'Déploiement', 'Intégration, formation des équipes, support local']]
.forEach(([d, h, t], i) => { const x = 0.5 + i * 3.08; card(s, x, 1.35, 2.85, 2.6, i === 1 ? C.accent1 : C.background2);
  const fg = i === 1 ? C.background1 : C.text1;
  T(s, d, { x: x + 0.25, y: 1.55, w: 2.4, h: 0.6, fontSize: 26, bold: true, color: i === 1 ? C.background1 : C.accent2 });
  T(s, h, { x: x + 0.25, y: 2.2, w: 2.4, h: 0.4, fontSize: 18, bold: true, color: fg });
  T(s, t, { x: x + 0.25, y: 2.65, w: 2.4, h: 1.1, fontSize: 14, color: fg, valign: 'top' }); });
T(s, 'Vos données restent chez vous : accord de confidentialité, accès en lecture seule, hébergement sur site possible.', { x: 0.5, y: 4.2, w: 9, h: 0.6, fontSize: 15, color: C.text1 });

// 8. Gains
s = pres.addSlide({ masterName: 'CONTENT', sectionTitle: 'Démarche' });
s.addText('Des gains mesurés pendant le pilote, sur vos chiffres', { placeholder: 'title' });
s.addChart(pres.charts.BAR, [{ name: 'Gain annuel (k USD)', labels: ['Attente navires', 'Gate', 'Parc'], values: [1296, 29, 164] }], {
  x: 0.5, y: 1.2, w: 5.4, h: 3.6, barDir: 'bar', chartColors: ['FF6A2B'], showValue: true, dataLabelPosition: 'outEnd', dataLabelFontSize: 12, dataLabelColor: '0C1C1F',
  showTitle: true, title: 'Exemple de calcul, en milliers de USD par an', titleFontSize: 13, titleColor: '0C1C1F', titleFontFace: '+mn-lt', dataLabelFontFace: '+mn-lt', catAxisLabelFontFace: '+mn-lt', valAxisLabelFontFace: '+mn-lt',
  catAxisLabelColor: '4D6366', valAxisHidden: true, valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, showLegend: false, catAxisLabelFontSize: 13 });
card(s, 6.2, 1.2, 3.3, 3.6);
T(s, 'Hypothèses de l\'exemple', { x: 6.45, y: 1.4, w: 2.9, h: 0.4, fontSize: 15, bold: true, color: C.text1 });
T(s, '60 escales par mois, 6 h d\'attente moyenne, 25 % de réduction, 1 200 USD par heure. 900 camions par jour, 40 s gagnées. 30 remaniements évités par jour.\n\nValeurs à remplacer par les vôtres : le calculateur est dans la démonstration.', { x: 6.45, y: 1.85, w: 2.9, h: 2.8, fontSize: 12, color: C.text1, valign: 'top' });
s.addNotes('Ne pas présenter ces chiffres comme des promesses. Inviter l\'interlocuteur à changer une hypothèse dans l\'onglet Gains estimés.');

// 9. Conclusion
pres.addSection({ title: 'Conclusion' });
s = pres.addSlide({ masterName: 'DARK', sectionTitle: 'Conclusion' });
s.addText('Prochaine étape : une heure ensemble, sous 15 jours', { placeholder: 'title' });
s.addText('Réunion de cadrage avec les Opérations et l\'Informatique, accord de confidentialité, puis un échantillon de données pour un premier test.\n[Prénom Nom] · fondateur, AMD Digital · [téléphone] · [e-mail]', { placeholder: 'body' });
s.addNotes('Demander explicitement le nom de la bonne personne et une date. Compléter la ligne de contact avant l\'événement.');

pres.writeFile({ fileName: OUT }).then(() => applyTheme(OUT, THEME)).then(() => console.log('ok'));
