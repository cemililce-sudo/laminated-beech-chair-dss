/**
 * Laminated Beech Chair DSS — 1-Click Expert Evaluation Form Builder (PLTS + Hierarchical BWM)
 * Designed for both academic researchers and industry specialists. No technical PLTS syntax required.
 */
function buildLaminatedBeechExpertSurvey() {
  var form = FormApp.create('Laminated Beech Chair DSS — Expert Evaluation Form (PLTS & BWM)');
  form.setDescription('Expert panel evaluation for determining optimal shipping configuration (A1-A4) of laminated beech chairs (~4 minutes).');
  form.setConfirmationMessage('Thank you for your expert contribution!');

  form.addSectionHeaderItem().setTitle('Section 1 — Expert Profile');
  form.addTextItem().setTitle('Expert Name or Alias').setRequired(true);
  form.addMultipleChoiceItem().setTitle('Primary Expertise / Role').setChoiceValues([
    'Academic (Wood Science / Industrial Engineering / Design)',
    'Product Engineering / R&D',
    'Production / Plant Management',
    'Logistics / Packaging / Supply Chain',
    'Quality Assurance / After-Sales Service',
    'Sales / Customer Experience'
  ]).setRequired(true);
  form.addMultipleChoiceItem().setTitle('Years of Domain Experience').setChoiceValues(['0 - 3 years', '4 - 7 years', '8 - 15 years', '15+ years']).setRequired(true);

  form.addPageBreakItem().setTitle('Section 2 — Qualitative Ratings (Auto-Converted to PLTS)');
  var levels = ['Very Low (VL)', 'Low (L)', 'Medium (M)', 'High (H)', 'Very High (VH)'];
  var confs = [
    '100% Certain (Single level)',
    '70% this level, 30% leaning higher',
    '70% this level, 30% leaning lower',
    '50% this level, 50% next higher level (in between)',
    '80% this level (20% hesitant / uncertain)'
  ];
  var alts = [['A1', 'A1: Fully Assembled'], ['A2', 'A2: Semi-Assembled (SKD)'], ['A3', 'A3: Ready-to-Assemble (RTA)'], ['A4', 'A4: Flat-Pack + Regional Assembly']];

  form.addSectionHeaderItem().setTitle('Criterion C2.4 — Technical Repairability (Higher = easier to repair)');
  for (var i = 0; i < alts.length; i++) {
    form.addMultipleChoiceItem().setTitle('[C2.4 - ' + alts[i][0] + '] ' + alts[i][1] + ' — Repairability level?').setChoiceValues(levels).setRequired(true);
    form.addMultipleChoiceItem().setTitle('[C2.4 - ' + alts[i][0] + ' Confidence] Certainty for C2.4 (' + alts[i][0] + ')?').setChoiceValues(confs).setRequired(true);
  }

  form.addSectionHeaderItem().setTitle('Criterion C3.3 — After-Sales Installation & Support Perception (Higher = stronger)');
  for (var j = 0; j < alts.length; j++) {
    form.addMultipleChoiceItem().setTitle('[C3.3 - ' + alts[j][0] + '] ' + alts[j][1] + ' — Support perception level?').setChoiceValues(levels).setRequired(true);
    form.addMultipleChoiceItem().setTitle('[C3.3 - ' + alts[j][0] + ' Confidence] Certainty for C3.3 (' + alts[j][0] + ')?').setChoiceValues(confs).setRequired(true);
  }

  form.addPageBreakItem().setTitle('Section 3 — Hierarchical Criteria Importance (1 = Lowest, 9 = Most Critical)');
  var scale = ['1', '2', '3', '4', '5', '6', '7', '8', '9'];
  var groups = [
    { title: '[BWM-MAIN] 5 Main Criteria Importance (1-9)', rows: ['C1: Economy', 'C2: Damage Risk', 'C3: Customer Satisfaction', 'C4: Operations', 'C5: Sustainability'] },
    { title: '[BWM-C1] Economy Sub-Criteria (1-9)', rows: ['C1.1: Packaging material cost', 'C1.2: Freight & logistics cost', 'C1.3: Factory assembly labor', 'C1.4: Expected net damage & service cost'] },
    { title: '[BWM-C2] Damage Risk Sub-Criteria (1-9)', rows: ['C2.1: Delamination probability', 'C2.2: Moisture swelling-deformation', 'C2.3: Surface & fastener damage', 'C2.4: Technical repairability'] },
    { title: '[BWM-C3] Customer Satisfaction Sub-Criteria (1-9)', rows: ['C3.1: Net assembly utility (IKEA)', 'C3.2: Delivery & packaging satisfaction', 'C3.3: After-sales support perception', 'C3.4: Net Consumer Surplus (Price-Value)'] },
    { title: '[BWM-C4] Operations Sub-Criteria (1-9)', rows: ['C4.1: Order fulfillment lead time', 'C4.2: Warehouse & vehicle volume', 'C4.3: Missing/defective fastener rate', 'C4.4: Reshipment & reverse logistics'] },
    { title: '[BWM-C5] Sustainability Sub-Criteria (1-9)', rows: ['C5.1: Packaging material consumption', 'C5.2: Transport carbon emissions', 'C5.3: Non-repairable wood scrap', 'C5.4: Packaging recyclability ratio'] }
  ];
  for (var g = 0; g < groups.length; g++) {
    form.addGridItem().setTitle(groups[g].title).setRows(groups[g].rows).setColumns(scale).setRequired(true);
  }

  Logger.log('EXPERT SURVEY LINK : ' + form.getPublishedUrl());
  Logger.log('FORM EDIT LINK     : ' + form.getEditUrl());
}
