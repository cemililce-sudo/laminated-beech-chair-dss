/**
 * Laminated Beech Chair DSS — 1-Click Customer Survey Builder (Google Apps Script)
 * Paste into https://script.google.com -> Save -> Run -> Share the published link from Execution Log.
 */
function buildLaminatedBeechCustomerSurvey() {
  var form = FormApp.create('Laminated Beech Chair — Delivery & Assembly Experience Survey');
  form.setDescription('Thank you for your purchase! Please spend 2 minutes sharing your delivery and assembly experience.');
  form.setConfirmationMessage('Thank you for your valuable feedback!');

  form.addMultipleChoiceItem()
    .setTitle('1. Which shipping/assembly configuration did you receive?')
    .setChoiceValues([
      'A1: Fully Assembled (Arrived ready to use)',
      'A2: Semi-Assembled (Main frame assembled; I attached a few simple parts)',
      'A3: Ready-to-Assemble / Flat-Pack (I assembled all components)',
      'A4: Flat-Pack + Regional Assembly (Local technician assembled and delivered)'
    ]).setRequired(true);

  form.addScaleItem()
    .setTitle('2. How much assembly effort did this chair require?')
    .setHelpText('Select 1 if delivered fully assembled (A1) or assembled by a local team (A4).')
    .setBounds(1, 5).setLabels('No effort at all', 'Very high effort').setRequired(true);

  form.addMultipleChoiceItem()
    .setTitle('3. Were you able to assemble the chair successfully on the first try without extra help or issues?')
    .setChoiceValues(['Yes', 'No']).setRequired(true);

  form.addScaleItem()
    .setTitle('4. How competent and accomplished did you feel upon completing the assembly?')
    .setBounds(1, 5).setLabels('Not competent at all', 'Very competent and accomplished').setRequired(true);

  form.addScaleItem()
    .setTitle('5. How satisfied are you with delivery speed, courier handling, and packaging protection?')
    .setBounds(1, 5).setLabels('Very dissatisfied', 'Very satisfied').setRequired(true);

  var q6 = form.addTextItem()
    .setTitle('6. Including shipping/assembly fees, what is the maximum total price you consider fair for this chair (USD)?')
    .setHelpText('Enter numbers only (e.g., 190).').setRequired(true);
  q6.setValidation(FormApp.createTextValidation().requireNumberGreaterThan(20).setHelpText('Please enter a valid USD amount.').build());

  form.addMultipleChoiceItem()
    .setTitle('7. Were any fasteners or components missing or defective in the package?')
    .setChoiceValues(['No', 'Yes']).setRequired(true);

  form.addScaleItem()
    .setTitle('8. Overall, how satisfied are you with this chair and the purchase/setup experience?')
    .setBounds(1, 5).setLabels('Very dissatisfied', 'Very satisfied').setRequired(true);

  form.addParagraphTextItem()
    .setTitle('9. Additional comments on packaging, instructions, or chair quality (optional)')
    .setRequired(false);

  Logger.log('CUSTOMER SURVEY LINK : ' + form.getPublishedUrl());
  Logger.log('FORM EDIT LINK       : ' + form.getEditUrl());
}
