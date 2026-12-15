/**
 * Barespace Contract Builder V2 — Apps Script Web App
 *
 * Deploy as Web App: Execute as "Me", Access "Anyone".
 *
 * SCRIPT PROPERTIES:
 *   HUBSPOT_PRIVATE_APP_TOKEN
 *   GOOGLE_DRIVE_FOLDER_ID
 */

var TEMPLATE_URL = 'https://raw.githubusercontent.com/KevinWBSP/barespace-contracts/main/Barespace_Subscription_Contract_Template_v2_3.docx';

// ─── Pricing tables (Q3 2026 — matches HubSpot workflow custom code) ──────────
// Same subscription price whether or not a card reader is taken (no-card-reader price list removed Dec 2026)
var GS_PRICE_CARD    = { Solo: 79,  Base: 114, Core: 139 };
var GS_ADDON_PRICE   = { Solo: 100, Base: 150, Core: 199 };
var GS_VOICE_1       = 99;
var GS_VOICE_MULTI   = 249;
var GS_PULSE_PRICE   = 99;
var GS_WEBSITE_PRICE = 50;

function gsDisc(base, pct) {
  return pct > 0 ? Math.round(base * (1 - pct / 100) * 100) / 100 : base;
}

function gsIsNum(v) {
  return v !== undefined && v !== null && v !== '' && !isNaN(Number(v)) && Number(v) > 0;
}

function gsCardRateData(band) {
  var map = {
    'Under \u20ac10k': { pct: 1.2, fixed: 0.20 },
    '\u20ac10k-\u20ac20k': { pct: 1.1, fixed: 0.15 },
    'Over \u20ac20k':  { pct: 1.0, fixed: 0.10 },
  };
  return map[band] || null;
}

// ─── Routing ──────────────────────────────────────────────────────────────────

function doPost(e) {
  try {
    var dealId     = (e.parameter && e.parameter.dealId) ? e.parameter.dealId : null;
    var formParams = (e.parameter && e.parameter.p)      ? e.parameter.p      : null;
    console.log('doPost dealId: ' + dealId + ' | formParams: ' + formParams);
    if (!dealId) throw new Error('No dealId provided in request');
    var result = generateContractFromDeal(dealId, formParams);
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    console.log('doPost error: ' + err.message + '\n' + err.stack);
    return ContentService
      .createTextOutput(JSON.stringify({ error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  var p = e.parameter || {};
  if (!p.docId) {
    return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;padding:40px">Invalid link.</p>');
  }
  return HtmlService
    .createHtmlOutput(buildSigningPage(p))
    .setTitle('Barespace Subscription Agreement')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Called from signing page JS on first scroll — bots don't scroll so this avoids WhatsApp preview false positives
function sendViewNotification(ownerEmail, companyName, contactName) {
  if (ownerEmail && companyName) {
    try {
      GmailApp.sendEmail(
        ownerEmail,
        'Contract Viewed — ' + companyName,
        (contactName || 'Your contact') + ' has opened the Barespace contract for ' + companyName + '.'
      );
    } catch (e) { console.log('View notification failed: ' + e.message); }
  }
}

// ─── Contract generation ──────────────────────────────────────────────────────

function generateContractFromDeal(dealId, formParamStr) {
  var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_PRIVATE_APP_TOKEN');

  var propNames = [
    'dealname', 'pipeline',
    'pricing_tier', 'card_processing_included', 'online_deposits_used',
    'add_on_bae', 'add_on_website', 'add_on_voice', 'add_on_pulse',
    'contract_length', 'payment_frequency',
    'number_of_locations', 'number_of_staff', 'card_volume_band',
    'manual_price_override',
    'addon_bae_price_override', 'addon_website_price_override',
    'addon_voice_price_override', 'addon_pulse_price_override',
    'card_rate_pct_override', 'card_rate_fixed_override',
    'email_rate', 'sms_rate',
    'subscription_discount_pct',
    'addon_bae_discount_pct', 'addon_website_discount_pct',
    'addon_voice_discount_pct', 'addon_pulse_discount_pct',
    'contract_manual_email_rate', 'contract_manual_sms_rate',
    'card_reader_included',
    'previous_booking_system', 'previous_booking_system_email', 'previous_booking_system_password',
  ].join(',');

  var dealResp = UrlFetchApp.fetch(
    'https://api.hubapi.com/crm/v3/objects/deals/' + dealId + '?properties=' + propNames,
    { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true }
  );
  var p = (safeJsonParse(dealResp.getContentText(), 'deal').properties) || {};
  console.log('pricing_tier=' + p.pricing_tier + ' add_on_bae=' + p.add_on_bae + ' add_on_website=' + p.add_on_website + ' add_on_voice=' + p.add_on_voice + ' add_on_pulse=' + p.add_on_pulse);

  // Decode compact form params from card if provided
  var fd = formParamStr ? decodeFormParams(formParamStr) : null;
  console.log('formParamStr: ' + formParamStr + ' | decoded: ' + JSON.stringify(fd));

  // Effective inputs — form params override deal props where available
  var sbToTier = { '1': 'Solo', '2-4': 'Base', '5+': 'Core' };
  var tier = fd ? (sbToTier[fd.staffBand] || 'Solo') : (p.pricing_tier || 'Solo');
  if (!GS_PRICE_CARD[tier]) tier = 'Solo';

  var contractLength   = fd ? fd.contractLength  : (p.contract_length    || '12-month');
  var payment          = fd ? fd.payment         : (p.payment_frequency  || 'Monthly');
  var addonBae         = fd ? fd.addGrowth       : (p.add_on_bae    === 'Yes');
  var addonPulse       = fd ? fd.addOperator     : (p.add_on_pulse   === 'Yes');
  var addonVoice       = fd ? fd.addReceptionist : (p.add_on_voice   === 'Yes');
  var addonWebsite     = fd ? fd.addWebsite      : (p.add_on_website === 'Yes');
  var numberOfStaff     = parseInt(p.number_of_staff, 10) || 1;
  // numberOfLocations comes from formParams (parts[13]) to avoid stale deal prop race condition
  var numberOfLocations = (fd && fd.numberOfLocations !== null) ? fd.numberOfLocations : (parseInt(p.number_of_locations, 10) || 1);

  // Card volume band: normalise to hyphen variant for internal lookups
  var cardBandRaw = fd ? (fd.cardBand || '') : (p.card_volume_band || '');
  // en-dash → hyphen for gsCardRateData lookup
  var cardBandLookup = cardBandRaw.replace('\u20ac10k\u2013\u20ac20k', '\u20ac10k-\u20ac20k');

  // Card reader: prefer formParams (position 9) over deal props
  var cardReaderProp = p.card_reader_included || p.card_processing_included || '';
  var cardIncluded = (fd !== null && fd.cardIncluded !== null)
    ? fd.cardIncluded
    : (cardReaderProp === 'Yes' ? 'Yes' : 'No');
  var isUK     = String(p.pipeline || '').trim() === '47415500';
  var isUpsell = String(p.pipeline || '').trim() === '3942884570';
  var currSym = isUK ? '\u00a3' : '\u20ac';
  function fmt(n) { return currSym + Number(n).toFixed(2); }

  // Price and discount overrides
  // When formParams are present, always use fd values (even 0 = no override/discount)
  // so stale deal props from previous sessions can't bleed through.
  var manualOverride = fd !== null
    ? (fd.osOverride > 0 ? fd.osOverride : null)
    : (gsIsNum(p.manual_price_override) ? Number(p.manual_price_override) : null);

  var baePriceOvr = fd !== null
    ? (fd.opGrowthOverride > 0 ? String(fd.opGrowthOverride) : null)
    : p.addon_bae_price_override;
  var websiteOvr = fd !== null
    ? (fd.websiteOverride > 0 ? String(fd.websiteOverride) : null)
    : p.addon_website_price_override;
  var voiceOvr = fd !== null
    ? (fd.receptionistOverride > 0 ? String(fd.receptionistOverride) : null)
    : p.addon_voice_price_override;
  var pulseOvr       = p.addon_pulse_price_override;
  var cardPctOvr   = (fd && fd.cardPct   !== null) ? fd.cardPct   : p.card_rate_pct_override;
  var cardFixedOvr = (fd && fd.cardFixed !== null) ? fd.cardFixed : p.card_rate_fixed_override;

  var subDiscPct   = fd !== null ? (fd.osDiscount           || 0) : (Number(p.subscription_discount_pct)   || 0);
  var baeDiscPct   = fd !== null ? (fd.opGrowthDiscount     || 0) : (Number(p.addon_bae_discount_pct)      || 0);
  var webDiscPct   = fd !== null ? (fd.websiteDiscount      || 0) : (Number(p.addon_website_discount_pct)  || 0);
  var voiceDiscPct = fd !== null ? (fd.receptionistDiscount || 0) : (Number(p.addon_voice_discount_pct)    || 0);
  var pulseDiscPct = Number(p.addon_pulse_discount_pct) || 0;

  // Email / SMS display rates — formParams take priority over deal props to avoid PATCH race condition
  // Treat fd rate of '0' as "field cleared — fall back to saved deal prop" so blank fields revert to default
  var emailRate = (fd && fd.emailRate && fd.emailRate !== '0') ? String(fd.emailRate) : (p.email_rate || p.contract_manual_email_rate || '');
  var smsRate   = (fd && fd.smsRate   && fd.smsRate   !== '0') ? String(fd.smsRate)   : (p.sms_rate   || p.contract_manual_sms_rate   || '');
  var emailRateDisplay = (emailRate !== '' && emailRate !== null && !isNaN(Number(emailRate)))
    ? fmt(Number(emailRate)) : (emailRate || '[rate not set]');
  var smsRateDisplay = (smsRate !== '' && smsRate !== null && !isNaN(Number(smsRate)))
    ? fmt(Number(smsRate)) : (smsRate || '[rate not set]');

  var vatRateDisplay = isUK ? '0.00%' : '23.00%';

  var today = new Date();
  var effectiveDate = [
    String(today.getDate()).padStart(2, '0'),
    String(today.getMonth() + 1).padStart(2, '0'),
    today.getFullYear(),
  ].join('/');

  // ─── Compute pricing (ported from HubSpot workflow custom code) ──────────

  // All discounts are manual only — no automatic bundle discount
  var bundleBasePct = 0;

  var subEffPct = subDiscPct > 0 ? subDiscPct : 0;

  // Growth + Operator (BAE + Pulse) — combined line, one rate
  var hasOpGrowth      = addonBae || addonPulse;
  var opGrowthLabel    = (addonBae && addonPulse) ? 'Growth + Operator' : addonBae ? 'Growth' : 'Operator';
  var opGrowthOvr      = baePriceOvr || pulseOvr;
  var opGrowthHasOvr   = hasOpGrowth && gsIsNum(opGrowthOvr);
  var opGrowthBase     = hasOpGrowth ? (opGrowthHasOvr ? Number(opGrowthOvr) : GS_ADDON_PRICE[tier]) : 0;
  var opGrowthDiscPct  = hasOpGrowth ? (baeDiscPct > 0 ? baeDiscPct : (pulseDiscPct > 0 ? pulseDiscPct : bundleBasePct)) : 0;
  var opGrowthDiscAmt  = hasOpGrowth ? Math.round(opGrowthBase * (opGrowthDiscPct / 100) * 100) / 100 : 0;
  var opGrowthPrice    = hasOpGrowth ? Math.round((opGrowthBase - opGrowthDiscAmt) * 100) / 100 : 0;

  // Website (flat €50)
  var webHasOvr        = addonWebsite && gsIsNum(websiteOvr);
  var webBase          = addonWebsite ? (webHasOvr ? Number(websiteOvr) : GS_WEBSITE_PRICE) : 0;
  var webEffPct        = addonWebsite ? (webDiscPct > 0 ? webDiscPct : bundleBasePct) : 0;
  var webDiscAmt       = addonWebsite ? Math.round(webBase * (webEffPct / 100) * 100) / 100 : 0;
  var webPrice         = addonWebsite ? Math.round((webBase - webDiscAmt) * 100) / 100 : 0;

  // Receptionist (Voice) — price based on tier, not raw staff count
  var voiceStd         = tier === 'Solo' ? GS_VOICE_1 : (tier === 'Core' ? 299 : GS_VOICE_MULTI);
  var voiceHasOvr      = addonVoice && gsIsNum(voiceOvr);
  var voiceBase        = addonVoice ? (voiceHasOvr ? Number(voiceOvr) : voiceStd) : 0;
  var voiceEffPct      = addonVoice ? (voiceDiscPct > 0 ? voiceDiscPct : bundleBasePct) : 0;
  var voiceDiscAmt     = addonVoice ? Math.round(voiceBase * (voiceEffPct / 100) * 100) / 100 : 0;
  var voicePrice       = addonVoice ? Math.round((voiceBase - voiceDiscAmt) * 100) / 100 : 0;

  var addonsTotal = opGrowthPrice + webPrice + voicePrice;

  // Card rate
  console.log('CARD_RATE_DEBUG: fd=' + (fd ? 'present' : 'null') + ' fd.cardPct=' + (fd ? fd.cardPct : 'n/a') + ' fd.cardFixed=' + (fd ? fd.cardFixed : 'n/a') + ' cardPctOvr=' + cardPctOvr + ' cardFixedOvr=' + cardFixedOvr + ' cardBandLookup=' + cardBandLookup);
  var cardRateHasOvr = gsIsNum(cardPctOvr) || gsIsNum(cardFixedOvr);
  var stdRate  = gsCardRateData(cardBandLookup);
  var pctToUse   = gsIsNum(cardPctOvr)   ? Number(cardPctOvr)   : (stdRate ? stdRate.pct   : null);
  var fixedToUse = gsIsNum(cardFixedOvr) ? Number(cardFixedOvr) : (stdRate ? stdRate.fixed : null);
  console.log('CARD_RATE_COMPUTED: pctToUse=' + pctToUse + ' fixedToUse=' + fixedToUse);
  var negotiatedSuffix = cardRateHasOvr ? ' (negotiated rate)' : '';

  var cardRateText;
  if (pctToUse !== null && fixedToUse !== null) {
    cardRateText = pctToUse + '% + ' + fmt(fixedToUse) + ' per transaction' + negotiatedSuffix;
  } else if (pctToUse !== null) {
    cardRateText = pctToUse + '% per transaction' + negotiatedSuffix;
  } else if (fixedToUse !== null) {
    cardRateText = fmt(fixedToUse) + ' per transaction' + negotiatedSuffix;
  } else {
    cardRateText = null;
  }

  var cardDisclosure;
  if (cardIncluded === 'Yes' && cardRateText) {
    cardDisclosure = cardRateText + ' — card processing is included under this agreement, covering card terminal payments and all online payments';
  } else if (cardRateText) {
    cardDisclosure = cardRateText + ' — this rate applies to any payments processed through the Barespace platform, and will apply to card terminal transactions should a card reader be added in future';
  } else {
    cardDisclosure = 'Standard card processing rates will apply to any payments processed through the Barespace platform';
  }

  // Add-ons summary
  var addonParts = [];
  if (addonBae)     addonParts.push('Growth');
  if (addonPulse)   addonParts.push('Operator');
  if (addonWebsite) addonParts.push('Website');
  if (addonVoice)   addonParts.push('Receptionist');
  var addonsSummary = addonParts.join(', ') || 'None';

  // Base subscription with discounts (standard case — no manual override)
  var tierBaseRaw = GS_PRICE_CARD[tier];
  var subDiscAmt  = Math.round(tierBaseRaw * (subEffPct / 100) * 100) / 100;
  var tierAfterDisc = Math.round((tierBaseRaw - subDiscAmt) * 100) / 100;

  // If there's a manual override for the base, use it
  var subBase, subLines;
  if (manualOverride !== null && manualOverride > 0) {
    var ovr = manualOverride;
    var ovrDiscAmt = Math.round(ovr * (subEffPct / 100) * 100) / 100;
    subBase = Math.round((ovr - ovrDiscAmt) * 100) / 100;
    subLines = ['Barespace Software Subscription (Negotiated Rate): ' + fmt(ovr) + '/month'];
    if (subEffPct > 0) subLines.push('Subscription Discount (' + subEffPct + '%): -' + fmt(ovrDiscAmt) + '/month');
  } else {
    subBase = tierAfterDisc;
    subLines = ['Barespace Software Subscription: ' + fmt(tierBaseRaw) + '/month'];
    if (subEffPct > 0) subLines.push('Subscription Discount (' + subEffPct + '%): -' + fmt(subDiscAmt) + '/month');
  }

  var perLocationTotal = Math.round((subBase + addonsTotal) * 100) / 100;
  var totalBeforeLocationDiscount = Math.round(perLocationTotal * numberOfLocations * 100) / 100;
  var locationDiscountAmt = numberOfLocations > 1 ? Math.round(totalBeforeLocationDiscount * 0.1 * 100) / 100 : 0;
  var monthlyTotal = Math.round((totalBeforeLocationDiscount - locationDiscountAmt) * 100) / 100;

  // Global price adjustment (overall % discount or exact price override)
  var fdGlobalDiscount = fd ? (fd.globalDiscount || 0) : 0;
  var fdGlobalOverride = (fd && fd.globalOverride !== null && fd.globalOverride !== undefined) ? fd.globalOverride : null;
  var finalMonthlyTotal, globalDiscountAmt, globalDiscountPct;
  var globalIncreaseAmt = 0;
  // "Price override €/mo" is the final monthly price, whether above or below the calculated total
  if (fdGlobalOverride !== null && fdGlobalOverride > 0) {
    finalMonthlyTotal = Math.round(fdGlobalOverride * 100) / 100;
    if (finalMonthlyTotal < monthlyTotal) {
      globalDiscountAmt = Math.round((monthlyTotal - finalMonthlyTotal) * 100) / 100;
      globalDiscountPct = monthlyTotal > 0 ? Math.round((1 - finalMonthlyTotal / monthlyTotal) * 10000) / 100 : 0;
    } else {
      globalDiscountAmt = 0;
      globalDiscountPct = 0;
      globalIncreaseAmt = Math.round((finalMonthlyTotal - monthlyTotal) * 100) / 100;
    }
  } else if (fdGlobalDiscount > 0) {
    globalDiscountPct = fdGlobalDiscount;
    globalDiscountAmt = Math.round(monthlyTotal * globalDiscountPct / 100 * 100) / 100;
    finalMonthlyTotal = Math.round((monthlyTotal - globalDiscountAmt) * 100) / 100;
  } else {
    globalDiscountPct = 0;
    globalDiscountAmt = 0;
    finalMonthlyTotal = monthlyTotal;
  }

  var totalDisplay = fmt(finalMonthlyTotal);
  var totalRaw     = String(finalMonthlyTotal);

  var annualTotal = null;
  if (contractLength === '12-month' && payment === 'Annual upfront') {
    annualTotal = fmt(Math.round(finalMonthlyTotal * 10 * 100) / 100);
  }

  // Pricing breakdown table
  var brkLines = subLines.slice();
  if (hasOpGrowth) {
    brkLines.push((opGrowthHasOvr ? opGrowthLabel + ' Add-on (Negotiated Rate)' : opGrowthLabel + ' Add-on') + ': ' + fmt(opGrowthBase) + '/month');
    if (opGrowthDiscPct > 0) brkLines.push(opGrowthLabel + ' Add-on Discount (' + opGrowthDiscPct + '%): -' + fmt(opGrowthDiscAmt) + '/month');
  }
  if (addonWebsite) {
    brkLines.push((webHasOvr ? 'Website Add-on (Negotiated Rate)' : 'Website Add-on') + ': ' + fmt(webBase) + '/month');
    if (webEffPct > 0) brkLines.push('Website Add-on Discount (' + webEffPct + '%): -' + fmt(webDiscAmt) + '/month');
  }
  if (addonVoice) {
    brkLines.push((voiceHasOvr ? 'Receptionist Add-on (Negotiated Rate)' : 'Receptionist Add-on') + ': ' + fmt(voiceBase) + '/month');
    if (voiceEffPct > 0) brkLines.push('Receptionist Add-on Discount (' + voiceEffPct + '%): -' + fmt(voiceDiscAmt) + '/month');
  }
  brkLines.push('Card Processing Fee: ' + (cardRateText || 'Rate to be confirmed'));
  brkLines.push('Manual Email Campaign: ' + (emailRateDisplay || '[rate not set]') + ' per send');
  brkLines.push('Manual SMS Campaign: '   + (smsRateDisplay   || '[rate not set]') + ' per send');
  if (numberOfLocations > 1) {
    brkLines.push('Subtotal (' + numberOfLocations + ' locations at ' + fmt(perLocationTotal) + '/mo each): ' + fmt(totalBeforeLocationDiscount) + '/month');
    brkLines.push('Multi-location discount (10%): -' + fmt(locationDiscountAmt) + '/month');
  }
  if (globalDiscountPct > 0) {
    if (numberOfLocations > 1) brkLines.push('Pre-adjustment total (' + numberOfLocations + ' locations): ' + fmt(monthlyTotal) + '/month');
    brkLines.push('Overall discount (' + globalDiscountPct + '%): -' + fmt(globalDiscountAmt) + '/month');
  } else if (globalIncreaseAmt > 0) {
    brkLines.push('Pre-adjustment total' + (numberOfLocations > 1 ? ' (' + numberOfLocations + ' locations)' : '') + ': ' + fmt(monthlyTotal) + '/month');
    brkLines.push('Price adjustment: +' + fmt(globalIncreaseAmt) + '/month');
  }
  brkLines.push('Total Monthly Subscription' + (numberOfLocations > 1 ? ' (' + numberOfLocations + ' locations)' : '') + ': ' + totalDisplay);
  var pricingBreakdown = brkLines.join('\n');

  // Pricing summary sentences
  var sumParts = [];
  sumParts.push('This agreement is for Barespace software'
    + (numberOfLocations > 1 ? ' across ' + numberOfLocations + ' locations' : '')
    + ' at ' + totalDisplay + '/month'
    + (numberOfLocations > 1 ? ' total (10% multi-location discount applied to the ' + numberOfLocations + '-location combined rate)' : '')
    + '.');
  sumParts.push(addonsSummary === 'None'
    ? 'No add-on services are included in this agreement.'
    : 'This agreement includes the following add-on service(s): ' + addonsSummary + '.');
  {
    if (subEffPct > 0) sumParts.push('A ' + subEffPct + '% discount has been applied to the subscription.');
    if (hasOpGrowth  && opGrowthDiscPct > 0) sumParts.push('A ' + opGrowthDiscPct + '% discount has been applied to the ' + opGrowthLabel.toLowerCase() + ' add-on.');
    if (addonWebsite && webEffPct  > 0) sumParts.push('A ' + webEffPct  + '% discount has been applied to the website add-on.');
    if (addonVoice   && voiceEffPct > 0) sumParts.push('A ' + voiceEffPct + '% discount has been applied to the receptionist add-on.');
    if (globalDiscountPct > 0) sumParts.push('An overall price adjustment of ' + globalDiscountPct + '% has been applied, bringing the total subscription to ' + totalDisplay + '/month.');
    else if (globalIncreaseAmt > 0) sumParts.push('An overall price adjustment has been applied, bringing the total subscription to ' + totalDisplay + '/month.');
  }
  sumParts.push('Contract term: ' + contractLength + '.');
  if (annualTotal) {
    sumParts.push('Payment: the full amount of ' + annualTotal + ' is billed upfront, covering 12 months of service billed at 10 months\u2019 rate.');
  } else if (contractLength === '12-month') {
    sumParts.push('Payment: billed monthly at ' + totalDisplay + '/month for the duration of the 12-month term.');
  } else {
    sumParts.push('Payment: billed monthly at ' + totalDisplay + '/month, with no fixed term.');
  }
  if (cardRateText) {
    if (cardIncluded === 'Yes') {
      sumParts.push('Card processing is included under this agreement. All payments — card terminal, online deposits, and no-show charges — are subject to a usage-based processing fee of ' + cardRateText + ', payable to Barespace from settled transaction volume. This fee is separate from, and in addition to, the subscription amount above.');
    } else {
      sumParts.push('The standard card processing rate under this agreement is ' + cardRateText + '. This rate applies to any payments processed through the Barespace platform, including online deposits and no-show charges, and will apply to card terminal transactions should a card reader be added in future. Processing fees are payable to Barespace from settled transaction volume and are separate from the subscription amount above.');
    }
  }
  var pricingSummary = sumParts.join(' ');

  // Clause blocks
  var baeClause = addonBae
    ? 'Included Services. As part of the Barespace Growth package, you are granted full access to Barespace\u2019s automated marketing engine. This system operates as an always-on marketing tool designed to improve the client booking journey and support revenue growth through appointment re-bookings, client re-engagement campaigns, service and product upsells, and new client referrals. Campaigns are configured and managed through the Barespace platform based on agreed campaign types and scheduling logic.'
    : null;
  var websiteClause = addonWebsite
    ? 'Included Services. As part of the Barespace Website package, Barespace will design, build, and publish a website for the Customer\u2019s business, reflecting the Customer\u2019s brand and services to the Customer\u2019s liking. The Provider will work with the Customer to agree layout, content, and design direction prior to publishing, and will incorporate reasonable revisions requested by the Customer during the build process. Once published, Barespace will maintain and host the website for the duration of this Agreement, including ongoing updates to keep the site functioning correctly and reflecting current business information as reasonably requested by the Customer. The website is provided as part of the Website add-on subscription and remains hosted on Barespace\u2019s platform; hosting, publishing, and maintenance cease if the Website add-on is removed from the Customer\u2019s plan or this Agreement ends.'
    : null;

  // AI terms (Voice / Pulse)
  var aiTerms = '';
  if (addonVoice || addonPulse) {
    var jurisdictionBlock = isUK
      ? 'United Kingdom. This Agreement is governed by the law of England and Wales and the courts of England and Wales have exclusive jurisdiction. The Customer agrees that, having regard to the Fees, its ability to check AI Output and to insure, and its opportunity to negotiate, clauses 6, 7 and 8 are fair and reasonable for the purposes of the Unfair Contract Terms Act 1977 and the Misrepresentation Act 1967. Late payments carry interest and compensation under the Late Payment of Commercial Debts (Interest) Act 1998. The Contracts (Rights of Third Parties) Act 1999 does not apply. The UK GDPR and the Data Protection Act 2018 apply.'
      : 'Ireland. This Agreement is governed by the laws of Ireland and the courts of Ireland have exclusive jurisdiction. The Customer agrees that clauses 6, 7 and 8 are fair and reasonable, including for the purposes of the Sale of Goods and Supply of Services Act 1980. Late payments carry interest and costs under the European Communities (Late Payment in Commercial Transactions) Regulations 2012. Voice Receptionist discloses that it is an AI as Article 50 of the EU AI Act requires. The GDPR and the Data Protection Act 2018 apply.';
    aiTerms = [
      '1. Nature of AI. The Services use artificial intelligence, which can mishear, misunderstand, misstate or act incorrectly. AI Output (including bookings, cancellations, changes, reports and financial figures) is an aid only and is not guaranteed to be accurate, complete or timely.',
      '2. Customer responsibility. The Customer is solely responsible for its configuration (services, prices, hours, staff and policies), for who has access, and for its diary, finances, tax and legal compliance. The Customer must (a) review its diary at least daily, (b) keep automatic booking confirmations switched on, (c) review changes made by Operator, and (d) check financial figures against source records before relying on them.',
      '3. Authorised Instructions. The Customer is bound by every instruction or approval given through the Services using its users\u2019 credentials, as the AI interprets it, and is responsible for user access.',
      '4. No advice. AI Output is not accounting, tax, legal, medical, health, allergy or safety advice. The Services are not for emergencies.',
      '5. Reporting errors. The Customer must report any suspected error within 7 days and take reasonable steps to limit its effect.',
      '6. Warranty. Barespace will provide the Services with reasonable skill and care. Otherwise the Services and AI Output are provided \u201cas is\u201d, and all other warranties and implied terms are excluded to the fullest extent the law allows.',
      '7. Excluded loss. Subject to clause 9, Barespace is not liable for: loss of profit, revenue, income, bookings, business or goodwill; refunds or compensation given to Customer Clients; fines, penalties and tax; loss caused by errors in AI Output or Authorised Instructions; or any indirect or consequential loss.',
      '8. Cap and remedy. Subject to clause 9, Barespace\u2019s total liability for all claims in any contract year is limited to the Fees paid for the affected Service in the 12 months before the first event giving rise to liability.',
      '9. Liability that is not limited. Nothing in this Agreement limits liability for death or personal injury caused by negligence, for fraud, or for anything that cannot lawfully be limited.',
      '10. Indemnity. The Customer will indemnify Barespace against third-party claims arising from the Customer\u2019s configuration, data or policies, Authorised Instructions, or breach of these terms.',
      '11. Third parties and availability. The Services depend on third parties and Barespace does not guarantee uninterrupted or error-free operation. Barespace may update models, features and providers at any time.',
      '12. Calls and data. Calls may be recorded and transcribed. Voice Receptionist will tell callers it is an AI, and the Customer must not disable this.',
      '13. Business use. The Customer confirms it is a business using the Services for its trade or profession.',
      '14. Precedence. These terms prevail over any conflicting term about the Services.',
      jurisdictionBlock,
    ].join('\n\n');
  }

  // Early termination
  var earlyTermination = contractLength === '12-month'
    ? 'Early Termination. The Client may terminate this Agreement before the end of the 12-month Subscription Term by giving Barespace no less than 30 days\u2019 written notice and paying an early termination fee of ' + (isUK ? '\u00a3500' : '\u20ac500') + '. Barespace will confirm the termination date in writing upon receipt of the notice and cleared payment. All fees paid prior to the effective termination date are non-refundable.'
    : 'Either party may terminate this agreement with 30 days\u2019 written notice.';

  var conciergeDescription = 'The Barespace Concierge team will assist in your onboarding, taking care of Account Creation, training of relevant members of the team, and transferring from your previous booking system if required.';

  var tierToStaffBand = { 'Solo': '1', 'Base': '2-4', 'Core': '5+' };

  var data = {
    dealId:           dealId,
    dealname:         p.dealname || '',
    staffBand:        tierToStaffBand[tier] || '1',
    contractLength:   contractLength,
    payment:          payment,
    // restore en-dash for rates lookup in generateContract
    cardBand:         cardBandLookup.replace('\u20ac10k-\u20ac20k', '\u20ac10k\u2013\u20ac20k'),
    pricingSummary:   pricingSummary,
    pricingBreakdown: pricingBreakdown,
    cardDisclosure:   cardDisclosure,
    addonsSummary:    addonsSummary,
    totalDisplay:     totalDisplay,
    totalRaw:         totalRaw,
    annualTotal:      annualTotal,
    vatDisplay:       vatRateDisplay,
    effectiveDate:    effectiveDate,
    addGrowth:        addonBae,
    addOperator:      addonPulse,
    addReceptionist:  addonVoice,
    addWebsite:       addonWebsite,
    _emailRate:       emailRateDisplay,
    _smsRate:         smsRateDisplay,
    _conciergeDesc:   conciergeDescription,
    _aiTerms:         aiTerms,
    _baeClause:       baeClause,
    _websiteClause:   websiteClause,
    _earlyTermination: earlyTermination,
    _subDiscPct:      subEffPct,
    _tier:            tier,
    _cardBandRaw:     cardBandLookup,
    _cardRateText:    cardRateText,
    _bookingSystem:   p.previous_booking_system          || '',
    _loginEmail:      p.previous_booking_system_email    || '',
    _loginPassword:   p.previous_booking_system_password || '',
    isUK:             isUK,
    isUpsell:         isUpsell,
  };

  return generateContract(data);
}

// ─── Form-params decoder (card encodes form state in URL path) ────────────────

function decodeFormParams(p) {
  if (!p || p.length < 9) return null;
  var parts = p.split('-');
  var flags = parts[0];
  if (flags.length < 9) return null;
  var sbMap = { '1': '1', '2': '2-4', '3': '5+' };
  var cbMap = { '1': 'Under \u20ac10k', '2': '\u20ac10k\u2013\u20ac20k', '3': 'Over \u20ac20k' };
  return {
    staffBand:            sbMap[flags[0]] || '1',
    contractLength:       flags[1] === '1' ? '12-month' : 'Rolling monthly',
    payment:              flags[2] === '1' ? 'Monthly' : 'Annual upfront',
    cardBand:             cbMap[flags[3]] || '',
    _onlineDeposits:      flags[4] === '1', // unused, kept for path format compatibility
    addGrowth:            flags[5] === '1',
    addOperator:          flags[6] === '1',
    addReceptionist:      flags[7] === '1',
    addWebsite:           flags[8] === '1',
    cardIncluded:         flags[9] !== undefined ? (flags[9] === '1' ? 'Yes' : 'No') : null,
    osOverride:           parseFloat(parts[1] || '0') || 0,
    osDiscount:           parseFloat(parts[2] || '0') || 0,
    opGrowthOverride:     parseFloat(parts[3] || '0') || 0,
    opGrowthDiscount:     parseFloat(parts[4] || '0') || 0,
    receptionistOverride: parseFloat(parts[5] || '0') || 0,
    receptionistDiscount: parseFloat(parts[6] || '0') || 0,
    websiteOverride:      parseFloat(parts[7] || '0') || 0,
    websiteDiscount:      parseFloat(parts[8] || '0') || 0,
    emailRate:            parts[9]  !== undefined ? parts[9]  : null,
    smsRate:              parts[10] !== undefined ? parts[10] : null,
    cardPct:              parts[11] !== undefined && parts[11] !== '0' ? parts[11] : null,
    cardFixed:            parts[12] !== undefined && parts[12] !== '0' ? parts[12] : null,
    numberOfLocations:    parts[13] !== undefined ? (parseInt(parts[13], 10) || 1) : null,
    globalDiscount:       parts[14] !== undefined ? (parseFloat(parts[14]) || 0) : 0,
    globalOverride:       parts[15] !== undefined && parts[15] !== '0' ? parseFloat(parts[15]) : null,
  };
}

// ─── OOXML paragraph utilities ───────────────────────────────────────────────

function removeParagraphContaining(xml, searchText) {
  var result = '';
  var remaining = xml;
  while (remaining.length > 0) {
    var pIdx = remaining.search(/<w:p[\s>]/);
    if (pIdx === -1) { result += remaining; break; }
    result += remaining.substring(0, pIdx);
    remaining = remaining.substring(pIdx);
    var pEnd = remaining.indexOf('</w:p>');
    if (pEnd === -1) { result += remaining; break; }
    var para = remaining.substring(0, pEnd + 6);
    var textContent = '';
    var tRe = /<w:t[^>]*>([^<]*)<\/w:t>/g;
    var m;
    while ((m = tRe.exec(para)) !== null) textContent += m[1];
    if (textContent.indexOf(searchText) === -1) result += para;
    remaining = remaining.substring(pEnd + 6);
  }
  return result;
}

// ─── Fill document values ─────────────────────────────────────────────────────

function generateContract(data) {
  var dealId          = data.dealId          || '';
  var dealname        = data.dealname        || '';
  var staffBand       = data.staffBand       || '1';
  var contractLength  = data.contractLength  || '';
  var payment         = data.payment         || '';
  var pricingSummary  = data.pricingSummary  || '';
  var pricingBreakdown = data.pricingBreakdown || '';
  var cardDisclosure  = data.cardDisclosure  || '';
  var addonsSummary   = data.addonsSummary   || 'None';
  var totalDisplay    = data.totalDisplay    || '';
  var annualTotal     = data.annualTotal     || '';
  var isAnnualUpfront = (payment === 'Annual upfront' && !!annualTotal);
  var vatDisplay      = data.vatDisplay      || '23.00%';
  var isUK            = !!data.isUK;
  var isUpsell        = !!data.isUpsell;
  var effectiveDate   = data.effectiveDate   || '';
  var addGrowth       = !!data.addGrowth;
  var addOperator     = !!data.addOperator;
  var addReceptionist = !!data.addReceptionist;
  var addWebsite      = !!data.addWebsite;
  var hasOpGrowth     = addGrowth || addOperator;

  var token    = PropertiesService.getScriptProperties().getProperty('HUBSPOT_PRIVATE_APP_TOKEN');
  var folderId = PropertiesService.getScriptProperties().getProperty('GOOGLE_DRIVE_FOLDER_ID');

  var people      = fetchDealPeople(dealId, token);
  var contactName = people.contactName;
  var ownerEmail  = people.ownerEmail;
  var ownerName   = people.ownerName;

  var values = {
    company_legal_name:                    dealname,
    contact_full_name:                     contactName,
    sales_rep_name:                        ownerName,
    pricing_tier:                          staffBand + (staffBand === '1' ? ' staff member' : ' staff members'),
    contract_length:                       contractLength,
    payment_frequency:                     payment,
    contract_add_ons_summary:              addonsSummary,
    contract_monthly_subscription_display: isAnnualUpfront ? annualTotal : totalDisplay,
    contract_annual_billed_total:          annualTotal,
    contract_pricing_summary:              pricingSummary,
    contract_pricing_breakdown_table:      pricingBreakdown,
    contract_card_rate_disclosure:         cardDisclosure,
    contract_vat_rate_display:             vatDisplay,
    contract_effective_date:               effectiveDate,
    signature_date:                        '',
    card_processing_included: data._cardRateText || 'Not included under this agreement',
    contract_manual_email_rate:      data._emailRate || '',
    contract_manual_sms_rate:        data._smsRate   || '',
    contract_concierge_description:  data._conciergeDesc || '',
    contract_ai_terms_block:         data._aiTerms || '',
    contract_early_termination:      data._earlyTermination || 'Either party may terminate this agreement with 30 days\u2019 written notice.',
    contract_bae_clause_block:       data._baeClause   || (hasOpGrowth ? 'Included' : null),
    contract_ai_clause_block:        addReceptionist ? 'Included' : '',
    contract_website_clause_block:   data._websiteClause || (addWebsite ? 'Included' : null),
  };

  console.log('Contract values — company: "' + dealname + '" | total: "' + totalDisplay + '" | length: "' + contractLength + '"');

  console.log('Fetching template...');
  var templateBlob = UrlFetchApp.fetch(TEMPLATE_URL).getBlob();

  console.log('Filling document...');
  var filledBlob = fillDocx(templateBlob, values, {
    isAnnualUpfront: isAnnualUpfront,
    isUK:            isUK,
    bookingSystem:   data._bookingSystem || '',
    loginEmail:      data._loginEmail    || '',
    loginPassword:   data._loginPassword || '',
  });

  var today    = new Date();
  var datePart = today.getFullYear() + '-' +
    String(today.getMonth() + 1).padStart(2, '0') + '-' +
    String(today.getDate()).padStart(2, '0');
  var safeName = (dealname || 'Deal_' + dealId).replace(/[^a-zA-Z0-9]/g, '_');
  var fileName = 'Barespace_Contract_' + safeName + '_' + datePart;
  filledBlob.setName(fileName + '.docx');

  console.log('Uploading to Google Drive...');
  var docId = uploadAsGoogleDoc(filledBlob, fileName, folderId);
  console.log('Doc ID: ' + docId);

  DriveApp.getFileById(docId).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  var docUrl     = 'https://docs.google.com/document/d/' + docId + '/edit';
  var baseUrl    = ScriptApp.getService().getUrl();
  var signingUrl = baseUrl
    + '?docId='       + encodeURIComponent(docId)
    + '&dealId='      + encodeURIComponent(dealId)
    + '&ownerEmail='  + encodeURIComponent(ownerEmail)
    + '&contactName=' + encodeURIComponent(contactName)
    + '&companyName=' + encodeURIComponent(dealname)
    + (isUpsell ? '&upsell=1' : '');

  // Shorten signing URL for WhatsApp sharing
  var shortSigningUrl = signingUrl;
  try {
    var shortResp = UrlFetchApp.fetch(
      'https://is.gd/create.php?format=simple&url=' + encodeURIComponent(signingUrl),
      { muteHttpExceptions: true }
    );
    var shortText = shortResp.getContentText().trim();
    if (shortResp.getResponseCode() === 200 && !shortText.startsWith('Error:')) {
      shortSigningUrl = shortText;
    }
  } catch (e) {
    console.log('URL shortening failed: ' + e.message);
  }

  // Write all computed contract fields back to HubSpot deal
  var tierRevMap = { '1': 'Solo', '2-4': 'Base', '5+': 'Core' };
  var cardBandHs = (data._cardBandRaw || '');
  var dealUpdates = {
    contract_google_doc_url:               docUrl,
    contract_signing_url:                  shortSigningUrl,
    contract_status:                       'Draft \u2014 Awaiting Review',
    pricing_tier:                          tierRevMap[staffBand] || (data._tier || 'Solo'),
    contract_length:                       contractLength,
    payment_frequency:                     payment,
    add_on_bae:                            addGrowth       ? 'Yes' : 'No',
    add_on_pulse:                          addOperator     ? 'Yes' : 'No',
    add_on_voice:                          addReceptionist ? 'Yes' : 'No',
    add_on_website:                        addWebsite      ? 'Yes' : 'No',
    contract_pricing_summary:              pricingSummary,
    contract_pricing_breakdown_table:      pricingBreakdown,
    contract_monthly_subscription_display: totalDisplay,
    contract_monthly_subscription:         data.totalRaw || '',
    contract_add_ons_summary:              addonsSummary,
    contract_card_rate_disclosure:         cardDisclosure,
    contract_ai_terms_block:               values.contract_ai_terms_block,
    contract_bae_clause_block:             values.contract_bae_clause_block || '',
    contract_website_clause_block:         values.contract_website_clause_block || '',
    contract_concierge_description:        values.contract_concierge_description,
    subscription_discount_pct:             String(data._subDiscPct || 0),
  };
  if (cardBandHs) dealUpdates.card_volume_band = cardBandHs;
  updateDeal(dealId, token, dealUpdates);

  console.log('Done. signingUrl: ' + shortSigningUrl);
  return { success: true, docUrl: docUrl, signingUrl: shortSigningUrl };
}

// ─── DOCX placeholder filling ─────────────────────────────────────────────────

function fillDocx(templateBlob, values, opts) {
  opts = opts || {};
  var entries = Utilities.unzip(templateBlob);
  var modified = [];

  for (var i = 0; i < entries.length; i++) {
    var entry = entries[i];
    var name  = entry.getName();

    if (name === 'word/document.xml') {
      var xml = entry.getDataAsString('UTF-8');

      if (!values.contract_bae_clause_block) {
        var baeHeading = '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:color="B2EDD8" w:sz="8"/></w:pBdr><w:spacing w:after="180" w:before="260"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Special Gothic Expanded" w:cs="Special Gothic Expanded" w:eastAsia="Special Gothic Expanded" w:hAnsi="Special Gothic Expanded"/><w:b/><w:bCs/><w:color w:val="07756C"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr><w:t xml:space="preserve">Barespace Automated Marketing (BAE) Package</w:t></w:r></w:p>';
        var baeClause  = '<w:p><w:pPr><w:pBdr><w:top w:val="single" w:color="B2EDD8" w:sz="4"/><w:bottom w:val="single" w:color="B2EDD8" w:sz="4"/><w:left w:val="single" w:color="B2EDD8" w:sz="4"/><w:right w:val="single" w:color="B2EDD8" w:sz="4"/></w:pBdr><w:shd w:fill="FFF0FF" w:val="clear"/><w:spacing w:after="300"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Merriweather" w:cs="Merriweather" w:eastAsia="Merriweather" w:hAnsi="Merriweather"/><w:i/><w:iCs/><w:color w:val="555B63"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">[[contract_bae_clause_block]]</w:t></w:r></w:p>';
        xml = xml.split(baeHeading + baeClause).join('');
      }

      if (!values.contract_ai_terms_block) {
        var aiHeading = '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:color="B2EDD8" w:sz="8"/></w:pBdr><w:spacing w:after="180" w:before="260"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Special Gothic Expanded" w:cs="Special Gothic Expanded" w:eastAsia="Special Gothic Expanded" w:hAnsi="Special Gothic Expanded"/><w:b/><w:bCs/><w:color w:val="07756C"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr><w:t xml:space="preserve">AI Services Terms</w:t></w:r></w:p>';
        var aiClause  = '<w:p><w:pPr><w:pBdr><w:top w:val="single" w:color="B2EDD8" w:sz="4"/><w:bottom w:val="single" w:color="B2EDD8" w:sz="4"/><w:left w:val="single" w:color="B2EDD8" w:sz="4"/><w:right w:val="single" w:color="B2EDD8" w:sz="4"/></w:pBdr><w:shd w:fill="FFF0FF" w:val="clear"/><w:spacing w:after="300"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Merriweather" w:cs="Merriweather" w:eastAsia="Merriweather" w:hAnsi="Merriweather"/><w:i/><w:iCs/><w:color w:val="555B63"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">[[contract_ai_terms_block]]</w:t></w:r></w:p>';
        xml = xml.split(aiHeading + aiClause).join('');
      }

      if (!values.contract_website_clause_block) {
        var webHeading = '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:color="B2EDD8" w:sz="8"/></w:pBdr><w:spacing w:after="180" w:before="260"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Special Gothic Expanded" w:cs="Special Gothic Expanded" w:eastAsia="Special Gothic Expanded" w:hAnsi="Special Gothic Expanded"/><w:b/><w:bCs/><w:color w:val="07756C"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr><w:t xml:space="preserve">Barespace Website Package</w:t></w:r></w:p>';
        var webClause  = '<w:p><w:pPr><w:pBdr><w:top w:val="single" w:color="B2EDD8" w:sz="4"/><w:bottom w:val="single" w:color="B2EDD8" w:sz="4"/><w:left w:val="single" w:color="B2EDD8" w:sz="4"/><w:right w:val="single" w:color="B2EDD8" w:sz="4"/></w:pBdr><w:shd w:fill="FFF0FF" w:val="clear"/><w:spacing w:after="300"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Merriweather" w:cs="Merriweather" w:eastAsia="Merriweather" w:hAnsi="Merriweather"/><w:i/><w:iCs/><w:color w:val="555B63"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">[[contract_website_clause_block]]</w:t></w:r></w:p>';
        xml = xml.split(webHeading + webClause).join('');
      }

      if (!values.sales_rep_name) {
        xml = xml.split('<w:p><w:pPr><w:spacing w:after="300"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Merriweather" w:cs="Merriweather" w:eastAsia="Merriweather" w:hAnsi="Merriweather"/><w:color w:val="555B63"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr><w:t xml:space="preserve">[[sales_rep_name]]</w:t></w:r></w:p>').join('');
      }

      // UK: strip the VAT placeholder row before substitution so it never appears in the doc
      if (opts.isUK) {
        xml = removeParagraphContaining(xml, '[[contract_vat_rate_display]]');
      }

      var keys = Object.keys(values);
      for (var k = 0; k < keys.length; k++) {
        var key = keys[k];
        var val = values[key];
        if (val === null) continue;
        xml = xml.split('[[' + key + ']]').join(toXmlText(String(val)));
      }

      // UK: remove any remaining standalone VAT paragraphs after substitution
      if (opts.isUK) {
        xml = removeParagraphContaining(xml, 'VAT');
      }

      xml = xml.split('<w:shd w:fill="FFF0FF" w:val="clear"/>').join('');
      xml = xml.split(' [Legal to confirm whether full T&amp;Cs are incorporated by reference or attached as a schedule.]').join('');

      // Annual upfront: relabel monthly subscription rows
      if (opts.isAnnualUpfront) {
        xml = xml.split('Monthly subscription amount</w:t>').join('Annual fee</w:t>');
        xml = xml.split('Monthly SaaS fee</w:t>').join('Annual SaaS fee</w:t>');
        // Cover both pre- and post-terminology-correction forms of the frequency cell
        xml = xml.split('Per location, per month</w:t>').join('One annual payment</w:t>');
        xml = xml.split('Per month</w:t>').join('One annual payment</w:t>');
      }

      // Terminology corrections applied to template text
      xml = xml.split('Barespace Automated Marketing (BAE) Package').join('Growth Package');
      xml = xml.split('Barespace Automated Marketing (BAE) package').join('Barespace Growth package');
      xml = xml.split('Barespace Automated Marketing (BAE)').join('Barespace Growth');
      xml = xml.split('”BAE” means our Barespace Automated Engine.').join('');
      xml = xml.split('Per location, per month').join('Per month');

      xml = xml.split(
        '<w:p><w:pPr><w:spacing w:after="120" w:before="160"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Merriweather" w:cs="Merriweather" w:eastAsia="Merriweather" w:hAnsi="Merriweather"/><w:b/><w:bCs/><w:color w:val="07756C"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">Marketing Costs and Consumption</w:t></w:r></w:p>'
      ).join(
        '<w:p><w:pPr><w:pageBreakBefore/><w:spacing w:after="120" w:before="160"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Merriweather" w:cs="Merriweather" w:eastAsia="Merriweather" w:hAnsi="Merriweather"/><w:b/><w:bCs/><w:color w:val="07756C"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">Marketing Costs and Consumption</w:t></w:r></w:p>'
      );

      xml = xml.split(
        '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:color="B2EDD8" w:sz="8"/></w:pBdr><w:spacing w:after="180" w:before="260"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Special Gothic Expanded" w:cs="Special Gothic Expanded" w:eastAsia="Special Gothic Expanded" w:hAnsi="Special Gothic Expanded"/><w:b/><w:bCs/><w:color w:val="07756C"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr><w:t xml:space="preserve">Plan &amp; Pricing</w:t></w:r></w:p>'
      ).join(
        '<w:p><w:pPr><w:pageBreakBefore/><w:pBdr><w:bottom w:val="single" w:color="B2EDD8" w:sz="8"/></w:pBdr><w:spacing w:after="180" w:before="260"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Special Gothic Expanded" w:cs="Special Gothic Expanded" w:eastAsia="Special Gothic Expanded" w:hAnsi="Special Gothic Expanded"/><w:b/><w:bCs/><w:color w:val="07756C"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr><w:t xml:space="preserve">Plan &amp; Pricing</w:t></w:r></w:p>'
      );

      // Convert explicit page-break-paragraph + Terms of Agreement heading into a single
      // heading with pageBreakBefore — prevents the orphaned page break creating a blank page
      // when optional sections (BAE, Website, AI Terms) are removed and content is shorter
      xml = xml.split(
        '<w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:color="B2EDD8" w:sz="8"/></w:pBdr><w:spacing w:after="180" w:before="260"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Special Gothic Expanded" w:cs="Special Gothic Expanded" w:eastAsia="Special Gothic Expanded" w:hAnsi="Special Gothic Expanded"/><w:b/><w:bCs/><w:color w:val="07756C"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr><w:t xml:space="preserve">Terms of Agreement</w:t></w:r></w:p>'
      ).join(
        '<w:p><w:pPr><w:pageBreakBefore/><w:pBdr><w:bottom w:val="single" w:color="B2EDD8" w:sz="8"/></w:pBdr><w:spacing w:after="180" w:before="260"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Special Gothic Expanded" w:cs="Special Gothic Expanded" w:eastAsia="Special Gothic Expanded" w:hAnsi="Special Gothic Expanded"/><w:b/><w:bCs/><w:color w:val="07756C"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr><w:t xml:space="preserve">Terms of Agreement</w:t></w:r></w:p>'
      );

      // Remove any paragraph whose concatenated text contains 'Automated Engine' (BAE definition)
      xml = removeParagraphContaining(xml, 'Automated Engine');

      // Onboarding information page removed (Dec 2026): booking system details are
      // collected on the signing page and saved to the HubSpot deal instead.

      modified.push(Utilities.newBlob(xml, 'text/xml', name));
    } else {
      modified.push(entry);
    }
  }

  return Utilities.zip(modified, 'contract.docx');
}

function toXmlText(str) {
  if (!str) return '';
  return str
    .split('\n')
    .map(function(part) {
      return part
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');
    })
    .join('</w:t><w:br/><w:t xml:space="preserve">');
}

function buildOnboardingPageXml(bookingSystem, loginEmail, loginPassword) {
  var heading =
    '<w:p><w:pPr><w:pageBreakBefore/><w:pBdr><w:bottom w:val="single" w:color="B2EDD8" w:sz="8"/></w:pBdr><w:spacing w:after="180" w:before="260"/></w:pPr>' +
    '<w:r><w:rPr><w:rFonts w:ascii="Special Gothic Expanded" w:cs="Special Gothic Expanded" w:eastAsia="Special Gothic Expanded" w:hAnsi="Special Gothic Expanded"/><w:b/><w:bCs/><w:color w:val="07756C"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>' +
    '<w:t xml:space="preserve">Onboarding Information</w:t></w:r></w:p>';

  var note =
    '<w:p><w:pPr><w:spacing w:after="200" w:before="80"/></w:pPr>' +
    '<w:r><w:rPr><w:rFonts w:ascii="Merriweather" w:cs="Merriweather" w:eastAsia="Merriweather" w:hAnsi="Merriweather"/><w:i/><w:iCs/><w:color w:val="999999"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>' +
    '<w:t xml:space="preserve">For internal Barespace use only — this page is not part of the signed agreement.</w:t></w:r></w:p>';

  function fieldRow(label, value) {
    var displayVal = value && value.trim() ? toXmlText(value.trim()) : '—';
    return (
      '<w:p><w:pPr><w:spacing w:after="40" w:before="160"/></w:pPr>' +
      '<w:r><w:rPr><w:rFonts w:ascii="Merriweather" w:cs="Merriweather" w:eastAsia="Merriweather" w:hAnsi="Merriweather"/><w:b/><w:bCs/><w:color w:val="07756C"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>' +
      '<w:t xml:space="preserve">' + toXmlText(label) + '</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:spacing w:after="120" w:before="0"/></w:pPr>' +
      '<w:r><w:rPr><w:rFonts w:ascii="Merriweather" w:cs="Merriweather" w:eastAsia="Merriweather" w:hAnsi="Merriweather"/><w:color w:val="333333"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>' +
      '<w:t xml:space="preserve">' + displayVal + '</w:t></w:r></w:p>'
    );
  }

  return heading + note +
    fieldRow('Booking System', bookingSystem) +
    fieldRow('Login Email', loginEmail) +
    fieldRow('Login Password', loginPassword);
}

// ─── Google Drive upload ──────────────────────────────────────────────────────

function uploadAsGoogleDoc(docxBlob, fileName, folderId) {
  var token    = ScriptApp.getOAuthToken();
  var boundary = 'barespace_' + Date.now();

  var metadata = JSON.stringify({
    name:     fileName,
    mimeType: 'application/vnd.google-apps.document',
    parents:  [folderId],
  });

  var metaPart    = '--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + metadata + '\r\n';
  var filePart    = '--' + boundary + '\r\nContent-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document\r\n\r\n';
  var closingPart = '\r\n--' + boundary + '--';

  var bodyBytes = []
    .concat(Utilities.newBlob(metaPart).getBytes())
    .concat(Utilities.newBlob(filePart).getBytes())
    .concat(docxBlob.getBytes())
    .concat(Utilities.newBlob(closingPart).getBytes());

  var resp = UrlFetchApp.fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart',
    {
      method:             'POST',
      contentType:        'multipart/related; boundary=' + boundary,
      headers:            { Authorization: 'Bearer ' + token },
      payload:            Utilities.newBlob(bodyBytes).getBytes(),
      muteHttpExceptions: true,
    }
  );

  var respText = resp.getContentText();
  console.log('Drive upload HTTP ' + resp.getResponseCode() + ': ' + respText.substring(0, 300));
  var result;
  try { result = JSON.parse(respText); } catch (e) {
    throw new Error('Drive upload HTTP ' + resp.getResponseCode() + ': ' + respText.substring(0, 300));
  }
  if (!result.id) throw new Error('Drive upload failed (' + resp.getResponseCode() + '): ' + respText);
  return result.id;
}

// ─── HubSpot helpers ──────────────────────────────────────────────────────────

function safeJsonParse(text, label) {
  try {
    if (!text || (!text.trim().startsWith('{') && !text.trim().startsWith('['))) {
      console.log(label + ' returned non-JSON: ' + text.substring(0, 200));
      return {};
    }
    return JSON.parse(text);
  } catch (e) {
    console.log(label + ' parse error: ' + e.message + ' — body: ' + text.substring(0, 200));
    return {};
  }
}

function fetchDealPeople(dealId, token) {
  var headers = { Authorization: 'Bearer ' + token };
  var ownerName = '', ownerEmail = '', contactName = '';

  try {
    var dealResp = UrlFetchApp.fetch(
      'https://api.hubapi.com/crm/v3/objects/deals/' + dealId + '?properties=hubspot_owner_id',
      { headers: headers, muteHttpExceptions: true }
    );
    var ownerId = ((safeJsonParse(dealResp.getContentText(), 'deal').properties) || {}).hubspot_owner_id || '';
    if (ownerId) {
      var ownerResp = UrlFetchApp.fetch('https://api.hubapi.com/crm/v3/owners/' + ownerId, { headers: headers, muteHttpExceptions: true });
      var od = safeJsonParse(ownerResp.getContentText(), 'owner');
      ownerEmail = od.email || '';
      ownerName  = ((od.firstName || '') + ' ' + (od.lastName || '')).trim();
    }
  } catch (e) { console.log('fetchDealPeople owner error: ' + e.message); }

  try {
    var assocResp = UrlFetchApp.fetch(
      'https://api.hubapi.com/crm/v4/objects/deals/' + dealId + '/associations/contacts',
      { headers: headers, muteHttpExceptions: true }
    );
    var contactIds = ((safeJsonParse(assocResp.getContentText(), 'associations').results) || []).map(function(r) { return r.toObjectId; });
    if (contactIds.length > 0) {
      var cResp  = UrlFetchApp.fetch('https://api.hubapi.com/crm/v3/objects/contacts/' + contactIds[0] + '?properties=firstname,lastname', { headers: headers, muteHttpExceptions: true });
      var cProps = (safeJsonParse(cResp.getContentText(), 'contact').properties) || {};
      contactName = ((cProps.firstname || '') + ' ' + (cProps.lastname || '')).trim();
    }
  } catch (e) { console.log('fetchDealPeople contact error: ' + e.message); }

  return { contactName: contactName, ownerEmail: ownerEmail, ownerName: ownerName };
}

function updateDeal(dealId, token, properties) {
  if (!dealId || !token) return;
  var resp = UrlFetchApp.fetch(
    'https://api.hubapi.com/crm/v3/objects/deals/' + dealId,
    {
      method:             'PATCH',
      headers:            { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload:            JSON.stringify({ properties: properties }),
      muteHttpExceptions: true,
    }
  );
  console.log('updateDeal HTTP ' + resp.getResponseCode());
}

function getAssociatedIds(dealId, objectType, token) {
  try {
    var resp = UrlFetchApp.fetch(
      'https://api.hubapi.com/crm/v4/objects/deals/' + dealId + '/associations/' + objectType,
      { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true }
    );
    return (JSON.parse(resp.getContentText()).results || []).map(function(r) { return r.toObjectId; });
  } catch (e) { return []; }
}

// ─── Signing ──────────────────────────────────────────────────────────────────

function submitSignature(data) {
  var docId            = data.docId;
  var dealId           = data.dealId;
  var printedName      = data.printedName;
  var signatureDataUrl = data.signatureDataUrl;
  var ownerEmail       = data.ownerEmail;
  var contactName      = data.contactName;
  var companyName      = data.companyName;
  var signedAt         = new Date().toLocaleString('en-IE', { timeZone: 'Europe/Dublin' });

  try {
    insertSignatureIntoDoc(docId, signatureDataUrl, printedName, signedAt);
  } catch (sigErr) {
    console.log('insertSignatureIntoDoc failed: ' + sigErr.message);
  }

  var pdfBlob  = DriveApp.getFileById(docId).getAs('application/pdf');
  var safeName = (companyName || contactName || 'Contract').replace(/[^a-zA-Z0-9]/g, '_');
  pdfBlob.setName('Barespace_Contract_' + safeName + '_Signed.pdf');

  var folderId = PropertiesService.getScriptProperties().getProperty('GOOGLE_DRIVE_FOLDER_ID');
  var pdfFile  = DriveApp.getFolderById(folderId).createFile(pdfBlob);
  var pdfUrl   = pdfFile.getUrl();

  var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_PRIVATE_APP_TOKEN');
  if (dealId && token) {
    attachToHubspot(pdfFile.getId(), pdfBlob, dealId, printedName, contactName, companyName, signedAt, pdfUrl, token);
    var sigUpdates = { contract_status: 'Signed', contract_signed_at: signedAt };
    var signedStageId = PropertiesService.getScriptProperties().getProperty('CONTRACT_SIGNED_STAGE_ID') || '';
    if (signedStageId) sigUpdates.dealstage = signedStageId;
    if (data.bookingSystem) sigUpdates.previous_booking_system          = data.bookingSystem;
    if (data.loginEmail)    sigUpdates.previous_booking_system_email    = data.loginEmail;
    if (data.loginPassword) sigUpdates.previous_booking_system_password = data.loginPassword;
    updateDeal(dealId, token, sigUpdates);
  }

  if (ownerEmail) {
    try {
      GmailApp.sendEmail(ownerEmail,
        'Contract Signed \u2014 ' + companyName,
        printedName + ' has signed the Barespace contract for ' + companyName + '.\n\nSigned as: ' + printedName + '\nSigned at: ' + signedAt + '\n\nSigned PDF: ' + pdfUrl
      );
    } catch (e) { console.log('Email failed: ' + e.message); }
  }

  return { success: true };
}

function insertSignatureIntoDoc(docId, signatureDataUrl, printedName, signedAt) {
  var doc  = DocumentApp.openById(docId);
  var body = doc.getBody();
  var base64  = signatureDataUrl.replace('data:image/png;base64,', '');
  var sigBlob = Utilities.newBlob(Utilities.base64Decode(base64), 'image/png', 'signature.png');
  body.appendPageBreak();
  body.appendParagraph('Digital Signature Certificate').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph('This document was electronically signed under the following conditions:');
  body.appendParagraph('Printed name: ' + printedName);
  body.appendParagraph('Signed at: ' + signedAt);
  body.appendParagraph('Signature:');
  var sigImage = body.appendImage(sigBlob);
  sigImage.setWidth(240);
  sigImage.setHeight(90);
  doc.saveAndClose();
}

function attachToHubspot(pdfFileId, pdfBlob, dealId, printedName, contactName, companyName, signedAt, pdfUrl, token) {
  var contactIds = getAssociatedIds(dealId, 'contacts', token);
  var companyIds = getAssociatedIds(dealId, 'companies', token);

  // Upload PDF to HubSpot File Manager so it can be a real attachment
  var hsFileId = null;
  try {
    var uploadResp = UrlFetchApp.fetch('https://api.hubapi.com/files/v3/files', {
      method: 'post',
      headers: { Authorization: 'Bearer ' + token },
      payload: {
        file:       pdfBlob,
        fileName:   pdfBlob.getName(),
        options:    '{"access":"PRIVATE","overwriteExisting":false}',
        folderPath: '/barespace-contracts',
      },
      muteHttpExceptions: true,
    });
    var uploadResult = JSON.parse(uploadResp.getContentText());
    hsFileId = uploadResult.id || null;
    console.log('HubSpot file upload result: ' + uploadResp.getContentText());
  } catch (e) {
    console.log('HubSpot file upload failed: ' + e.message);
  }

  // Create note via v1 Engagements API (supports file attachments; v3 Notes API does not)
  var noteBody = 'Signed Barespace Contract \u2014 ' + printedName + ' \u2014 ' + signedAt;
  if (!hsFileId) noteBody += '\n\nSigned PDF (Google Drive): ' + pdfUrl;

  var engagementPayload = {
    engagement: { active: true, type: 'NOTE', timestamp: new Date().getTime() },
    associations: {
      dealIds:    [Number(dealId)],
      contactIds: contactIds.map(Number),
      companyIds: companyIds.map(Number),
    },
    metadata: { body: noteBody },
  };
  if (hsFileId) engagementPayload.attachments = [{ id: hsFileId }];

  var engResp = UrlFetchApp.fetch('https://api.hubapi.com/engagements/v1/engagements', {
    method: 'post',
    headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
    payload: JSON.stringify(engagementPayload),
    muteHttpExceptions: true,
  });
  console.log('HubSpot engagement result: ' + engResp.getContentText());
}

// ─── Helpers ──────────────────────────────────────────────────────────────────

function escapeHtml(str) {
  return String(str || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function escapeJs(str) {
  return String(str || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/"/g, '\\"').replace(/\n/g, '\\n').replace(/\r/g, '\\r');
}

// ─── One-time setup ───────────────────────────────────────────────────────────

function setup() {
  var existing = PropertiesService.getScriptProperties().getProperty('GOOGLE_DRIVE_FOLDER_ID');
  if (existing) { console.log('Folder already configured: ' + existing); return; }
  var folder = DriveApp.createFolder('Barespace Contracts V2');
  PropertiesService.getScriptProperties().setProperty('GOOGLE_DRIVE_FOLDER_ID', folder.getId());
  console.log('Created folder. ID: ' + folder.getId());
}

function authorise() { DocumentApp.openById('dummy_id_ok_to_fail'); }

// ─── HTML: Signing page ───────────────────────────────────────────────────────

function buildSigningPage(p) {
  var docId       = p.docId       || '';
  var dealId      = p.dealId      || '';
  var ownerEmail  = p.ownerEmail  || '';
  var contactName = p.contactName || '';
  var companyName = p.companyName || '';
  var embedUrl    = 'https://docs.google.com/document/d/' + docId + '/preview?embedded=true';
  var isUpsell    = p.upsell === '1';

  return '<!DOCTYPE html><html><head>' +
    '<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<title>Barespace Subscription Agreement</title>' +
    '<style>' +
      '*{box-sizing:border-box;margin:0;padding:0}' +
      'body{font-family:"Helvetica Neue",Arial,sans-serif;background:#f4f6f4;min-height:100vh}' +
      '.header{background:#fff;border-bottom:1px solid #e8ebe8;padding:16px 24px;display:flex;align-items:center;justify-content:space-between;position:sticky;top:0;z-index:10}' +
      '.logo{font-size:18px;font-weight:700;color:#07756C;letter-spacing:.04em}' +
      '.header-tag{font-size:13px;color:#888}' +
      '.doc-wrap{background:#fff;margin:24px auto;max-width:860px;border-radius:12px;overflow:hidden;box-shadow:0 2px 16px rgba(0,0,0,.07)}' +
      '.doc-wrap iframe{width:100%;height:72vh;border:none;display:block}' +
      '.sign-wrap{max-width:860px;margin:0 auto 48px;background:#fff;border-radius:12px;padding:36px;box-shadow:0 2px 16px rgba(0,0,0,.07)}' +
      '.sign-wrap h2{font-size:18px;color:#111;margin-bottom:8px}' +
      '.sub{font-size:14px;color:#777;margin-bottom:28px;line-height:1.6}' +
      '.divider{height:1px;background:#eee;margin:24px 0}' +
      'label{display:block;font-size:13px;font-weight:600;color:#333;margin-bottom:6px}' +
      'input[type=text]{width:100%;padding:12px;border:1.5px solid #ddd;border-radius:8px;font-size:15px;margin-bottom:24px}' +
      'input[type=text]:focus{outline:none;border-color:#07756C}' +
      'select{width:100%;padding:12px;border:1.5px solid #ddd;border-radius:8px;font-size:15px;margin-bottom:24px;background:#fff;-webkit-appearance:none;appearance:none}' +
      'select:focus{outline:none;border-color:#07756C}' +
      '.onboarding-title{font-size:15px;font-weight:700;color:#111;margin-bottom:4px}' +
      '.onboarding-note{font-size:13px;color:#999;margin-bottom:20px;line-height:1.5}' +
      '.sig-label-row{display:flex;justify-content:space-between;align-items:center;margin-bottom:6px}' +
      '.sig-label-row label{margin:0}' +
      '.clear-btn{background:none;border:none;color:#07756C;font-size:13px;cursor:pointer;text-decoration:underline}' +
      '.sig-hint{font-size:12px;color:#aaa;margin-bottom:8px}' +
      '#sigCanvas{width:100%;height:160px;border:1.5px dashed #ccc;border-radius:8px;cursor:crosshair;touch-action:none;background:#fafafa;display:block}' +
      '#sigCanvas.active{border:1.5px solid #07756C;background:#fff}' +
      '.agree{display:flex;gap:12px;align-items:flex-start;margin:24px 0 28px}' +
      '.agree input{margin-top:2px;flex-shrink:0;width:16px;height:16px;accent-color:#07756C}' +
      '.agree span{font-size:14px;color:#555;line-height:1.6}' +
      '.submit-btn{width:100%;padding:16px;background:#07756C;color:#fff;border:none;border-radius:8px;font-size:16px;font-weight:600;cursor:pointer}' +
      '.submit-btn:disabled{background:#ccc;cursor:not-allowed}' +
      '#success{display:none;text-align:center;padding:48px 0}' +
      '#success h2{color:#07756C;font-size:22px;margin-bottom:12px}' +
      '#success p{color:#666;font-size:15px;line-height:1.6}' +
    '</style></head><body>' +
    '<div class="header"><span class="logo">BARESPACE</span><span class="header-tag">Subscription Agreement</span></div>' +
    '<div class="doc-wrap"><iframe src="' + embedUrl + '" allowfullscreen></iframe></div>' +
    '<div class="sign-wrap"><div id="form-section">' +
      '<h2>Sign this Agreement</h2>' +
      '<p class="sub">Scroll through the contract above before signing. By completing the fields below you are electronically signing and agreeing to the terms of your Barespace Subscription Agreement.</p>' +
      '<div class="divider"></div>' +
      '<label for="printedName">Print Full Name</label>' +
      '<input type="text" id="printedName" placeholder="Your full name" autocomplete="name">' +
      '<div class="sig-label-row"><label>Draw Signature</label><button class="clear-btn" onclick="clearSig()">Clear</button></div>' +
      '<p class="sig-hint">Use your mouse or finger to sign below</p>' +
      '<canvas id="sigCanvas"></canvas>' +
      '<div class="agree"><input type="checkbox" id="agree"><span>I confirm I have read this agreement in full and agree to be bound by its terms.</span></div>' +
      (isUpsell ? '' :
      '<div class="divider"></div>' +
      '<p class="onboarding-title">Your Current Booking System</p>' +
      '<p class="onboarding-note">To help set up your Barespace account, please provide your current booking system login details. This information is shared securely with your onboarding team only.</p>' +
      '<div class="agree" style="margin-bottom:16px"><input type="checkbox" id="skipBS" onchange="toggleSkipBS()"><span>I don\'t currently use a booking system</span></div>' +
      '<div id="bsFields">') +
      (isUpsell ? '' :
      '<label for="bsSelect">Booking System</label>' +
      '<select id="bsSelect" onchange="onBsChange()"><option value="">Select your booking system...</option>' +
        '<option>Phorest</option><option>Fresha</option><option>Treatwell Connect</option>' +
        '<option>SalonIQ</option><option>Shortcuts</option><option>Acuity</option>' +
        '<option>Booksy</option><option>Resurva</option><option>Timely</option>' +
        '<option>HeyGoldie</option><option>Book in Beautiful</option><option>Pen &amp; Paper</option>' +
        '<option>Other</option>' +
      '</select>' +
      '<div id="bsCreds">' +
      '<label for="bsEmail">Login Email</label>' +
      '<input type="text" id="bsEmail" oninput="check()" placeholder="Email used to log in">' +
      '<label for="bsPassword">Login Password</label>' +
      '<input type="text" id="bsPassword" oninput="check()" placeholder="Password">' +
      '</div>' +
      '</div>') +
      '<button class="submit-btn" id="submitBtn" onclick="submit_()" disabled>Sign &amp; Submit</button>' +
    '</div>' +
    '<div id="success"><h2>Agreement Signed</h2><p>Thank you' + (contactName ? ', ' + escapeHtml(contactName) : '') + '. Your signed contract has been recorded.<br>Your Barespace representative will be in touch shortly.</p></div>' +
    '</div>' +
    '<script>' +
      'var _meta={docId:"' + escapeJs(docId) + '",dealId:"' + escapeJs(dealId) + '",ownerEmail:"' + escapeJs(ownerEmail) + '",contactName:"' + escapeJs(contactName) + '",companyName:"' + escapeJs(companyName) + '"};' +
      'var canvas=document.getElementById("sigCanvas");var ctx=canvas.getContext("2d");var drawing=false,hasSigned=false;' +
      'function resizeCanvas(){var r=canvas.getBoundingClientRect(),dpr=window.devicePixelRatio||1;canvas.width=r.width*dpr;canvas.height=r.height*dpr;ctx.scale(dpr,dpr);ctx.strokeStyle="#111";ctx.lineWidth=2.5;ctx.lineCap="round";ctx.lineJoin="round";}' +
      'resizeCanvas();window.addEventListener("resize",resizeCanvas);' +
      'function pos(e){var r=canvas.getBoundingClientRect(),s=e.touches?e.touches[0]:e;return{x:s.clientX-r.left,y:s.clientY-r.top};}' +
      'canvas.addEventListener("mousedown",function(e){drawing=true;var p=pos(e);ctx.beginPath();ctx.moveTo(p.x,p.y);});' +
      'canvas.addEventListener("mousemove",function(e){if(!drawing)return;var p=pos(e);ctx.lineTo(p.x,p.y);ctx.stroke();mark();});' +
      'canvas.addEventListener("mouseup",function(){drawing=false;});' +
      'canvas.addEventListener("mouseleave",function(){drawing=false;});' +
      'canvas.addEventListener("touchstart",function(e){e.preventDefault();drawing=true;var p=pos(e);ctx.beginPath();ctx.moveTo(p.x,p.y);},{passive:false});' +
      'canvas.addEventListener("touchmove",function(e){e.preventDefault();if(!drawing)return;var p=pos(e);ctx.lineTo(p.x,p.y);ctx.stroke();mark();},{passive:false});' +
      'canvas.addEventListener("touchend",function(){drawing=false;});' +
      'function mark(){if(!hasSigned){hasSigned=true;canvas.classList.add("active");}check();}' +
      'function clearSig(){ctx.clearRect(0,0,canvas.width,canvas.height);hasSigned=false;canvas.classList.remove("active");resizeCanvas();check();}' +
      'var agree=document.getElementById("agree"),nameInput=document.getElementById("printedName"),btn=document.getElementById("submitBtn");' +
      'var _isUpsell=' + (isUpsell ? 'true' : 'false') + ';' +
      'function noCreds(){if(_isUpsell)return true;var skip=document.getElementById("skipBS").checked;var sel=document.getElementById("bsSelect").value;return skip||sel==="Pen & Paper";}' +
      'function toggleSkipBS(){var skip=document.getElementById("skipBS").checked;document.getElementById("bsFields").style.display=skip?"none":"block";document.getElementById("bsCreds").style.display=noCreds()?"none":"block";check();}' +
      'function onBsChange(){document.getElementById("bsCreds").style.display=noCreds()?"none":"block";check();}' +
      'function check(){var bsOk=_isUpsell||(function(){var sel=document.getElementById("bsSelect").value;var nc=noCreds();return document.getElementById("skipBS").checked||(sel!==""&&(nc||(document.getElementById("bsEmail").value.trim()!==""&&document.getElementById("bsPassword").value.trim()!=="")));})();btn.disabled=!(agree.checked&&nameInput.value.trim().length>1&&hasSigned&&bsOk);}' +
      'agree.addEventListener("change",check);nameInput.addEventListener("input",check);' +
      'function submit_(){btn.disabled=true;btn.textContent="Submitting\u2026";' +
        'var bsVal="",bsEmail="",bsPassword="";' +
        'if(!_isUpsell){var skipBS=document.getElementById("skipBS").checked;var bsSel=document.getElementById("bsSelect").value;bsVal=skipBS?"Pen & Paper":bsSel;var nc=noCreds();bsEmail=nc?"":document.getElementById("bsEmail").value.trim();bsPassword=nc?"":document.getElementById("bsPassword").value.trim();}' +
        'google.script.run.withSuccessHandler(function(r){if(r&&r.success){document.getElementById("form-section").style.display="none";document.getElementById("success").style.display="block";}else{btn.disabled=false;btn.textContent="Sign & Submit";alert("Something went wrong. Please try again.");}})' +
        '.withFailureHandler(function(err){btn.disabled=false;btn.textContent="Sign & Submit";alert("Error: "+(err.message||err));})'  +
        '.submitSignature({printedName:nameInput.value.trim(),signatureDataUrl:canvas.toDataURL("image/png"),docId:_meta.docId,dealId:_meta.dealId,ownerEmail:_meta.ownerEmail,contactName:_meta.contactName,companyName:_meta.companyName,bookingSystem:bsVal,loginEmail:bsEmail,loginPassword:bsPassword});' +
      '}' +
      // Fire view notification on first real scroll — bots don't scroll so WhatsApp previews are ignored
      'var _notified=false;window.addEventListener("scroll",function(){if(!_notified){_notified=true;google.script.run.sendViewNotification(_meta.ownerEmail,_meta.companyName,_meta.contactName);}},{passive:true});' +
    '</script></body></html>';
}
