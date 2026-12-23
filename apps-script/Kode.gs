// =============================================================
//  RDS Treningslogg – Kode.gs (tjeneren bak nettsiden)
//  Pålogging: Firebase med Google. Hvem som slipper inn, styres av
//  fanen «Tilgang» i regnearket. Ingen passord ligger i koden.
// =============================================================

const KONFIG = {
  // Nettsidens config.js. Firebase-nøkkelen leses derfra, så den bare står ett sted.
  CONFIG_URL: 'https://romerike-rds.github.io/logg/config.js',
  FIREBASE_PROJECT_ID: 'logg-5c57b',
  NETTSIDE: 'https://romerike-rds.github.io/logg/',
  // Hit sendes forespørsler om tilgang. Bare denne kontoen kan godkjenne andre.
  KONTAKT: 'romerike@dssn.no',
  // ID-en til treningsloggen ligger som skriptegenskapen LOGG_ID
  // (Prosjektinnstillinger), ikke her, fordi denne filen er offentlig.
  TILGANG_ARK: 'Tilgang',
  MAKS_VENTENDE: 50, // stopper søppelforespørsler
  KLUBB: 'Romerike Dynamiske Sportsskyttere',
  KORTNAVN: 'RDS',
  TIDSSONE: 'Europe/Oslo',
  GODKJENNER_ARK: 'Godkjennere',
  BESTILLING_ARK: 'Bestillinger',
  EPOST_RESERVE: 10, // e-poster per døgn som holdes av til tilgang og signerte logger
};

// Kolonnene finnes via overskriften, så rekkefølgen i arket er fri.
const KOLONNER = {
  tidsmerke:    /^(tidsmerke|tidsstempel|timestamp)/i,
  dato:         /^(dato|treningsdato)/i,
  epost:        /^e-?post/i,
  fornavn:      /^fornavn/i,
  etternavn:    /^etternavn/i,
  treningsform: /^(treningsform|type trening)/i,
  ansvarlig:    /^(ansvarlig|skytebaneleder|skyteleder|standplassleder)/i,
  bane:         /^(skytebane|bane)(?!leder)/i,
  vaapen:       /^(våpen|våpentype)/i,
  kaliber:      /^(kaliber|ammunisjon)/i,
  antallSkudd:  /^(antall skudd|skudd)/i,
  andreMomenter: /^andre momenter/i,
};

// Kjøres ÉN gang fra editoren. Lager fanene «Tilgang» og
// «Godkjennere», og et registreringsskjema dersom regnearket ikke allerede har en treningslogg.
function settOpp() {
  const bok = hentBok_(true);
  console.log('Regneark: ' + bok.getUrl());
  if (!bok.getSheetByName(KONFIG.TILGANG_ARK)) {
    const t = bok.insertSheet(KONFIG.TILGANG_ARK);
    t.getRange(1, 1, 1, 5).setValues([['Google-konto', 'Navn', 'Status', 'Dato', 'Melding']]).setFontWeight('bold');
    t.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList([STATUS.SOKT, STATUS.GODKJENT, STATUS.AVVIST], true).build());
    // Den som kjører oppsettet, får tilgang som første bruker.
    t.getRange(2, 1, 1, 4).setValues([[Session.getEffectiveUser().getEmail(), 'Administrator', STATUS.GODKJENT, new Date()]]);
    t.setFrozenRows(1);
  }
  if (!bok.getSheetByName(KONFIG.GODKJENNER_ARK)) {
    const g = bok.insertSheet(KONFIG.GODKJENNER_ARK);
    g.getRange(1, 1, 1, 4).setValues([['Rolle', 'Navn', 'Telefon', 'E-post']]).setFontWeight('bold');
    g.getRange('C:C').setNumberFormat('@');
    g.setFrozenRows(1);
  }
  if (finnLoggArk_(hentLoggBok_())) {
    console.log('Fant eksisterende treningslogg. Nytt skjema er ikke laget.');
    return;
  }
  const skjema = FormApp.create(KONFIG.KORTNAVN + ' – Organisert treningslogg');
  const tekst = tittel => skjema.addTextItem().setTitle(tittel).setRequired(true);
  skjema.addDateItem().setTitle('Dato for trening').setRequired(true);
  tekst('Fornavn');
  tekst('Etternavn');
  skjema.addMultipleChoiceItem().setTitle('Treningsform').setRequired(true)
    .setChoiceValues(['Organisert trening', 'Stevne', 'Kurs']).showOtherOption(true);
  tekst('Ansvarlig skytebaneleder');
  tekst('Skytebane');
  skjema.addMultipleChoiceItem().setTitle('Våpen').setRequired(true)
    .setChoiceValues(['Pistol', 'Revolver', 'PCC', 'Rifle', 'Hagle']);
  tekst('Kaliber');
  skjema.addTextItem().setTitle('Antall skudd').setRequired(true)
    .setValidation(FormApp.createTextValidation().requireWholeNumber().build());
  skjema.setDestination(FormApp.DestinationType.SPREADSHEET, bok.getId());
  console.log('Skjema til medlemmene: ' + skjema.getPublishedUrl());
}

const STATUS = { SOKT: 'Søkt', GODKJENT: 'Godkjent', AVVIST: 'Avvist' };

// Alle kall fra nettsiden kommer hit. Uten gyldig pålogging OG status
// «Godkjent» i fanen Tilgang sendes ingen treningsdata ut.
function doPost(e) {
  try {
    const inn = JSON.parse(e.postData.contents);
    if (inn.handling === 'bestill') return svar_(bestill_(inn.epost, inn.type, inn.signert === true));
    const bruker = verifiser_(inn.token);
    if (inn.handling === 'sok') return svar_(sokOmTilgang_(bruker, inn.navn, inn.melding));
    const status = finnStatus_(hentTilgangsArk_(), bruker.epost).status;
    if (status !== STATUS.GODKJENT) return svar_({ feil: 'INGEN_TILGANG', status: status });
    if (inn.handling === 'tilgang') return svar_(styrTilgang_(bruker, inn.konto, inn.nyStatus));
    if (inn.handling === 'bestillinger') return svar_(hentBestillinger_(bruker));
    if (inn.handling === 'svarBestilling') return svar_(svarBestilling_(bruker, inn.id, inn.pdf));
    if (inn.handling === 'sendLogg') return svar_(sendTilSkytter_(inn.navn, inn.type, inn.epost, inn.pdf));
    return svar_(hentTreningsdata_(bruker.epost));
  } catch (err) {
    console.error(err);
    return svar_({ feil: err.message === 'UGYLDIG_PALOGGING' ? err.message : 'SERVERFEIL' });
  }
}

function svar_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Google kontrollerer signatur og utløp. Deretter kontrollerer vi at
// påloggingen gjelder vårt prosjekt og er gjort med en Google-konto.
function verifiser_(token) {
  const ugyldig = () => new Error('UGYLDIG_PALOGGING');
  if (typeof token !== 'string' || token.split('.').length !== 3) throw ugyldig();
  const res = UrlFetchApp.fetch(
    'https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=' + encodeURIComponent(hentNokkel_()),
    { method: 'post', contentType: 'application/json', payload: JSON.stringify({ idToken: token }), muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) {
    console.warn('Firebase avviste påloggingen: ' + res.getContentText().slice(0, 300));
    throw ugyldig();
  }
  const konto = (JSON.parse(res.getContentText()).users || [])[0];
  const krav = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(token.split('.')[1])).getDataAsString());
  if (!konto || konto.disabled || krav.sub !== konto.localId ||
      krav.aud !== KONFIG.FIREBASE_PROJECT_ID ||
      krav.iss !== 'https://securetoken.google.com/' + KONFIG.FIREBASE_PROJECT_ID ||
      !krav.firebase || krav.firebase.sign_in_provider !== 'google.com' ||
      krav.email_verified !== true || !krav.email) throw ugyldig();
  return { epost: krav.email.toLowerCase() };
}

// Nøkkelen er ikke hemmelig. Prosjekt-ID-en står fast i KONFIG, så en
// endret config.js kan ikke få pålogginger fra andre prosjekter godkjent.
function hentNokkel_() {
  const buffer = CacheService.getScriptCache();
  const lagret = buffer.get('nokkel');
  if (lagret) return lagret;
  const treff = UrlFetchApp.fetch(KONFIG.CONFIG_URL).getContentText().match(/apiKey:\s*'([^']+)'/);
  if (!treff) throw new Error('Fant ikke apiKey i config.js.');
  buffer.put('nokkel', treff[1], 21600);
  return treff[1];
}

function hentTilgangsArk_() {
  const ark = hentBok_().getSheetByName(KONFIG.TILGANG_ARK);
  if (!ark) throw new Error('Fanen Tilgang mangler. Kjør settOpp.');
  return ark;
}

function finnStatus_(ark, epost) {
  const rader = ark.getDataRange().getValues().slice(1);
  const treff = rader.find(r => String(r[0]).trim().toLowerCase() === epost);
  return { status: treff ? String(treff[2]).trim() : '', ventende: rader.filter(r => r[2] === STATUS.SOKT).length };
}

function sokOmTilgang_(bruker, navn, melding) {
  // Fjern linjeskift, og hindre at teksten tolkes som formel i arket.
  const rens = (t, maks) => String(t || '').replace(/\s+/g, ' ').trim().slice(0, maks);
  const navnet = rens(navn, 80), teksten = rens(melding, 300);
  if (!navnet) return { feil: 'MANGLER_NAVN' };
  const lås = LockService.getScriptLock();
  lås.waitLock(10000);
  try {
    const ark = hentTilgangsArk_();
    const nå = finnStatus_(ark, bruker.epost);
    if (nå.status) return { status: nå.status }; // én forespørsel per konto
    if (nå.ventende >= KONFIG.MAKS_VENTENDE) return { feil: 'FULLT' };
    const trygg = t => /^[=+\-@]/.test(t) ? "'" + t : t;
    ark.appendRow([bruker.epost, trygg(navnet), STATUS.SOKT, new Date(), trygg(teksten)]);
    SpreadsheetApp.flush();
  } finally {
    lås.releaseLock();
  }
  try {
    MailApp.sendEmail({
      to: KONFIG.KONTAKT,
      replyTo: bruker.epost,
      subject: KONFIG.KORTNAVN + ' treningslogg: forespørsel om tilgang',
      body: 'Navn: ' + navnet + '\nGoogle-konto: ' + bruker.epost + '\nMelding: ' + (teksten || '-') +
        '\n\nFor å svare: logg inn med ' + KONFIG.KONTAKT + ' og trykk «Tilganger».\n' + KONFIG.NETTSIDE,
    });
  } catch (err) {
    console.error(err); // forespørselen ligger uansett i arket
    return { status: STATUS.SOKT, epostFeilet: true };
  }
  return { status: STATUS.SOKT };
}

// Viser tilgangslisten og endrer status. Bare for klubbens egen konto.
function styrTilgang_(bruker, konto, nyStatus) {
  if (bruker.epost !== KONFIG.KONTAKT) return { feil: 'INGEN_TILGANG' };
  const lås = LockService.getScriptLock();
  lås.waitLock(10000);
  try {
    const ark = hentTilgangsArk_();
    const rader = ark.getDataRange().getValues();
    const adr = r => String(r[0]).trim().toLowerCase();
    if (konto) {
      const i = rader.findIndex((r, n) => n > 0 && adr(r) === konto);
      if (i < 1 || konto === KONFIG.KONTAKT || ![STATUS.GODKJENT, STATUS.AVVIST].includes(nyStatus)) return { feil: 'UGYLDIG_ENDRING' };
      ark.getRange(i + 1, 3).setValue(nyStatus);
      SpreadsheetApp.flush();
      rader[i][2] = nyStatus;
    }
    return { tilganger: rader.slice(1).filter(r => r[0] && adr(r) !== KONFIG.KONTAKT)
      .map(r => ({ konto: adr(r), navn: String(r[1]), status: String(r[2]).trim(), melding: String(r[4] || '') })) };
  } finally {
    lås.releaseLock();
  }
}

function hentTreningsdata_(epost) {
  const bok = hentBok_();
  const logg = lesLogg_();
  return {
    klubb: KONFIG.KLUBB,
    kortnavn: KONFIG.KORTNAVN,
    bruker: epost,
    admin: epost === KONFIG.KONTAKT,
    godkjennere: hentGodkjennere_(bok),
    kolonner: logg.kolonner,
    rader: logg.rader.map(utenEpost_),
  };
}

// ── Hjelpere ──────────────────────────────────────────────────
// Treningsloggen kan ligge i et eget regneark. Tilgang og godkjennere
// ligger alltid i skriptets eget, så de som fører loggen, ikke styrer tilgangen.
function hentLoggBok_() {
  const id = PropertiesService.getScriptProperties().getProperty('LOGG_ID');
  return id ? SpreadsheetApp.openById(id) : hentBok_();
}

function hentBok_(lagNytt) {
  const aktiv = SpreadsheetApp.getActiveSpreadsheet();
  if (aktiv) return aktiv;
  const lager = PropertiesService.getScriptProperties();
  const id = lager.getProperty('ARK_ID');
  if (id) return SpreadsheetApp.openById(id);
  if (!lagNytt) throw new Error('Regneark mangler. Kjør settOpp.');
  const ny = SpreadsheetApp.create(KONFIG.KORTNAVN + ' treningslogg');
  lager.setProperty('ARK_ID', ny.getId());
  return ny;
}

function finnKolonner_(overskrifter) {
  const idx = {};
  Object.keys(KOLONNER).forEach(navn => {
    const i = overskrifter.findIndex(o => KOLONNER[navn].test(String(o).trim()));
    if (i !== -1) idx[navn] = i;
  });
  return idx;
}

function finnLoggArk_(bok) {
  return bok.getSheets().find(ark => {
    if (ark.getLastColumn() === 0) return false;
    const idx = finnKolonner_(ark.getRange(1, 1, 1, ark.getLastColumn()).getValues()[0]);
    return idx.tidsmerke !== undefined && idx.fornavn !== undefined && idx.etternavn !== undefined;
  });
}

function hentGodkjennere_(bok) {
  const ark = bok.getSheetByName(KONFIG.GODKJENNER_ARK);
  if (!ark) return [];
  return ark.getDataRange().getValues().slice(1)
    .filter(r => r[1])
    .map(r => ({ rolle: String(r[0]), navn: String(r[1]), tlf: String(r[2] || ''), epost: String(r[3] || '') }));
}

function isoDato_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, KONFIG.TIDSSONE, 'yyyy-MM-dd');
  }
  const s = String(v || '');
  const no = s.match(/(\d{1,2})\.(\d{1,2})\.(\d{4})/);
  if (no) return no[3] + '-' + no[2].padStart(2, '0') + '-' + no[1].padStart(2, '0');
  const iso = s.match(/\d{4}-\d{2}-\d{2}/);
  return iso ? iso[0] : '';
}

// ── Logg på e-post ───────────────────────────────────────────
// Den som bestiller, er ikke pålogget. PDF-en går derfor bare til adressen som
// står på treningene i loggen, og svaret røper aldri om adressen finnes der.
const SOKNAD = {
  alle:  { navn: 'Hele loggen' },
  hand:  { navn: 'Håndvåpensøknad', vaapen: /pistol|revolver|pcc/i, dager: 179 },
  rifle: { navn: 'Riflesøknad', vaapen: /rifle/i, dager: 729 },
};
const BESTILT = { VENTER: 'Venter', SENDT: 'Sendt', AVSLATT: 'Avslått' };

function lesLogg_() {
  const ark = finnLoggArk_(hentLoggBok_());
  if (!ark) {
    throw new Error('Fant ingen fane med kolonnene Tidsmerke, Fornavn og Etternavn.');
  }
  const verdier = ark.getDataRange().getValues();
  const idx = finnKolonner_(verdier[0]);
  const rader = verdier.slice(1)
    .filter(r => r[idx.fornavn] || r[idx.etternavn])
    .map(r => {
      const felt = navn => idx[navn] === undefined ? '' : String(r[idx[navn]]).trim();
      const treningsdato = idx.dato === undefined ? '' : r[idx.dato];
      return {
        dato:         isoDato_(treningsdato || r[idx.tidsmerke]),
        epost:        felt('epost').toLowerCase(),
        fornavn:      felt('fornavn'),
        etternavn:    felt('etternavn'),
        treningsform: felt('treningsform'),
        ansvarlig:    felt('ansvarlig'),
        bane:         felt('bane'),
        vaapen:       felt('vaapen'),
        kaliber:      felt('kaliber'),
        antallSkudd:  felt('antallSkudd'),
        andreMomenter: felt('andreMomenter'),
      };
    })
    .sort((a, b) => b.dato.localeCompare(a.dato));

  return { kolonner: Object.keys(idx).filter(k => k !== 'epost'), rader: rader };
}

function utenEpost_(r) {
  const kopi = Object.assign({}, r);
  delete kopi.epost;
  return kopi;
}

function velgRader_(rader, epost, type) {
  const s = SOKNAD[type];
  const fra = s.dager ? Utilities.formatDate(new Date(Date.now() - s.dager * 864e5), KONFIG.TIDSSONE, 'yyyy-MM-dd') : '';
  return rader.filter(r => r.epost === epost && r.dato >= fra && (!s.vaapen || !r.vaapen || s.vaapen.test(r.vaapen)));
}

function bestill_(epost, type, signert) {
  const start = Date.now();
  const adr = String(epost || '').trim().toLowerCase();
  if (adr.length > 120 || !/^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>"]+$/.test(adr) || !Object.prototype.hasOwnProperty.call(SOKNAD, type)) return { feil: 'UGYLDIG_BESTILLING' };
  if (MailApp.getRemainingDailyQuota() <= KONFIG.EPOST_RESERVE) return { feil: 'FULLT' };
  try {
    // Samme bestilling behandles høyst én gang i timen
    const nokkel = 'best:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, [adr, type, signert].join('|')));
    const buffer = CacheService.getScriptCache();
    if (!buffer.get(nokkel)) {
      buffer.put(nokkel, '1', 3600);
      const rader = velgRader_(lesLogg_().rader, adr, type);
      if (rader.length) {
        if (signert) registrerBestilling_(adr, rader[0].fornavn + ' ' + rader[0].etternavn, type);
        else sendLogg_(adr, type, lagPdf_(rader, type), 'Loggen er ikke signert. Trenger du den til en søknad, kan du be om signert logg på nettsiden.');
      }
    }
  } catch (err) {
    console.error(err); // vises ikke utad, for da ville svaret røpe at adressen finnes
  }
  Utilities.sleep(Math.max(0, 9000 - (Date.now() - start))); // lik svartid enten adressen finnes eller ikke
  return { ok: true };
}

function bestillingsArk_() {
  const bok = hentBok_();
  let ark = bok.getSheetByName(KONFIG.BESTILLING_ARK);
  if (!ark) {
    ark = bok.insertSheet(KONFIG.BESTILLING_ARK);
    ark.appendRow(['Id', 'Bestilt', 'E-post', 'Navn', 'Type', 'Status', 'Behandlet av', 'Behandlet']);
    ark.setFrozenRows(1);
  }
  return ark;
}

function registrerBestilling_(adr, navn, type) {
  const lås = LockService.getScriptLock();
  lås.waitLock(10000);
  try {
    const ark = bestillingsArk_();
    if (ark.getDataRange().getValues().some(r => r[2] === adr && r[4] === type && r[5] === BESTILT.VENTER)) return;
    ark.appendRow([Utilities.getUuid(), new Date(), adr, /^[=+\-@]/.test(navn) ? "'" + navn : navn, type, BESTILT.VENTER, '', '']);
    SpreadsheetApp.flush();
  } finally {
    lås.releaseLock();
  }
  MailApp.sendEmail({
    to: KONFIG.KONTAKT,
    subject: KONFIG.KORTNAVN + ' treningslogg: logg til signering',
    body: navn + ' ber om signert logg (' + SOKNAD[type].navn + ').\n\nLogg inn med ' + KONFIG.KONTAKT +
      ' og trykk «Til signering».\n' + KONFIG.NETTSIDE,
  });
}

// Signere kan klubbens konto og kontoer med e-post i fanen Godkjennere.
function kanSignere_(epost) {
  return epost === KONFIG.KONTAKT || hentGodkjennere_(hentBok_()).some(g => g.epost.trim().toLowerCase() === epost);
}

function hentBestillinger_(bruker) {
  if (!kanSignere_(bruker.epost)) return { feil: 'INGEN_TILGANG' };
  const venter = bestillingsArk_().getDataRange().getValues().slice(1).filter(r => r[5] === BESTILT.VENTER);
  const rader = venter.length ? lesLogg_().rader : [];
  return { bestillinger: venter.map(r => ({
    id: r[0], bestilt: isoDato_(r[1]), epost: r[2], navn: r[3], type: r[4], rader: velgRader_(rader, r[2], r[4]).map(utenEpost_),
  })) };
}

// Med pdf: send den signerte loggen. Uten pdf: avslå.
function svarBestilling_(bruker, id, pdf) {
  if (!kanSignere_(bruker.epost)) return { feil: 'INGEN_TILGANG' };
  const lås = LockService.getScriptLock();
  lås.waitLock(20000);
  try {
    const ark = bestillingsArk_();
    const rader = ark.getDataRange().getValues();
    const i = rader.findIndex((r, n) => n > 0 && r[0] === id && r[5] === BESTILT.VENTER);
    if (i < 1) return { feil: 'ALLEREDE_BEHANDLET' };
    const adr = rader[i][2], type = rader[i][4];
    if (pdf) {
      if (typeof pdf !== 'string' || pdf.length > 8e6 || pdf.indexOf('JVBERi0') !== 0) return { feil: 'UGYLDIG_PDF' };
      sendLogg_(adr, type, Utilities.newBlob(Utilities.base64Decode(pdf), 'application/pdf'), 'Loggen er kontrollert og signert av klubben.');
    } else {
      MailApp.sendEmail({ to: adr, name: KONFIG.KLUBB, replyTo: KONFIG.KONTAKT, subject: KONFIG.KORTNAVN + ' treningslogg: ikke signert',
        body: 'Hei!\n\nKlubben kunne ikke signere treningsloggen du ba om (' + SOKNAD[type].navn + '). Svar på denne e-posten hvis du har spørsmål.\n\nHilsen ' + KONFIG.KLUBB });
    }
    ark.getRange(i + 1, 6).setValue(pdf ? BESTILT.SENDT : BESTILT.AVSLATT);
    ark.getRange(i + 1, 7).setValue(bruker.epost);
    ark.getRange(i + 1, 8).setValue(new Date());
    return { ok: true };
  } finally {
    lås.releaseLock();
  }
}

// «Send på e-post» ved siden av «Lag PDF». Adressen hentes fra skyttens siste
// registrering i skjemaet. Uten pdf: svar med adressen, så den kan bekreftes først.
function sendTilSkytter_(navn, type, epost, pdf) {
  if (!Array.isArray(navn) || !navn.length || navn.length > 20 || !Object.prototype.hasOwnProperty.call(SOKNAD, type)) return { feil: 'UGYLDIG_BESTILLING' };
  const norm = t => String(t).toLowerCase().replace(/\s+/g, ' ').trim();
  const rader = lesLogg_().rader; // nyeste først
  const adresser = navn.map(n => (rader.find(r => r.epost && norm(r.fornavn + ' ' + r.etternavn) === norm(n)) || { epost: '' }).epost);
  const ulike = adresser.filter((a, i) => a && adresser.indexOf(a) === i);
  if (ulike.length > 1) return { feil: 'FLERE_SKYTTERE' };
  if (!ulike.length || adresser.includes('')) return { feil: 'MANGLER_EPOST' };
  if (!pdf) return { epost: ulike[0] };
  if (epost !== ulike[0]) return { feil: 'UGYLDIG_BESTILLING' };
  if (typeof pdf !== 'string' || pdf.length > 8e6 || pdf.indexOf('JVBERi0') !== 0) return { feil: 'UGYLDIG_PDF' };
  sendLogg_(ulike[0], type, Utilities.newBlob(Utilities.base64Decode(pdf), 'application/pdf'), 'Loggen er sendt fra klubben.');
  return { ok: true };
}

function sendLogg_(adr, type, pdf, tekst) {
  pdf.setName(KONFIG.KORTNAVN + '_treningslogg_' + isoDato_(new Date()) + '.pdf');
  MailApp.sendEmail({
    to: adr, name: KONFIG.KLUBB, replyTo: KONFIG.KONTAKT,
    subject: KONFIG.KORTNAVN + ' treningslogg: ' + SOKNAD[type].navn,
    body: 'Hei!\n\nHer er treningsloggen din fra ' + KONFIG.KLUBB + '.\n' + tekst +
      '\n\nHar du ikke bedt om den, kan du se bort fra denne e-posten. Loggen sendes bare til adressen som er brukt i loggen.\n\nHilsen ' + KONFIG.KLUBB,
    attachments: [pdf],
  });
}

// Usignert PDF
function lagPdf_(rader, type) {
  const e = t => String(t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const kol = [['dato', 'Dato'], ['fornavn', 'Fornavn'], ['etternavn', 'Etternavn'], ['ansvarlig', 'Ansvarlig'], ['bane', 'Skytebane'], ['vaapen', 'Våpen'], ['kaliber', 'Kaliber'], ['antallSkudd', 'Skudd']]
    .filter(k => rader.some(r => r[k[0]]));
  const verdi = (r, k) => k === 'dato' ? r.dato.split('-').reverse().join('.') : r[k];
  const uten = SOKNAD[type].vaapen ? rader.filter(r => !r.vaapen).length : 0;
  let logo = '';
  try {
    const treff = UrlFetchApp.fetch(KONFIG.NETTSIDE).getContentText().match(/const LOGO = '(data:image\/png;base64,[A-Za-z0-9+\/=]+)'/);
    if (treff) logo = '<img src="' + treff[1] + '" height="80">';
  } catch (err) { console.warn(err); } // PDF-en sendes uten logo
  const html = '<html><head><meta charset="utf-8"><style>body{font-family:Arial,sans-serif;font-size:9pt}h1{font-size:15pt;margin:0}p{margin:4px 0}' +
    'table{border-collapse:collapse;width:100%}th{background:#371615;color:#fff;text-align:left}th,td{padding:5px;border-bottom:1px solid #ccc}tr{page-break-inside:avoid}</style></head><body>' +
    '<table><tr><td style="border:0;width:90px">' + logo + '</td><td style="border:0"><h1>Organisert treningslogg</h1><p>' + e(KONFIG.KLUBB) + '</p></td></tr></table>' +
    '<p><b>IKKE SIGNERT</b> &ndash; ' + e(SOKNAD[type].navn) + ', ' + rader.length + (rader.length === 1 ? ' trening' : ' treninger') + ', skrevet ut ' + verdi({ dato: isoDato_(new Date()) }, 'dato') + '</p>' +
    (uten ? '<p>' + uten + ' av ' + rader.length + ' mangler våpentype i loggen og er tatt med uansett.</p>' : '') +
    '<table><thead><tr>' + kol.map(k => '<th>' + k[1] + '</th>').join('') + '</tr></thead><tbody>' +
    rader.map(r => '<tr>' + kol.map(k => '<td>' + e(verdi(r, k[0])) + '</td>').join('') + '</tr>').join('') + '</tbody></table></body></html>';
  return Utilities.newBlob(html, 'text/html', 'logg.html').getAs('application/pdf');
}
