# RDS – Organisert treningslogg

Forsiden er pålogging med Google (Firebase). Bare kontoer med status **Godkjent**
i fanen «Tilgang» i regnearket får hentet data. Kontrollen skjer på serveren.

| Fil | Hva |
| --- | --- |
| `index.html` | Pålogging, treningslogg og PDF |
| `config.js` | Firebase-verdier og Apps Script-adresse |
| `apps-script/Kode.gs` | Limes inn i Apps Script i regnearket |

## 1. Firebase
1. Gå til https://console.firebase.google.com og opprett et prosjekt. Google Analytics trengs ikke.
2. **Authentication → Get started → Sign-in method → Google → Enable**. Velg e-post for brukerstøtte og lagre. Ikke slå på andre metoder.
3. **Authentication → Settings → Authorized domains**: legg til `romerike-rds.github.io`.
4. **Project settings → Your apps → Web (`</>`)**: registrer appen. Kopier `apiKey`, `authDomain`, `projectId` og `appId` til `config.js`.

## 2. Apps Script (tjeneren)
1. Åpne https://script.google.com/create med klubbens Google-konto.
2. Lim inn hele `apps-script/Kode.gs`. Finnes det alt et regneark med treningslogg, legg ID-en inn som skriptegenskapen `LOGG_ID` under **Prosjektinnstillinger**. Ikke skriv den i koden, for repoet er offentlig.
3. Kjør `settOpp` og godkjenn tilgangene. Den lager regneark, faner og skjema, og viser lenkene i loggen.
4. Fyll inn fanen «Godkjennere».
5. **Distribuer → Ny distribusjon → Nettapp**. Kjør som: **Meg**. Tilgang: **Alle**.
   («Alle» betyr bare at adressen kan kalles. Uten godkjent pålogging svarer den uten data.)
6. Lim adressen som slutter på `/exec` inn i `config.js`.

Ved senere endringer i `Kode.gs`: **Distribuer → Administrer distribusjoner → Rediger → Ny versjon**.

## 3. GitHub Pages
**Settings → Pages → Deploy from a branch → main / (root)**.

## Gi og fjerne tilgang
Forespørsler sendes til romerike@dssn.no. Logg inn på nettsiden med den kontoen, trykk **Tilganger**
og velg **Godkjenn**, **Avvis** eller **Fjern tilgang**. Bare klubbens konto (`KONTAKT` i `Kode.gs`)
har knappen, og tjeneren avviser alle andre. Listen ligger i fanen «Tilgang» i regnearket.
Ikke del selve regnearket med andre enn dem som skal administrere det.

## Send loggen på e-post
Innloggede velger én skytter, trykker **Last ned PDF** og så **Send på e-post**. Adressen hentes fra skytterens
siste registrering i skjemaet. Navnene i menyen «Underskriver» ligger i fanen «Godkjennere».

Siden ligger på https://romerike-rds.github.io/logg/
