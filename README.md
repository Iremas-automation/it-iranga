# IT įrangos sekimo programa (pirma versija)

Paprastas web puslapis telefonui ir kompiuteriui. Prisijungiama įmonės Microsoft paskyra, duomenys skaitomi ir rašomi tiesiai į SharePoint sąrašus `Iranga` ir `Judejimai` (per SharePoint REST API). Jokio atskiro serverio ar duomenų bazės nėra.

## Ką moka
- Prisijungimas su Microsoft 365 paskyra (Entra ID).
- QR kodo skenavimas telefono kamera. Jei kamera nepasiekiama, galima nufotografuoti lipduką.
- Paieška pagal įrenginio nr. (IT-00001), turto nr., inventoriaus nr., aprašą, darbuotoją ar serijos nr.
- Įrenginio kortelė su būsena, atsakingu ir judėjimų istorija.
- **Peržiūra** (`#perziura`, skiltis antraštėje): visos įrangos lentelė su filtrais (organizacija, tipas, būsena, atsakingas, pirkimo metai, paieška), rodikliai ir diagramos. Paspaudus diagramos stulpelį ar rodiklį jis tampa filtru. Atrinktą sąrašą galima atsisiųsti CSV (Excel).
- Trys veiksmai: **Perduoti kitam**, **Grąžinti į IT**, **Nurašyti**. Kiekvienas įrašomas į `Judejimai` (su `PranestaBuhalterijai = Ne`), o `Iranga` atnaujinamas atsakingas ir būsena. Pranešimą buhalterijai siunčia Power Automate srautas (atskiras darbas).
- Nustatymų puslapis (`#nustatymai`): sukuria abu sąrašus ir importuoja įrangą iš `sharepoint/Importas_SharePoint_Iranga.csv`. Tai alternatyva PowerShell skriptui.

## Failai
| Failas | Kas |
|---|---|
| `index.html`, `app.js` | programa |
| `config.js` | nustatymai (vienintelis failas, kurį reikia redaguoti) |
| `lib/` | Microsoft prisijungimo (MSAL 4.30) ir QR skenavimo (html5-qrcode 2.3.8) bibliotekos |
| `demo-data.json` | tik demo režimui. **Į tikrą svetainę nekelti** (jame darbuotojų vardai). |

## Diegimas (apie 30 min., reikia M365 administratoriaus)
1. **Programos registracija.** Entra ID → App registrations → New registration. Pavadinimas „IT įrangos sekimas“, „Accounts in this organizational directory only“. Platform: **Single-page application**, Redirect URI = programos adresas (pvz. `https://it-iranga.imone.lt/`).
2. **Teisės.** API permissions → SharePoint → Delegated: `AllSites.Read`, `AllSites.Write`. Grant admin consent. Vartotojas mato tik tai, ką jam leidžia SharePoint svetainės teisės, todėl prieigą valdote svetainės nariais.
3. **config.js.** Įrašykite `clientId`, `tenantId`, `siteHost`, `sitePath`.
4. **Talpinimas.** Reikia HTTPS adreso (kamera veikia tik per HTTPS). Paprasčiausi variantai: Azure Static Web Apps (Free) arba GitHub Pages. Įkelkite `index.html`, `app.js`, `config.js`, `lib/`.
5. **Sąrašai.** Atsidarykite programą, `#nustatymai` → „Sukurti sąrašus“ → pasirinkite CSV. Arba paleiskite `sharepoint/sukurti_sarasus.ps1`.

## Spėjimai ir ko dar nėra
- Įrenginio nr. (IT-00001) yra `Iranga` sąrašo `Title` stulpelis ir QR kodo turinys. `Judejimai` rašomi ir `Kodas`, ir `Turtas`, ir `Organizacija`.
- Grąžinant į IT atsakingu įrašoma „IT sandėlis“ (keičiama `config.js`).
- Nurašymas nustato būseną „Laukia nurašymo“. „Nurašytas“ pažymi buhalterija ar IT SharePoint sąraše.
- Asmens stulpelių (`Atsakingas`, `NaujasAtsakingas`) programa kol kas nepildo, rašomas tik tekstas.
- Nėra: naujos įrangos pridėjimo, lipduko spausdinimo vienam įrenginiui, vietos (kabineto) keitimo.
