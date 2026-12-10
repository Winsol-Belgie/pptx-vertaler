# Presentatievertaler (pptx-vertaler) — projectinstructies voor Claude

Communiceer met de gebruiker (Gwenn, R&D-manager Winsol) in het Nederlands.
Deze repo is publiek: zet hier en in commits **nooit** wachtwoorden, API-sleutels of account-/beveiligingsdetails.

## Wat de app doet
Interne Winsol-tool: sleep een PowerPoint (.pptx) of InDesign-bestand (als .idml) in de pagina, kies doeltaal (NL, FR, DE, EN-GB, ES, IT) en vertaalmodel (Claude of GPT), en download de vertaling. De opmaak blijft behouden (enkel tekst in bestaande runs/segmenten wordt vervangen), de Winsol-woordenlijst is bindend. Het bestand zelf verlaat de browser nooit; enkel losse alinea-teksten gaan naar de AI. Login met rollen `user`/`admin`; admins laden woordenlijst en gebruikers op via Excel in de app.

## Architectuur
- **Frontend** (GitHub Pages, `https://winsol-belgie.github.io/pptx-vertaler/`): `index.html`, `app.js`, `i18n.js` (6 talen), `styles.css`. Pakt PPTX/IDML uit in de browser met JSZip 3.10.1; Excel lezen/schrijven met SheetJS 0.18.5 (beide via cdnjs). Zet de vertaling terug in dezelfde runs en pakt opnieuw in.
- **Backend** (Cloudflare Worker `pptx-vertaler`, `worker.js`): login/sessies, woordenlijst en gebruikers in Workers KV, aanroep van de AI met de vertaalprompt (`systemPrompt`). Worker-URL staat in `app.js` (`API_URL`, `*.workers.dev`).
- **AI**: `body.provider` = `claude` (standaard; Anthropic Messages API met afgedwongen tool `return_translations`, temperature 0, model uit `CLAUDE_MODEL`, standaard `claude-sonnet-4-6`) of `gpt` (OpenAI Chat Completions, strikt JSON-schema, model uit `OPENAI_MODEL`, standaard `gpt-5.4`, optioneel `OPENAI_REASONING_EFFORT`).
- Grenzen in `app.js`: `MAX_FILE_MB = 200`, `MAX_TOTAL_CHARS = 150000` (kostenbeheer). Delen van max. 80 alinea's / 8.000 tekens, 4 parallel (worker-max 120 / 12.000).
- Bij inpakken bewaart `preserveZipCompression` de oorspronkelijke compressie van onderdelen (snel bij grote media) en `zipToBlob` bouwt de Blob zonder extra kopieën; piekgeheugen ≈ 0,9 GB bij ~190 MB.
- IDML: `mimetype` moet eerste, ongecomprimeerde bestand in de zip blijven.

## Waar de code staat
- GitHub: `https://github.com/Winsol-Belgie/pptx-vertaler` (organisatie Winsol-Belgie), branch `main`.
- Lokale werkmap: OneDrive `...\_Gwenn\DOCS\AI\PPTX_VERTALER`. Aanrader op de nieuwe PC: `git clone` naar een map **buiten OneDrive** (OneDrive draait bestanden soms terug of maakt dubbels).
- Niet in git (staat in `.gitignore`, enkel in de OneDrive-map): `README.md` (uitgebreide documentatie incl. continuïteit/accounts — lees die eerst), `*.xlsx` (WOORDENLIJST.xlsx, voorstellen, gebruikers-Excel), `*.pptx`, `*.idml`/`*.indd`, `node_modules/`, `.wrangler/`, `.dev.vars`. Kopieer deze bestanden mee naar de nieuwe PC.

## Bouwen, testen, publiceren
Vereist: Node.js, Git, schrijfrechten op de repo, toegang tot het Cloudflare-account waar de Worker staat.
```
git clone https://github.com/Winsol-Belgie/pptx-vertaler.git
cd pptx-vertaler
npm install                  # installeert enkel wrangler
npx wrangler login           # persoonlijke login per PC, opnieuw doen op de nieuwe PC
```
- **Frontend publiceren:** `git add -A && git commit -m "..." && git push` (GitHub Pages ±2 min). Bij wijziging aan `app.js` of `i18n.js`: verhoog de `?v=` in de `<script>`-tags onderaan `index.html`; daarna Ctrl+Shift+R.
- **Backend publiceren:** `npx wrangler deploy` (nodig bij wijziging aan `worker.js` of `wrangler.toml`).
- **Lokaal testen:** `npx wrangler dev`, secrets in `.dev.vars` (plus `ALLOWED_ORIGIN="*"`), `API_URL` tijdelijk op `http://localhost:8787`.
- Omgevingen: er is één productie-omgeving (geen staging). Eén Worker `pptx-vertaler`, één KV-namespace (binding `VERTALER_KV`, id in `wrangler.toml`).
- Nieuwe app-tekst: sleutel toevoegen in **alle zes** talen in `i18n.js`.

## Geheimen en instellingen (enkel namen)
Secrets (Cloudflare, `npx wrangler secret put <NAAM>`; waarden nooit in git of in dit bestand):
- `ANTHROPIC_API_KEY` — Claude-route
- `API_OPENAI_PPT` — GPT-route (OpenAI)
- `PASSWORD_PEPPER` — pepper voor wachtwoord-hashes (kwijt = alle gebruikers opnieuw opladen)

Optionele variabelen (`[vars]` in `wrangler.toml`): `CLAUDE_MODEL`, `OPENAI_MODEL`, `OPENAI_REASONING_EFFORT`, `ALLOWED_ORIGIN` (standaard `https://winsol-belgie.github.io`).
KV-sleutels: `user:<naam>`, `session:<token>`, `glossary`.

Eerste admin aanmaken en volledig opnieuw opzetten: zie `README.md` §1.9 (lokaal bestand).

## Werkwijze-aandachtspunten
- Nooit `cat tmp > doel` zonder te controleren dat `tmp` bestaat en niet leeg is (eerder gingen zo README en wrangler.toml tijdelijk verloren). Gebruik `[ -s tmp ] && cat tmp > doel` en controleer met md5.
- Woordenlijst wijzigen = `WOORDENLIJST.xlsx` aanpassen en daarna opladen via de admin-sectie van de app (de oude lijst wordt volledig vervangen). Kolommen: Nederlands, Frans, Duits, Engels, Spaans, Italiaans.

## Waar we gebleven waren (stand 10 dec 2026)
Klaar en gepusht: IDML-ondersteuning; keuze Claude/GPT (alle gebruikers); woordenlijst uitgebreid naar 214 termen (o.a. Vertical Shading-brochure); limiet 200 MB met mediavriendelijk inpakken, voortgangspercentage en melding bij te weinig geheugen (commit "Grotere bestanden…").

Nog open:
1. **IDML-klachten van collega's:** (a) brochure kon niet in één keer vertaald worden ("lengte beperkt"), (b) delen van tabellen zouden niet vertaald worden. Het echte IDML-bestand en/of de exacte foutmelding ontbreken nog. Kandidaat-oorzaken: verborgen tekst in het IDML (boven 150.000 tekens), de oude 30 MB-limiet (nu 200), rate-limiting door 4 parallelle aanroepen, tekst in afbeeldingen of omgezet naar lettercontouren, de AI die productnamen ongewijzigd laat.
2. De uitgebreide `WOORDENLIJST.xlsx` nog opladen via de admin-sectie (indien nog niet gedaan).
3. Eerste echte GPT-vertaling controleren op kwaliteit en foutloos verloop (OpenAI-modelnamen/prijzen wijzigen vaak).
4. Nog niet getest op een gewone werkpc: bestanden tot 200 MB (geheugen).
5. Claude Sonnet 5.5 is nog niet bruikbaar: weigert `temperature` en afgedwongen `tool_choice`; de Claude-route in `worker.js` moet eerst aangepast worden (geen temperature, `tool_choice` auto + strict, thinking/effort instellen). `claude-sonnet-4-6` loopt minstens tot 17 feb 2027.
6. Overdracht/continuïteit (persoonlijk Cloudflare-account, Anthropic-facturatie, tweede admin): zie `README.md` deel 2.
