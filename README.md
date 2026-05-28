# AutoFix Servis – Smart web s automatizáciou dopytov

Demo web pre fiktívny autoservis **AutoFix Servis**.

Tento projekt slúži ako ukážka balíka **Smart web s dopytovým formulárom a automatizáciou**.

## Čo tento web ukazuje

Web obsahuje smart formulár, ktorý po napojení na Google Apps Script:

- odošle dopyt autoservisu emailom,
- uloží dopyt do Google Sheets,
- zákazníkovi pošle automatické potvrdenie,
- pridá stav dopytu,
- nastaví kategóriu podľa typu služby,
- určí základnú prioritu podľa naliehavosti a typu služby.

## Štruktúra projektu

```txt
index.html
styles.css
script.js
README.md
assets/
apps-script/
  Code.gs
```

## Ako funguje automatizácia

```txt
GitHub Pages web
→ smart formulár
→ Google Apps Script Web App
→ Google Sheets
→ email autoservisu
→ automatická odpoveď zákazníkovi
```

## Čo treba založiť

- GitHub repo
- Google účet
- Google Sheets tabuľku
- Google Apps Script projekt
- Apps Script Web App deployment

## 1. Nasadenie webu

Nahraj súbory do GitHub repozitára a zapni GitHub Pages:

```txt
Settings → Pages → Deploy from branch → main → /root
```

## 2. Vytvorenie Google Sheets

Vytvor Google tabuľku napríklad:

```txt
AutoFix Servis – Dopyty
```

Skopíruj ID tabuľky z URL:

```txt
https://docs.google.com/spreadsheets/d/SPREADSHEET_ID/edit
```

## 3. Vytvorenie Google Apps Scriptu

1. Otvor Google Apps Script.
2. Vytvor nový projekt.
3. Do súboru `Code.gs` skopíruj obsah z priečinka `apps-script/Code.gs`.
4. V kóde nastav:

```js
SPREADSHEET_ID: "PASTE_YOUR_GOOGLE_SHEET_ID_HERE",
OWNER_EMAIL: "servis@example.com",
```

## 4. Prvé spustenie

V Apps Scripte manuálne spusti funkciu:

```js
setupSheet
```

Google si vypýta oprávnenia. Treba ich potvrdiť.

## 5. Nasadenie Apps Script Web App

V Google Apps Scripte:

```txt
Deploy → New deployment → Web app
```

Nastav:

```txt
Execute as: Me
Who has access: Anyone
```

Potom klikni Deploy a skopíruj Web App URL.

## 6. Napojenie webu na Apps Script

V súbore `script.js` nájdi:

```js
const SCRIPT_URL = "PASTE_YOUR_GOOGLE_APPS_SCRIPT_WEB_APP_URL_HERE";
```

Nahraď hodnotu URL adresou z Google Apps Script Web App.

## 7. Testovanie

Na webe vyplň formulár a odošli dopyt.

Skontroluj:

- či pribudol riadok v Google Sheets,
- či prišiel email autoservisu,
- či prišla automatická odpoveď zákazníkovi,
- či sa formulár po odoslaní vyčistí.

## Dôležité poznámky

- Táto verzia je bez AI, ale už predstavuje automatizáciu dopytov.
- API kľúče pre AI ani iné tajné tokeny sa nikdy nedávajú do HTML alebo JS.
- AI sa dá pridať neskôr ako ďalšia vrstva v Apps Scripte.

## Možné rozšírenie o AI

Neskôr sa môže pridať:

- AI zhrnutie dopytu,
- AI kategorizácia,
- návrh odpovede pre servis,
- automatické označenie priority,
- interná poznámka do Google Sheets.

## Podklady od reálneho klienta

- názov firmy,
- logo,
- email servisu,
- telefón,
- adresa,
- otváracie hodiny,
- služby,
- orientačný cenník,
- fotky,
- Google účet alebo prístup k Sheets,
- informácia, kto bude dostávať emaily,
- informácia, aké kategórie dopytov chce sledovať.

## Checklist

- [ ] Nahrať web na GitHub
- [ ] Zapnúť GitHub Pages
- [ ] Vytvoriť Google Sheets
- [ ] Skopírovať Spreadsheet ID
- [ ] Vytvoriť Apps Script
- [ ] Vložiť `Code.gs`
- [ ] Nastaviť `SPREADSHEET_ID`
- [ ] Nastaviť `OWNER_EMAIL`
- [ ] Spustiť `setupSheet`
- [ ] Deploynúť Apps Script ako Web App
- [ ] Skopírovať Web App URL
- [ ] Vložiť URL do `script.js`
- [ ] Otestovať formulár
- [ ] Otestovať email servisu
- [ ] Otestovať automatický email zákazníkovi
- [ ] Otestovať mobilnú verziu
- [ ] Otestovať mapu a odkazy
