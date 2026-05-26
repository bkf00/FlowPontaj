# FlowPontaj

Automatizare pentru evidenta concediilor si actualizarea pontajului folosind:

- SharePoint Lists
- Power Automate
- Office Scripts in Excel Online

Scopul proiectului este sa tina listele SharePoint drept sursa unica de adevar, sa actualizeze zilnic pontajul din Excel si sa produca un export CSV lunar.

## Ce contine repo-ul

- `office-scripts/PontajList.ts`
  Scriptul principal pentru actualizarea pontajului.
- `office-scripts/PontajExportCSV.ts`
  Scriptul pentru exportul unei luni in format CSV.
- `office-scripts/BootstrapTemplateSheet.ts`
  Utilitar auxiliar pentru pregatirea / copierea foii template.
- `office-scripts/history/`
  Istoric local al versiunilor intermediare folosite in evolutia proiectului.
- `docs/`
  Documentatie pentru setup, operare si handover.

## Versiunile active recomandate

In Excel Online, scripturile active ar trebui salvate cu nume stabile:

- `PontajList`
- `PontajExportCSV`

Sursele lor din repo sunt:

- `office-scripts/PontajList.ts`
- `office-scripts/PontajExportCSV.ts`

## Arhitectura pe scurt

```mermaid
flowchart TD
    A["SharePoint List: Angajati RST"] --> D["Power Automate - Flow pontaj"]
    B["SharePoint List: Concedii"] --> C["Power Automate - Flow notificare concediu"]
    B --> D
    D --> E["Office Script: PontajList"]
    D --> F["Office Script: PontajExportCSV"]
    E --> G["Excel: Pontaj_RST.xlsx"]
    F --> H["CSV lunar"]
    D --> I["Email final de luna"]
    C --> J["Email notificare concediu"]
```

## Componente functionale

### 1. Lista `Angajati RST`

Contine datele de baza ale angajatilor:

- nume
- norma ore / zi
- data angajarii
- zile de concediu pe an
- data plecarii, daca exista

### 2. Lista `Concedii`

Contine cererile de concediu si absente:

- angajat selectat din lookup
- data inceput
- data sfarsit
- tip absenta
- status

### 3. Flow de notificare concediu

Ruleaza la adaugarea unui element nou in lista `Concedii` si trimite un email cu detaliile cererii si link direct catre itemul SharePoint.

### 4. Flow de pontaj

Ruleaza zilnic la `23:58` si:

- citeste datele din liste
- actualizeaza pontajul pana la data curenta
- proiecteaza concediile aprobate inclusiv in viitor
- exporta CSV pentru luna curenta
- trimite mail la final de luna

## Regulile de business implementate

- doar cererile cu status `Aprobat` intra in pontaj
- zilele lucrate se completeaza doar pana la `asOfDate`
- zilele viitoare raman goale daca nu exista concediu aprobat
- concediile aprobate apar in avans pe toata perioada lor
- angajatii activi sunt ordonati alfabetic in fiecare luna

## Fisiere si locatii operationale curente

- Site SharePoint: `RST-Services`
- Lista angajati:
  [Angajati RST](https://rstservicesit.sharepoint.com/sites/RST-Services/Lists/Angajati%20RST/AllItems.aspx)
- Lista concedii:
  [Concedii](https://rstservicesit.sharepoint.com/sites/RST-Services/Lists/Concedii/AllItems.aspx?viewid=235b2030%2Df6e4%2D45c9%2D9cd4%2D752f6b337d4e)
- Workbook pontaj:
  `Automatizari/Pontaj/Pontaj_RST.xlsx`
- Folder CSV:
  `Automatizari/Pontaj/CSV`

## Ce sa citesti prima data

1. `docs/sharepoint-lists.md`
2. `docs/power-automate-flows.md`
3. `docs/usage-guide.md`
4. `docs/handover.md`

## Observatie despre date personale

Documentatia din acest repo evita numele personale in exemplele operationale. In istoricul scripturilor pot exista date de test vechi folosite in etapele de dezvoltare.
