# Power Automate Flows

Documentul descrie configuratia functionala curenta a celor doua flow-uri principale.

## Flow 1: Notificare la adaugarea unui concediu

### Scop

Trimite automat un email cand se adauga un item nou in lista `Concedii`.

### Structura

1. `When an item is created`
2. `Get item` din `Angajati RST`
3. `Send an email (V2)`

### Trigger

- Connector: SharePoint
- Action: `When an item is created`
- List: `Concedii`

### Get item

- Connector: SharePoint
- Action: `Get item`
- List: `Angajati RST`
- `Id` = `Angajat Id` din trigger

### Subject recomandat

```text
Concediu nou adaugat - @{body('Get_item')?['Title']}
```

### Body recomandat

```html
<p>Buna,</p>

<p>A fost adaugata o noua cerere de concediu.</p>

<p>
Angajat: @{body('Get_item')?['Title']}<br>
Data inceput: @{formatDateTime(triggerOutputs()?['body/DataInceput'], 'dd.MM.yyyy')}<br>
Data sfarsit: @{formatDateTime(triggerOutputs()?['body/DataSfarsit'], 'dd.MM.yyyy')}<br>
Tip absenta: @{triggerOutputs()?['body/TipAbsenta/Value']}<br>
Status: @{triggerOutputs()?['body/Status/Value']}
</p>

<p><a href="@{triggerOutputs()?['body/{Link}']}">Deschide itemul in SharePoint</a></p>

<p>Multumesc.</p>
```

## Flow 2: Actualizare pontaj + export CSV

### Scop

Actualizeaza zilnic pontajul pe baza listelor SharePoint si, la final de luna, trimite email cu link catre Excel si CSV.

### Structura recomandata

1. `Recurrence`
2. `CurrentDate`
3. `CurrentYear`
4. `CurrentMonthNumber`
5. `CurrentMonthName`
6. `AsOfDate`
7. `CurrentSheetName`
8. `GET Angajati`
9. `Select Angajati`
10. `GET Concedii`
11. `Select Concedii`
12. `Compose Options`
13. `Run pontaj`
14. `Compose CsvOptions`
15. `Run CSV`
16. `Create file`
17. `Condition` pentru ultima zi din luna
18. `Send an email (V2)` doar pe ramura `Yes`

### Recurrence

- Frequency: `Day`
- Interval: `1`
- Time zone: `Athens, Bucharest`
- At these hours: `23`
- At these minutes: `58`

## Compose-uri de baza

### `CurrentDate`

```text
convertTimeZone(utcNow(),'UTC','GTB Standard Time')
```

### `CurrentYear`

```text
formatDateTime(outputs('CurrentDate'),'yyyy')
```

### `CurrentMonthNumber`

```text
formatDateTime(outputs('CurrentDate'),'MM')
```

### `CurrentMonthName`

```text
if(equals(outputs('CurrentMonthNumber'),'01'),'Ianuarie',
if(equals(outputs('CurrentMonthNumber'),'02'),'Februarie',
if(equals(outputs('CurrentMonthNumber'),'03'),'Martie',
if(equals(outputs('CurrentMonthNumber'),'04'),'Aprilie',
if(equals(outputs('CurrentMonthNumber'),'05'),'Mai',
if(equals(outputs('CurrentMonthNumber'),'06'),'Iunie',
if(equals(outputs('CurrentMonthNumber'),'07'),'Iulie',
if(equals(outputs('CurrentMonthNumber'),'08'),'August',
if(equals(outputs('CurrentMonthNumber'),'09'),'Septembrie',
if(equals(outputs('CurrentMonthNumber'),'10'),'Octombrie',
if(equals(outputs('CurrentMonthNumber'),'11'),'Noiembrie',
'Decembrie')))))))))))
```

### `AsOfDate`

```text
formatDateTime(outputs('CurrentDate'),'yyyy-MM-dd')
```

### `CurrentSheetName`

```text
outputs('CurrentYear')
```

## Select Angajati

### From

`body/value` din `GET Angajati`

### Map

```json
{
  "NumeComplet": "@item()?['Title']",
  "NormaOreZi": "@item()?['NormaOreZi']",
  "ZileConcediuAn": "@item()?['ZileConcediuAn']",
  "DataAngajare": "@item()?['DataAngajare']",
  "DataPlecare": "@item()?['DataPlecare']"
}
```

## Select Concedii

### From

`body/value` din `GET Concedii`

### Map

```json
{
  "Angajat": "@item()?['Angajat']?['Value']",
  "DataInceput": "@item()?['DataInceput']",
  "DataSfarsit": "@item()?['DataSfarsit']",
  "TipAbsenta": "@item()?['TipAbsenta']?['Value']",
  "Status": "@item()?['Status']?['Value']"
}
```

## Compose Options

Continut recomandat:

```json
{
  "year": @{int(outputs('CurrentYear'))},
  "sheetName": "@{outputs('CurrentSheetName')}",
  "templateSheetName": "TEMPLATE_PONTAJ",
  "useGeneratedTestLeaves": false,
  "asOfDate": "@{outputs('AsOfDate')}"
}
```

## Run pontaj

- Script: `PontajList`

### Parametri

- `employeesJson`

```text
string(body('Select_Angajati'))
```

- `leavesJson`

```text
string(body('Select_Concedii'))
```

- `optionsJson`

```text
string(outputs('Compose_Options'))
```

## Compose CsvOptions

```json
{
  "year": @{int(outputs('CurrentYear'))},
  "month": @{int(outputs('CurrentMonthNumber'))},
  "sheetName": "@{outputs('CurrentSheetName')}"
}
```

## Run CSV

- Script: `PontajExportCSV`

### Parametru

```text
string(outputs('Compose_CsvOptions'))
```

## Create file

- Site: `RST-Services`
- Document Library: `Automatizari`
- Folder: `/Pontaj/CSV`

### File Name

```text
concat('pontaj-', outputs('CurrentYear'), '-', outputs('CurrentMonthNumber'), '.csv')
```

### File Content

```text
body('Run_CSV')?['result']?['csvText']
```

### Observatie

Numele de fisier generat direct in flow s-a dovedit mai stabil decat numele returnat de script.

## Condition pentru ultima zi din luna

### Expresie

```text
not(equals(formatDateTime(addDays(outputs('CurrentDate'),1),'MM'),formatDateTime(outputs('CurrentDate'),'MM')))
```

### Comparatie

- operator: `is equal to`
- valoare: `true`

## Email final de luna

### Subject

```text
Pontaj finalizat - @{outputs('CurrentMonthName')} @{outputs('CurrentYear')}
```

### Body

```html
<p class="editor-paragraph">Buna,</p><br>
<p class="editor-paragraph">Pontajul pentru luna @{outputs('CurrentMonthName')} @{outputs('CurrentYear')} a fost intocmit.</p><br>
<p class="editor-paragraph"><a href="https://rstservicesit.sharepoint.com/sites/RST-Services/Automatizari/Pontaj/Pontaj_RST.xlsx" class="editor-link"><b><strong class="editor-text-bold" style="font-size: 20px;">Deschide fisierul Excel</strong></b></a></p>
<p class="editor-paragraph"><a href="https://rstservicesit.sharepoint.com/sites/RST-Services/Automatizari/Pontaj/CSV/pontaj-@{outputs('CurrentYear')}-@{outputs('CurrentMonthNumber')}.csv" class="editor-link"><b><strong class="editor-text-bold" style="font-size: 20px;">Deschide exportul CSV</strong></b></a><br></p><br>
<p class="editor-paragraph">Multumesc.</p>
```
