# Handover Notes

Acest document este pentru persoana care va continua dezvoltarea sau mentenanta.

## Scriptul principal activ

- fisier repo: `office-scripts/PontajList.ts`
- nume recomandat in Excel Online: `PontajList`

### Ce face

- citeste angajatii din JSON
- citeste concediile din JSON
- aplica statusul concediilor
- completeaza pontajul pana la `asOfDate`
- proiecteaza concediile aprobate si in viitor
- sorteaza alfabetic angajatii in fiecare luna

## Scriptul CSV activ

- fisier repo: `office-scripts/PontajExportCSV.ts`
- nume recomandat in Excel Online: `PontajExportCSV`

### Ce face

- exporta luna curenta din foaia anuala
- returneaza textul CSV in `result.csvText`

## Decizii importante deja validate

### 1. Numele angajatului

Pentru flow-urile testate, numele angajatului a fost citit in mod stabil din:

- `Title` in lista `Angajati RST`

### 2. Concedii

Lookup-ul `Angajat` din lista `Concedii` este preferat fata de text liber.

Motiv:

- evita typo-uri
- evita mismatch in script

### 3. Statusul concediului

In flow se poate mapa sub cheia `Status`, iar scriptul principal il accepta ca alias pentru `StatusCerere`.

### 4. CSV

Numele CSV generat direct in flow este mai stabil decat cel returnat de script.

### 5. Link CSV in email

Linkul CSV a fost construit manual din:

- site
- folder
- anul curent
- luna curenta

Aceasta varianta s-a dovedit mai robusta decat incercarea de a extrage un link web direct din `Create file`.

## Probleme cunoscute

### 1. Script not found in Power Automate

Daca `Run script` arata un `scriptId` brut sau da eroare 404:

- resalveaza scriptul in Excel Online
- reselecteaza scriptul din dropdown
- nu lipi manual `ms-officescript://...`

### 2. File invalid in Run script

Daca `file` devine invalid:

- reselecteaza workbook-ul din picker
- nu lasa calea doar ca text simplu

### 3. Create file access denied

Daca apare:

- verifica biblioteca si folderul real
- verifica permisiunile SharePoint
- verifica conexiunea activa

### 4. Body `null` la CSV

Pentru continutul CSV, expresia validata este:

```text
body('Run_CSV')?['result']?['csvText']
```

Nu:

```text
body('Run_CSV')?['csvText']
```

## Directii naturale de imbunatatire

- an complet dinamic
- luna complet dinamica in toate payload-urile
- externalizare parametri de configurare
- capturi de ecran in documentatie
- validari suplimentare la input
- audit / versionare pentru modificarile de status
