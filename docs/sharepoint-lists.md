# SharePoint Lists

Acest proiect foloseste doua liste SharePoint.

## 1. Angajati RST

Lista folosita pentru administrarea angajatilor activi si a datelor necesare pontajului.

### URL

[Angajati RST](https://rstservicesit.sharepoint.com/sites/RST-Services/Lists/Angajati%20RST/AllItems.aspx)

### Coloane recomandate

- `Title`
  Coloana principala de text. In implementarea curenta, numele angajatului este citit in flow si in script din aceasta coloana.
- `NormaOreZi`
  Number
- `DataAngajare`
  Date only
- `ZileConcediuAn`
  Number
- `DataPlecare`
  Date only, optional

### Observatii

- Desi in interfata se poate afisa un label de tip `NumeComplet`, in integrarile validate pentru flow s-a dovedit stabila coloana `Title`.
- `DataPlecare` poate ramane goala pentru angajatii activi.

## 2. Concedii

Lista folosita pentru introducerea concediilor si a altor absente.

### URL

[Concedii](https://rstservicesit.sharepoint.com/sites/RST-Services/Lists/Concedii/AllItems.aspx?viewid=235b2030%2Df6e4%2D45c9%2D9cd4%2D752f6b337d4e)

### Coloane recomandate

- `Angajat`
  Lookup catre lista `Angajati RST`
- `DataInceput`
  Date only
- `DataSfarsit`
  Date only
- `TipAbsenta`
  Choice
- `Status`
  Choice

### Valori recomandate pentru `Status`

- `Nou`
- `Aprobat`
- `Respins`

### Observatii importante

- `Angajat` trebuie sa fie lookup, nu text simplu.
- In flow-ul principal, statusul este mapat ca `Status`, iar scriptul principal il accepta si ca alias pentru `StatusCerere`.
- Coloana `Title` din lista `Concedii` poate fi ascunsa din formular si din view daca procesul foloseste exclusiv coloana lookup `Angajat`.

## Permisiuni recomandate

### Pentru utilizatori obisnuiti

- pot adauga elemente
- pot modifica doar elementele proprii, daca politica interna cere asta

### Pentru persoanele responsabile de verificare

- pot edita toate elementele
- pot schimba `Status`
- pot sterge doar daca procesul intern permite

### Recomandare

Separarea permisiunilor se face la nivel de lista SharePoint, nu in Power Automate.
