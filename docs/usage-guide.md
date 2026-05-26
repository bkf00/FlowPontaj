# Ghid de utilizare

Acest ghid este orientat catre persoanele care folosesc listele si verifica rezultatul in pontaj.

## 1. Unde se lucreaza

- lista angajati:
  [Angajati RST](https://rstservicesit.sharepoint.com/sites/RST-Services/Lists/Angajati%20RST/AllItems.aspx)
- lista concedii:
  [Concedii](https://rstservicesit.sharepoint.com/sites/RST-Services/Lists/Concedii/AllItems.aspx?viewid=235b2030%2Df6e4%2D45c9%2D9cd4%2D752f6b337d4e)

## 2. Cum se adauga un concediu

1. Se deschide lista `Concedii`.
2. Se apasa `New`.
3. Se selecteaza `Angajat` din dropdown.
4. Se completeaza:
   - `DataInceput`
   - `DataSfarsit`
   - `TipAbsenta`
   - `Status`
5. Se salveaza itemul.

## 3. Ce se intampla dupa salvare

- se trimite automat un email de notificare
- emailul contine detaliile cererii
- emailul contine si link direct catre itemul din SharePoint

## 4. Cum ajunge concediul in pontaj

Un concediu este preluat in pontaj doar daca are status `Aprobat`.

Reguli importante:

- `Nou` nu intra in pontaj
- `Respins` nu intra in pontaj
- `Aprobat` intra in pontaj

## 5. Cum se actualizeaza pontajul

Pontajul se actualizeaza automat zilnic la `23:58`.

Regulile curente sunt:

- zilele lucrate se completeaza doar pana la data curenta
- zilele viitoare raman goale daca nu exista concediu aprobat
- concediile aprobate apar in avans pe intreaga perioada

## 6. Ce se primeste la final de luna

In ultima zi a lunii se trimite automat un email cu:

- link catre fisierul Excel de pontaj
- link catre exportul CSV al lunii curente

## 7. Regula operationala importanta

Modificarile se fac in SharePoint, nu direct in fisierul Excel de pontaj.

Acest lucru este important pentru a pastra:

- consistenta datelor
- reexecutarea corecta a flow-urilor
- istoricul sursei de date
