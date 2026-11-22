---
titolo: APRI CARTELLE E FILE - frontend e backend
menu: Database
guida: Guida della sottomaschera APRI CARTELLE E FILE
sottotitolo: Sottomaschera <b>Msys_TB12_FILES_FrmS99_APRI_CARTELLE_E_FILE</b> - i database del progetto
versione: 2.0 del 22/11/2026
---
> **In breve.** L'elenco DATABASE DEL PROGETTO mostra tutti i database che riguardano il progetto: quello in cui stai
> lavorando, i **backend** da cui arrivano le sue tabelle collegate, il **registro TB12** e gli altri database della
> sua cartella (per esempio il frontend `GE_...`). Doppio clic = si apre in una nuova finestra di Access.

## Come viene costruito l'elenco

1. **Il database del progetto**: `QUESTO DATABASE` se è quello aperto, `DATABASE DEL PROGETTO` se nella casella
   PROGETTO hai scelto un altro progetto (in quel caso è il suo `PATH_DB` del registro).
2. **I backend**: per ogni tabella collegata del database del progetto si legge il database di origine
   (`;DATABASE=...` del collegamento). Ogni database compare una sola volta, con il numero di tabelle che fornisce.
   Per un altro progetto il database viene aperto in sola lettura solo per leggere i collegamenti.
3. **Il registro TB12**: il backend che contiene le tabelle del registro dei servizi è indicato come `REGISTRO TB12`.
4. **Gli altri database della cartella** (`*.mdb`, `*.accdb` nella stessa cartella del database del progetto):
   `ALTRO DB NELLA CARTELLA`. Qui si trovano di solito il frontend o il backend "gemello".

Collegamenti ODBC o ad altri formati non vengono elencati.

## Le colonne

| Colonna | Significato |
|---|---|
| Ruolo | `QUESTO DATABASE`, `DATABASE DEL PROGETTO`, `BACKEND (n tab.)`, `REGISTRO TB12 (n tab.)`, `ALTRO DB NELLA CARTELLA` |
| Nome | nome del file |
| Stato | `chiuso`; `aperto` = esiste il file di blocco `.ldb`/`.laccdb` (qualcuno lo sta usando); `MANCA` = il file non esiste più (collegamento da rifare) |

## Frontend e backend: quale aprire

- **Frontend** = il database con form, query e codice, che *collega* le tabelle. È di solito `QUESTO DATABASE`
  oppure un `GE_...` nella cartella.
- **Backend** = il database che *contiene* fisicamente le tabelle. Si apre per modificarne la struttura o per lavorare
  direttamente sui dati.

Esempio in `MSys_TB99_LINK`: le tabelle `MSys_DF01_...` arrivano da `MSys_DF01.mdb` (BACKEND), le tabelle del
registro da `Msys_TB12_FILES.mdb` (REGISTRO TB12).

## Pulsanti

| Pulsante | Cosa fa |
|---|---|
| **APRI DATABASE** (o doppio clic) | apre il database selezionato in una **nuova finestra di Access** |
| **VAI ALLA SUA CARTELLA** | mostra a destra la cartella del database selezionato (per vedere backup, Logs, file vicini) |
| **?** | questa pagina |

## Conferme prima dell'apertura

- Database **in cui stai lavorando**: chiede se aprirne una seconda copia (di solito non serve).
- Database **già aperto** (file di blocco presente): chiede conferma; aprire due volte un backend va bene
  in sola consultazione, ma evitare di modificarne la struttura mentre altri lo usano.
- Database **che manca**: avvisa e non fa nulla.

Il database si apre con il programma associato ai file `.mdb`/`.accdb` (Access), quindi con le sue opzioni di avvio.
