---
titolo: APRI CARTELLE E FILE - navigazione
menu: Navigazione
guida: Guida della sottomaschera APRI CARTELLE E FILE
sottotitolo: Sottomaschera <b>Msys_TB12_FILES_FrmS99_APRI_CARTELLE_E_FILE</b> - come muoversi tra cartelle e file
versione: 2.0 del 22/11/2026
---
> **In breve.** La parte destra è un piccolo Esplora file limitato a ciò che serve: si parte dalla cartella del
> progetto, si entra nelle cartelle con un doppio clic, si apre un file con un doppio clic.

## Le cartelle del progetto

La form ricava le cartelle dal database del progetto, seguendo la struttura MSys:

```
<progetto>\                 PROGETTO   (es. C:\CASA\...\MSYS\MSys_TB99_LINK)
   MDB\                     MDB        cartella del database
      Logs\                 LOGS       log delle classi
   OBJECT\                  OBJECT     sorgenti in testo (FORMS, MODULES, ...)
      HTML\                 HELP HTML  help del progetto
```

Se il database non è in una cartella che si chiama `MDB`, la cartella del progetto è quella del database.

| Pulsante | Va a |
|---|---|
| **PROGETTO** | cartella principale del progetto (è quella mostrata all'apertura) |
| **MDB** | cartella del database del progetto |
| **OBJECT** | `<progetto>\OBJECT` |
| **HELP HTML** | `<progetto>\OBJECT\HTML` |
| **LOGS** | `<cartella del database>\Logs` |

Se una cartella non esiste, la riga di stato lo dice e l'elenco resta com'era.

## La cartella mostrata

- La casella in alto contiene il percorso della cartella mostrata. **Si può scrivere un percorso** (anche di un
  altro disco) e premere **Invio**.
- **SU** sale alla cartella superiore (fino alla radice del disco).
- **SFOGLIA...** apre la finestra di Windows per scegliere una cartella.
- **ESPLORA** apre la cartella mostrata in Esplora file di Windows.

## L'elenco

| Colonna | Contenuto |
|---|---|
| Tipo | `[cartella]` oppure l'estensione del file (MDB, PDF, TXT, HTML ...) |
| Nome | nome della cartella o del file |
| Dimensione e data | dimensione del file e data dell'ultima modifica |

Prima le sottocartelle, poi i file. La riga di stato riporta quante cartelle e quanti file ci sono.

- **Clic**: seleziona (il percorso va in **Selezionato**).
- **Doppio clic su una cartella**: entra.
- **Doppio clic su un file**: lo apre con il programma associato; i database (`.mdb`, `.accdb`, `.mde`, `.accde`)
  si aprono in una nuova finestra di Access, con le stesse conferme della parte DATABASE.

## Il filtro

La casella **Filtro file** limita i **file** mostrati (le cartelle si vedono sempre). Si conferma con **Invio**.

| Filtro | Mostra |
|---|---|
| `*` | tutti i file (predefinito) |
| `*.mdb` | solo i database mdb |
| `*.pdf` | solo i PDF |
| `*TB99*` | i file che contengono TB99 nel nome |
| `MSys_DF0?.mdb` | MSys_DF01.mdb ... MSys_DF09.mdb (`?` = un carattere) |

Maiuscole e minuscole sono indifferenti.

## Azioni sull'elemento selezionato

| Pulsante | Cosa fa |
|---|---|
| **APRI** | cartella = Esplora file; database = nuova finestra di Access; altri file = programma associato |
| **SCEGLI E APRI FILE...** | finestra di Windows che parte dalla cartella mostrata; il file scelto viene aperto e l'elenco si sposta nella sua cartella |
| **PROPRIETA'** | file: percorso, dimensione, date, attributi, lunghezza del percorso. Cartella: numero di sottocartelle e file, data, attributi |
| **COPIA PERCORSO** | copia negli appunti il percorso in **Selezionato** (poi Ctrl+V dove serve) |
| **AGGIORNA** | rilegge l'elenco e i database (dopo aver creato o cancellato file) |
