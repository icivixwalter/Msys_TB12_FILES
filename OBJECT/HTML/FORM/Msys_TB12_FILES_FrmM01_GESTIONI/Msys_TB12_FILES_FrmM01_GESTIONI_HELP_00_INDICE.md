---
titolo: Help della form unica dei servizi MSys
menu: Indice
guida: Guida della form GESTIONE SERVIZI
sottotitolo: Form <b>Msys_TB12_FILES_FrmM01_GESTIONI</b> - database Msys_TB12_FILES (progetto base)
versione: 1.1 del 22/11/2026
---
> **A cosa serve la form.** È la form **unica** dei servizi di tutti i microprogetti MSys. È identica in ogni
> database: all'apertura legge il **registro dei servizi** (tabelle del progetto base TB12) e mostra solo le pagine
> del progetto in cui si trova. Le personalizzazioni si fanno nel registro, mai nella form.

## Com'è fatta

- **Intestazione**: titolo (dal registro), filtro, **RESET**, **HELP PAGINA**, **CLASSI**.
- **Corpo**: un controllo a schede con 12 pagine fisse (`Pag_01` ... `Pag_12`), ognuna con una sottomaschera
  (`SottoForm_01` ... `SottoForm_12`). Le pagine non registrate restano nascoste.
- **Codice**: solo tre righe (`Form_Load`, i due pulsanti); tutto il lavoro lo fa il modulo `MSys_TB12_Mdl03_SERVIZI`.

## Il registro dei servizi

Le tre tabelle sono **fisiche in `Msys_TB12_FILES.mdb`** e **collegate** in ogni microprogetto.

| Tabella | Un record per | Campi principali |
|---|---|---|
| `Msys_TB12_FILES_PROGETTI` | microprogetto | `PROGETTO` (nome del database senza estensione), `TITOLO_FORM`, `PATH_DB`, `PAGINA_INIZIALE`, `ATTIVO` |
| `Msys_TB12_FILES` | pagina della form | `PROGETTO`, `ORDINE` (1..12 = `Pag_01`..`Pag_12`), `CAPTION`, `SOTTOFORM`, `DESCRIZIONE` (suggerimento), `HELP_TIPO`, `HELP_OGGETTO`, `HELP_PAGINA`, `ATTIVO` |
| `Msys_TB12_FILES_OGGETTI` | oggetto da distribuire | `ORDINE`, `TIPO` (`MODULI`, `FORMS`, `QUERY`, `REPORTS`, `MACRO` = si copia; `COLLEGA` = tabella da collegare), `NOME`, `ATTIVO` |

Regole:

- `PROGETTO` è il nome del file del database senza estensione (es. `MSys_TB99_LINK`): la form lo ricava da sola.
- Al primo avvio in un database non registrato la form aggiunge da sola il record del progetto.
- Se la `SOTTOFORM` indicata non esiste nel database, la pagina compare con **[manca]** nella didascalia.
- Se il progetto non ha pagine attive compare una sola pagina "NESSUN SERVIZIO REGISTRATO".
- `(PROGETTO, ORDINE)` è unico: una sola riga per pagina.

## Le pagine nel progetto base TB12

Ogni pagina ha la sua guida (pulsante **HELP PAGINA** quando la pagina è aperta, oppure i collegamenti qui sotto).

| Pagina | Cosa fa |
|---|---|
| **[PROGETTI](../Msys_TB12_FILES_FrmS01_PROGETTI/Msys_TB12_FILES_FrmS01_PROGETTI_HELP_00_INDICE.html)** | elenco dei microprogetti. Il pulsante **DISTRIBUISCI** di ogni riga copia nel database `PATH_DB` gli oggetti attivi della pagina OGGETTI e collega le tre tabelle del registro. Il database di destinazione deve essere **chiuso**. Gli oggetti con lo stesso nome vengono sostituiti. |
| **[SERVIZI (PAGINE)](../Msys_TB12_FILES_FrmS02_SERVIZI/Msys_TB12_FILES_FrmS02_SERVIZI_HELP_00_INDICE.html)** | le pagine della form per ogni progetto: si aggiungono, si cambiano, si disattivano qui. |
| **[APRI CARTELLE E FILE](../Msys_TB12_FILES_FrmS99_APRI_CARTELLE_E_FILE/Msys_TB12_FILES_FrmS99_APRI_CARTELLE_E_FILE_HELP_00_INDICE.html)** | naviga nelle cartelle del progetto, apre file e cartelle, apre frontend e backend. Viene distribuita a tutti i progetti (in TB99 è la pagina 5). |
| **[OGGETTI DA DISTRIBUIRE](../Msys_TB12_FILES_FrmS03_OGGETTI/Msys_TB12_FILES_FrmS03_OGGETTI_HELP_00_INDICE.html)** | il pacchetto copiato da DISTRIBUISCI: le 4 classi, il modulo `MSys_TB12_Mdl03_SERVIZI`, questa form, le 3 tabelle da collegare. |

## Aggiungere un nuovo microprogetto

1. Pagina **PROGETTI**: nuovo record con `PROGETTO`, `TITOLO_FORM`, `PATH_DB`.
2. Pulsante **DISTRIBUISCI** su quella riga (database di destinazione chiuso).
3. Pagina **SERVIZI**: una riga per ogni pagina (`ORDINE`, `CAPTION`, `SOTTOFORM` del microprogetto).
   Se il progetto ha già una vecchia form a schede, dal suo database si può eseguire nella finestra Immediata
   `? SERVIZI_ImportaPagineDaForm_pf("NomeVecchiaForm")`: registra una riga per ogni pagina con didascalia e sottomaschera.
4. Aprire `Msys_TB12_FILES_FrmM01_GESTIONI` nel microprogetto.

## I pulsanti di help

- **HELP PAGINA**: apre `<progetto>\OBJECT\HTML\<HELP_TIPO>\<HELP_OGGETTO>\<HELP_OGGETTO>_HELP_<HELP_PAGINA>.html`
  (se `HELP_OGGETTO` è vuoto usa `SOTTOFORM`); se non c'è, questa guida.
- **CLASSI**: apre l'indice degli help delle classi **nel progetto base TB12**; la cartella si ricava dal
  collegamento della tabella `Msys_TB12_FILES`, quindi funziona da qualsiasi microprogetto.

## Funzioni del modulo MSys_TB12_Mdl03_SERVIZI

| Funzione | Cosa fa |
|---|---|
| `SERVIZI_ImpostaForm_pf(Me)` | imposta titolo, pagine e sottomaschere; restituisce le pagine attive (-1 = registro non disponibile) |
| `SERVIZI_Distribuisci_pf(percorsoDb, progetto, titolo)` | da TB12: copia il pacchetto, collega il registro, registra il progetto; restituisce il riepilogo |
| `SERVIZI_ImportaPagineDaForm_pf(nomeForm)` | registra le pagine di una vecchia form a schede |
| `SERVIZI_RegistraProgetto_pf(...)` | crea il record del progetto (o ne aggiorna il percorso) |
| `SERVIZI_ApriHelpPagina_pf(Me)`, `SERVIZI_ApriHelpClassi_pf()` | help |
| `SERVIZI_Progetto_pf()`, `SERVIZI_PercorsoTB12_pf()`, `SERVIZI_UltimoErrore_pf()` | progetto corrente, database del registro, ultimo errore |
