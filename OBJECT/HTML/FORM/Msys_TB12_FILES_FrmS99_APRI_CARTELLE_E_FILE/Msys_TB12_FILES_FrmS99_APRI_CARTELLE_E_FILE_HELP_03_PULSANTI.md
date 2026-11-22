---
titolo: APRI CARTELLE E FILE - pulsanti e caselle
menu: Pulsanti
guida: Guida della sottomaschera APRI CARTELLE E FILE
sottotitolo: Sottomaschera <b>Msys_TB12_FILES_FrmS99_APRI_CARTELLE_E_FILE</b> - ogni comando, uno per uno
versione: 2.0 del 22/11/2026
---
> Ogni pulsante ha anche un suggerimento: basta fermare il mouse sopra. Il nome tra parentesi è quello del controllo
> nella form (utile per chi modifica il codice).

## Intestazione

| Comando | Cosa fa |
|---|---|
| **? GUIDA** (`Cmd_HELP`) | apre la guida generale della pagina |
| **? PULSANTI** (`Cmd_HELP_PULSANTI`) | apre questa pagina |

## Progetto

| Comando | Cosa fa |
|---|---|
| **PROGETTO** (`Cbo_PROGETTO`) | progetto mostrato. All'apertura è il progetto ospite; si può scegliere un altro progetto del registro TB12 (usa il suo `PATH_DB`). Senza registro collegato c'è solo il progetto ospite |
| **OSPITE** (`Cmd_OSPITE`) | torna al progetto in cui si trova la form |
| Cartella progetto (`Txt_CARTELLA_PROGETTO`) | cartella del progetto, sola lettura |

## Database del progetto

| Comando | Cosa fa |
|---|---|
| elenco (`Lst_DATABASE`) | database del progetto, backend, registro TB12, altri database della cartella. Clic = seleziona, doppio clic = apre |
| **APRI DATABASE** (`Cmd_APRI_DB`) | apre il database selezionato in una nuova finestra di Access (con conferma se è già aperto o se è quello corrente) |
| **VAI ALLA SUA CARTELLA** (`Cmd_CARTELLA_DB`) | mostra a destra la cartella del database selezionato |
| **?** (`Cmd_HELP_DB`) | help su frontend e backend |

## Vai alle cartelle del progetto

| Comando | Va a |
|---|---|
| **PROGETTO** (`Cmd_VAI_PROGETTO`) | cartella del progetto |
| **MDB** (`Cmd_VAI_MDB`) | cartella del database |
| **OBJECT** (`Cmd_VAI_OBJECT`) | `<progetto>\OBJECT` |
| **HELP HTML** (`Cmd_VAI_HTML`) | `<progetto>\OBJECT\HTML` |
| **LOGS** (`Cmd_VAI_LOGS`) | `<cartella del database>\Logs` |

## Cartella mostrata

| Comando | Cosa fa |
|---|---|
| percorso (`Txt_CARTELLA`) | cartella mostrata; si può scrivere un percorso e premere Invio |
| **SU** (`Cmd_SU`) | cartella superiore |
| **SFOGLIA...** (`Cmd_SFOGLIA`) | sceglie la cartella con la finestra di Windows |
| **ESPLORA** (`Cmd_ESPLORA`) | apre la cartella mostrata in Esplora file |
| **Filtro file** (`Txt_FILTRO`) | filtro dei file, es. `*.pdf`; Invio per applicarlo; le cartelle si vedono sempre |
| **AGGIORNA** (`Cmd_AGGIORNA`) | rilegge elenco e database |
| elenco (`Lst_CONTENUTO`) | sottocartelle e file. Clic = seleziona, doppio clic = entra nella cartella o apre il file |
| **?** (`Cmd_HELP_NAV`) | help sulla navigazione |

## Elemento selezionato

| Comando | Cosa fa |
|---|---|
| **Selezionato** (`Txt_SELEZIONATO`) | percorso dell'ultimo elemento cliccato (cartella, file o database), sola lettura |
| **APRI** (`Cmd_APRI`) | cartella = Esplora file, database = Access, altri file = programma associato |
| **SCEGLI E APRI FILE...** (`Cmd_SCEGLI_FILE`) | sceglie un file con la finestra di Windows e lo apre |
| **PROPRIETA'** (`Cmd_PROPRIETA`) | informazioni sul file o sulla cartella |
| **COPIA PERCORSO** (`Cmd_COPIA_PERCORSO`) | copia il percorso negli appunti |

## Riga di stato

`Lbl_STATO`, in fondo alla pagina: dice sempre cosa è successo (cartelle e file trovati, file aperto, cartella
inesistente, errore della classe FILE).
