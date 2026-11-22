---
titolo: Pagina PROGETTI - i microprogetti del registro
menu: Indice
guida: Guida della pagina PROGETTI
sottotitolo: Sottomaschera <b>Msys_TB12_FILES_FrmS01_PROGETTI</b> - pagina 1 della form unica in Msys_TB12_FILES
versione: 1.0 del 22/11/2026
---
> **A cosa serve.** È l'elenco dei microprogetti che usano la form unica dei servizi. Ogni riga dice
> **come si chiama il progetto**, **dove si trova il suo database** e **che titolo** ha la form in quel progetto.
> Da qui, con il pulsante **DISTRIBUISCI**, si installano in un microprogetto le classi, il modulo e la form.

Tabella: `Msys_TB12_FILES_PROGETTI` (fisica in TB12, collegata in ogni microprogetto).

## I campi

| Campo | Cosa contiene | Esempio |
|---|---|---|
| `PROGETTO` | nome del file del database **senza estensione**. Deve coincidere esattamente: è così che la form riconosce in quale progetto si trova. Unico. | `MSys_TB99_LINK` |
| `TITOLO_FORM` | titolo mostrato nella barra e nell'intestazione della form in quel progetto | `SERVIZI TB99 LINK` |
| `PATH_DB` | percorso completo del database: serve a DISTRIBUISCI | `C:\CASA\...\MSys_TB99_LINK\MDB\MSys_TB99_LINK.mdb` |
| `PAGINA_INIZIALE` | numero della pagina (`ORDINE`) aperta all'avvio; se non è attiva si apre la prima attiva | `1` |
| `ATTIVO` | casella: progetto in uso | ☑ |
| `DESCRIZIONE` | a cosa serve il microprogetto | `catalogo delle tabelle collegate` |

Nella tabella ci sono anche `DATA_INS`, `DATA_MOD` e `NOTE`.

## Il pulsante DISTRIBUISCI

Su ogni riga. Esegue `SERVIZI_Distribuisci_pf` verso il database scritto in `PATH_DB`:

1. **copia** (sostituendo quelli con lo stesso nome) tutti gli oggetti attivi della pagina **OGGETTI DA DISTRIBUIRE**:
   le 4 classi `MSys_TB12_Cls01..04`, il modulo `MSys_TB12_Mdl03_SERVIZI`, la form `Msys_TB12_FILES_FrmM01_GESTIONI`;
2. **collega** al database TB12 le tabelle del registro (righe di tipo `COLLEGA`);
3. **aggiorna** `PATH_DB` del progetto nel registro.

Alla fine mostra il riepilogo: una riga `OK` o `ERRORE` per ogni oggetto.

**Attenzione**

- Il database di destinazione deve essere **chiuso** (se è aperto compare un avviso e la copia può non riuscire).
- La copia **sostituisce** gli oggetti con lo stesso nome: le modifiche alle classi si fanno solo in TB12.
- Sulla riga del progetto base (`Msys_TB12_FILES`) il pulsante non fa nulla: TB12 ha già tutto.

## Quando si usa

- **Nuovo microprogetto**: si aggiunge la riga (bastano `PROGETTO`, `TITOLO_FORM`, `PATH_DB`), poi DISTRIBUISCI,
  poi si registrano le sue pagine nella pagina **SERVIZI (PAGINE)**.
- **Classi o form migliorate in TB12**: DISTRIBUISCI su ogni progetto per aggiornarli.
- **Database spostato**: si corregge `PATH_DB` (oppure si rifà DISTRIBUISCI).

Se un database apre la form senza essere registrato, la riga viene aggiunta da sola con `PATH_DB` già compilato.
