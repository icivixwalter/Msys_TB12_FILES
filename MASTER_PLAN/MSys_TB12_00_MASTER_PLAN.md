# MSys_TB12 – Master Plan delle classi

**Livello superiore (top down)**: [Master plan generale MSYS](../../../00_PROGETTO_MASTER_PLAN/MSys_DEF_MSYS_PROJECT/MASTER_PLAN/MSYS_00_MASTER_PLAN.html) - regole valide per tutti i microprogetti · [Struttura delle cartelle e collegamenti](../../../00_PROGETTO_MASTER_PLAN/MSys_DEF_MSYS_PROJECT/MASTER_PLAN/MSYS_05_STRUTTURA_E_COLLEGAMENTI.html) · [Aggiornamenti](../../../00_PROGETTO_MASTER_PLAN/MSys_DEF_MSYS_PROJECT/MASTER_PLAN/MSYS_00_MASTER_PLAN.html#12-aggiornamenti-per-anno-e-data)

**Promemoria REGOLE - Regole di programmazione**: tutto il microprogetto segue le regole di programmazione: nomi, codice a 64 bit, codice in testo, hash, navigatore e salvataggi. [Istruzioni e spiegazione](../../../00_PROGETTO_MASTER_PLAN/MSys_DEF_MSYS_PROJECT/MASTER_PLAN/MSYS_00_CLAUDE_REGOLE.html)

**Promemoria R6 - Documentazione e navigazione**: il master plan generale da' la vista dall'alto e la macro struttura, questo master plan il dettaglio e la micro struttura del microprogetto (menu MSYS a sinistra > microprogetto > Struttura della cartella); ogni spiegazione sta in un solo posto, altrove solo il link. [Istruzioni e spiegazione](../../../00_PROGETTO_MASTER_PLAN/MSys_DEF_MSYS_PROJECT/MASTER_PLAN/MSYS_00_CLAUDE_REGOLE.html#r6-documentazione-di-ogni-microprogetto)

**Promemoria R8 - Servizi tra microprogetti**: per usare dati, classi o form di un altro microprogetto non si copia niente: dati collegati, classi TB12, oppure si apre il proprietario come programma separato con un parametro (es. navigare con TB99 dentro DF13); guida per il cliente e per il proprietario e catalogo dei servizi. [Istruzioni e spiegazione](../../../00_PROGETTO_MASTER_PLAN/MSys_DEF_MSYS_PROJECT/MASTER_PLAN/MSYS_00_CLAUDE_REGOLE.html#01d-servizi-tra-microprogetti-come-si-offrono-e-come-si-usano)

**Regole generali di tutti i microprogetti**: [Master Plan MSYS](../../MSys_AA_PROJECT_E_MASTER_PLAN/MASTER_PLAN/MSYS_00_MASTER_PLAN.html), sezione 01b (R1-R7). Questo documento le applica a TB12 e aggiunge solo le regole proprie di TB12.

Microprogetto **TB12_FILES** del progetto master MSYS. È la **libreria di classi di base**: classi per il log, per file e cartelle, per i database, per gli oggetti di Access e per i controlli prima dell'uso. Le classi funzionano in Access a 32 e 64 bit e vengono **esportate nei microprogetti clienti** (TB01_LLPP, TB02, ...), dove lavorano sui file e sui dati del cliente.

Aggiornato il 06/12/2026 (regole TB12 → clienti, pulsante MASTER PLAN). Classi verificate il 15/11/2026. Test automatici: **68 verifiche, 68 superate**.

## In breve

1. **Si modifica solo qui.** Le classi nascono e si correggono solo in `Msys_TB12_FILES.mdb`; lo stesso file si porta tra casa e ufficio con GitHub.
2. **Ai clienti vanno solo le classi.** Il microprogetto TB30 copia le classi di TB12 in TB01_LLPP (o in un altro cliente). Moduli e form restano in TB12.
3. **Il cliente lavora da solo.** TB01_LLPP non apre TB12: usa la propria copia delle classi, che lavora sui file, sulle form e sulle query di TB01.
4. **Ogni classe scrive il log con `Cls01_LOG`**, nella cartella `Logs` del database in cui gira.
5. **Prima di usare un oggetto si controlla** con `cls05_GestioneOggettiAccess`: se la form o la query non c'è, compare un avviso, l'operazione si annulla e il log dice da quale punto del codice è partita la richiesta.

## Come aprire questo documento

Dalla form **`Msys_TB12_FILES_FrmM01_GESTIONI`**, pulsante **MASTER PLAN** in alto a destra (accanto a HELP PAGINA e CLASSI). Passando il mouse sul pulsante compare la descrizione del documento.

| Pulsante | Apre |
| --- | --- |
| **HELP PAGINA** | l'help della pagina della form che si sta guardando |
| **CLASSI** | l'indice degli help delle classi (`OBJECT\HTML\INDICE_MODULE.html`) |
| **MASTER PLAN** | questo documento (`MASTER_PLAN\MSys_TB12_00_MASTER_PLAN.html`) |

Il pulsante chiama `SERVIZI_ApriMasterPlan_pf` del modulo `MSys_TB12_Mdl03_SERVIZI`. Il documento si cerca prima nella cartella di TB12 (ricavata dal collegamento alle tabelle del registro), poi nella cartella del progetto corrente. Se non esiste compare un avviso che spiega come generarlo.

![La form FrmM01_GESTIONI con il pulsante MASTER PLAN in alto a destra](IMMAGINI/01_FrmM01_GESTIONI_pulsante_MASTER_PLAN.png)

**Per aggiornare il documento**: si modifica il file `MSys_TB12_00_MASTER_PLAN.md` e si lancia `MASTER_PLAN\STRUMENTI\GENERA_HTML.bat`. Le immagini vanno in `MASTER_PLAN\IMMAGINI\` con il nome indicato nei riquadri "Screenshot da aggiungere".

## TB12 e i microprogetti clienti (regole decise il 06/12/2026)

**TB12 è la libreria di classi di base di MSYS.** Il suo prodotto sono le **classi**; moduli e form servono solo a TB12 per mantenerle.

| In TB12 | Si esporta ai clienti? | A cosa serve |
| --- | --- | --- |
| Classi `MSys_TB12_Cls01_LOG` ... `MSys_TB12_cls05_GestioneOggettiAccess` | **Sì, solo queste** | il lavoro vero: log, file, database, oggetti, controlli prima dell'uso |
| Moduli `MSys_TB12_Mdl##_*` | No | ausiliari di TB12: test, help, controllo duplicati, reimportazione da `OBJECT\CLASSI`, servizi delle form |
| Form `Msys_TB12_FILES_Frm*` | No | pannello di gestione di TB12 |
| Tabelle `Msys_TB12_FILES*` | No (eventualmente si collegano) | dati di TB12 |

### Come un cliente usa TB12 (esempio TB01_LLPP)

```
  Msys_TB12_FILES  (proprietario delle classi: si modificano SOLO qui)
        |
        |  esportazione delle sole classi, fatta dal microprogetto TB30 (export/import)
        v
  TB01_LLPP  (cliente)  contiene una COPIA delle classi TB12, non le form e non i moduli
        |
        |  Dim fs As New MSys_TB12_Cls02_FILE
        |  sFile = fs.SelezionaFile(...)      -> finestra standard di Windows "Apri file",
        |                                        aperta dentro l'Access di TB01 (Application.FileDialog)
        v
  i file, le cartelle, i log sono quelli di TB01:
  CurrentProject / CurrentDb = il database di TB01, Logs\ = la cartella Logs di TB01
```

- Il cliente **non apre TB12** e TB12 non deve essere presente sul PC del cliente: le classi copiate bastano.
- Le classi lavorano sempre sul database **in cui girano**: in TB12 gestiscono i file di TB12, esportate in TB01 gestiscono i file di TB01, in TB02 quelli di TB02.
- Le form di TB12 non servono ai clienti: una finestra di scelta file o cartella si ottiene con `Cls02_FILE.SelezionaFile`, `SelezionaFileMultipli`, `SelezionaCartella`, `SalvaConNome`.

![La finestra standard di Windows aperta da Cls02_FILE.SelezionaFile dentro TB01_LLPP](IMMAGINI/02_TB01_SelezionaFile.png)

### Esempio completo: TB01_LLPP sceglie un file e lo registra

1. **In TB12** la classe `MSys_TB12_Cls02_FILE` è pronta e provata (`TEST_TUTTI`).
2. **TB30 esporta** le classi di TB12 in `TB01_LLPP.mdb`. In TB01 compaiono `MSys_TB12_Cls01_LOG`, `MSys_TB12_Cls02_FILE`, ... e nient'altro di TB12.
3. **Nel codice di una form di TB01**:

```vba
Private Sub cmdScegliAtto_Click()
    Dim fs As New MSys_TB12_Cls02_FILE
    Dim sFile As String
    sFile = fs.SelezionaFile("Documenti PDF (*.pdf)", "*.pdf")   ' finestra di Windows, dentro TB01
    If Len(sFile) = 0 Then Exit Sub                               ' l'utente ha annullato
    Me.txtPercorsoAtto = sFile
End Sub
```

4. **Il risultato** (il percorso scelto) resta in TB01. Se qualcosa va storto, la riga di log finisce in `<cartella di TB01>\Logs\MSys_TB12_Cls02_FILE_AAAA_MM_GG.txt`.
5. **Se la classe va corretta**: si corregge in TB12, si prova, e TB30 la riesporta in TB01 e negli altri clienti. La copia in TB01 non si tocca mai a mano.

### Domande frequenti

| Domanda | Risposta |
| --- | --- |
| TB01 apre TB12 per usare le classi? | **No.** TB01 ha una copia delle classi; TB12 può anche non esserci sul PC. |
| TB01 può usare le form di TB12? | **No**, e non serve: le finestre di scelta file e cartella le apre `Cls02_FILE`. Le form di TB01 sono di TB01. |
| Dove scrivono i log le classi esportate? | Nella cartella `Logs` accanto al database di TB01. |
| Se correggo una classe in TB01? | Non va fatto: la correzione si perde alla prossima esportazione. Si corregge in TB12. |
| Come so se TB01 ha classi vecchie? | Con la costante `VERSIONE` di ogni classe, che TB30 confronta con quella di TB12. |
| I moduli di TB12 (test, help, duplicati) vanno in TB01? | No, servono solo a mantenere TB12. |

### Perché l'esportazione e non il riferimento a una libreria

Access permette anche di usare TB12 come **libreria** (in TB01: editor VBA › Strumenti › Riferimenti › `Msys_TB12_FILES.mdb`), con una funzione "costruttore" per ogni classe. È stato scartato perché:

| | Libreria (riferimento) | **Esportazione con TB30 (scelta)** |
| --- | --- | --- |
| Se TB12 si sposta o manca | TB01 non compila più | TB01 funziona lo stesso |
| Casa / ufficio con GitHub | serve lo stesso percorso su tutti i PC | indifferente |
| "Un errore in un microprogetto non blocca gli altri" | non rispettato | rispettato |
| Copie del codice | una | una per cliente: si tengono allineate con `VERSIONE` |

### Regole per le classi esportabili

Queste regole sono la **R4 del master plan generale MSYS**, riportate qui con i dettagli di TB12. Se cambiano, si cambiano prima nel master plan generale.

1. **Dipendenze**: `Cls01_LOG` non dipende da niente; tutte le altre classi dipendono **solo** da `Cls01_LOG`. Nessuna classe usa moduli, form o tabelle di TB12. Si esporta sempre l'insieme delle classi.
2. **Log unico**: ogni classe scrive il log con un oggetto privato `MSys_TB12_Cls01_LOG` (`NomeBase` = nome della classe), file `Logs\<classe>_AAAA_MM_GG.txt` nella cartella del cliente. `Mdl96_LOG_CONDIVISO` non si usa.
3. **Niente blocchi**: le classi restituiscono `True`/`False` e il motivo in `UltimoErrore`. I messaggi a video passano dalla proprietà `MostraAvvisi` (predefinita `True`; `False` per le elaborazioni senza utente).
4. **Punto di chiamata**: i metodi di controllo ricevono dal chiamante dove sono stati chiamati (es. `"TB01_FrmElencoAtti.cmdAggiorna_Click #03.02#"`), che finisce nel log.
5. **Percorsi**: solo relativi al database in cui gira la classe (`CurrentProject.Path`), mai percorsi di TB12 o di altri progetti scritti nel codice.
6. **Versione**: ogni classe ha la costante `VERSIONE` (es. `"2026.12.06"`); TB30 la confronta per segnalare i clienti con classi vecchie.
7. **Le copie nei clienti non si modificano**: si corregge in TB12, si riesporta con TB30.

### `MSys_TB12_cls05_GestioneOggettiAccess`: controlli prima dell'uso

Scopo: prima di usare un oggetto di Access (form, query, report, controllo) il cliente controlla che esista e sia pronto; se no, avvisa, annulla e scrive nel log, senza errori VBA.

| Metodo previsto | Controlla |
| --- | --- |
| `Esiste(tipo, nome, [percorsoDb])` | l'oggetto esiste (`MSysObjects`), nel db corrente o in uno esterno |
| `FormAperta(nomeForm)` | la form esiste ed è caricata |
| `FormPronta(nomeForm, [nomeControllo])` | esiste, è aperta in visualizzazione Maschera, ha il controllo |
| `ScriviInControllo(nomeForm, nomeControllo, valore, puntoChiamata)` | fa `FormPronta` e solo se va bene scrive il valore |
| `EseguiQuery(nomeQuery, puntoChiamata, [percorsoDb])` | la query esiste, le tabelle collegate sono raggiungibili, poi la esegue |

Esempio 1: la sottoform `tb01_elenco_atti` scrive in una label della MASCHERA MASTER solo se la MASTER è aperta.
Esempio 2: TB01 usa una query di TB05; se non esiste compare *"La query tb01_query non esiste. Procedimento annullato."* e il log scrive:

```
2026-12-06 16:40:12 | Classe: MSys_TB12_cls05_GestioneOggettiAccess | Funzione: EseguiQuery | Pos: TB01_FrmElencoAtti.cmdAggiorna_Click #03.02# | Esito: ERRORE | query tb01_query non trovata: procedimento annullato
```

![L'avviso "La query tb01_query non esiste. Procedimento annullato." mostrato da cls05](IMMAGINI/03_cls05_avviso_query_mancante.png)

Il codice di altri progetti oggi presente in `cls05` (ATTI Tb01, PDF, esportazione XLS) va spostato nei progetti di appartenenza; le funzioni "esiste" di `Cls04_OGGETTI` passeranno da `cls05`.

### Divisione in microprogetti

Le regole sono generali e stanno nel master plan MSYS: R1 (responsabilità e proprietario), R2 (dipendenze in una sola direzione), R3 (dati collegati, codice trasferito con TB30). Per TB12 significano: TB12 non usa mai i clienti, e le copie delle classi nei clienti non si modificano.

### Stato dei lavori

| Passo | Stato |
| --- | --- |
| Moduli `Mdl97` e `Mdl98` in TB12 | fatto 06/12/2026 |
| Pulsante MASTER PLAN in `FrmM01_GESTIONI` con descrizione al passaggio del mouse | fatto 06/12/2026 |
| Screenshot in `MASTER_PLAN\IMMAGINI\` (01, 02, 03) | da fare |
| Log di `Cls02`, `Cls03`, `Cls04` tramite `Cls01_LOG`; eliminare `Mdl96` | da fare |
| Togliere `MsgBox` / `Forms!` dalle classi (regola 3) | da fare |
| Riscrivere `cls05` con i metodi di controllo e i test | da fare |
| Costante `VERSIONE` in ogni classe; classi esportate in `OBJECT\CLASSI` | da fare |
| Esportazione delle sole classi spostata in TB30 (oggi `SERVIZI_Distribuisci_pf` copia tutti gli oggetti TB12) | da fare |

## Le quattro classi

| Classe | Cosa fa | Sostituisce |
| --- | --- | --- |
| `MSys_TB12_Cls01_LOG` | log per il codice applicativo: errori con la posizione nel codice, messaggi, file personalizzati, pulizia | `MSys_TB99_LINK_CLASSE_clsLogger`, `CLASSE_clsLogger` |
| `MSys_TB12_Cls02_FILE` | file e cartelle con API Windows Unicode a 32 e 64 bit, percorsi oltre 260 caratteri, attributi, date, elenchi, apertura, finestre di selezione | `MSys_TB99_LINK_CLASSE_clsFileSystem`, `CLASSE_clsFileSystem` |
| `MSys_TB12_Cls03_DATABASE` | database corrente o esterno: recordset, SQL, query singole o in elenco, transazioni, tabelle collegate, compattazione | `MSys_TB99_LINK_CLASSE_clsDatabase`, `MSys_TB99_LINK_CLASSE_ClsManager`, `CLASSE_ClsManager` |
| `MSys_TB12_Cls04_OGGETTI` | oggetti di Access tra database: elenco, esistenza, importazione, esportazione, accodamento di gruppo, inventario in tabella | `MSys_TB99_LINK_CLASSE_clsDBInspector`, `CLASSE_CLASSE_clsDBInspector` |
| `MSys_TB12_Mdl01_TEST` | modulo di test unico per le quattro classi | `CLSModulo_GESTIONE_OGGETTI_TEST_TutteLeClassi`, `TEST_clsFileSystem` |

Le versioni precedenti sono state tolte dal database e salvate in testo in `OBJECT\CLASSI_PRECEDENTI_2026_11_14_23_26_43\`.

## Altre classi e moduli (aggiornato il 06/12/2026)

| Oggetto | Cosa fa | Provenienza |
| --- | --- | --- |
| `MSys_TB12_cls05_GestioneOggettiAccess` | gestione delle classi/oggetti Access: controlla se form, tabelle, query, moduli esistono nel database corrente o esterno | nome definitivo (prima `CLASSE_clsGestioneOggettiAccess`) |
| `MSys_TB12_Mdl00_GESTIONE_OGGETTI_TEST_TutteLeClassi` | test storico su `Cls02_FILE` | riferimenti corretti a `MSys_TB12_Cls02_FILE` il 06/12/2026 |
| `MSys_TB12_Mdl02_HELP` | apertura degli help HTML delle form e delle classi | |
| `MSys_TB12_Mdl03_SERVIZI` | servizi delle form e distribuzione TB12 → altri progetti (`SERVIZI_Distribuisci_pf`) | |
| `MSys_TB12_Mdl96_LOG_CONDIVISO` | `LOG_Scrivi_Condiviso` e `LOG_Cartella_Condiviso`: scrittura del log in un solo punto | |
| `MSys_TB12_Mdl97_CONTROLLO_DUPLICATI_CLASSI` | segnala procedure con lo stesso nome e blocchi di codice copiati tra le classi; rapporto in `Logs\CONTROLLO_DUPLICATI_CLASSI_<data>.txt` | |
| `MSys_TB12_Mdl98_REIMPORTA_UNO` | manutenzione: reimporta un solo `.cls`/`.bas` da `OBJECT\CLASSI\` (funziona solo in un file con `- Copia` nel nome) | |

## Come si collegano

```
                 codice dell'applicazione (form, moduli)
                    |          |            |            |
                    v          v            v            v
          Cls01_LOG   Cls02_FILE   Cls03_DATABASE   Cls04_OGGETTI      <- nessuna dipende dalle altre
                    \          |            |            /
                     \         |            |           /
                      v        v            v          v
                 <cartella del database>\Logs\
                   MSys_TB12_Cls01_LOG_ERRORI_AAAA_MM_GG.txt  (o <NomeBase>_ERRORI_...)
                   MSys_TB12_Cls02_FILE_AAAA_MM_GG.txt
                   MSys_TB12_Cls03_DATABASE_AAAA_MM_GG.txt
                   MSys_TB12_Cls04_OGGETTI_AAAA_MM_GG.txt
                   MSys_TB12_Mdl01_TEST_AAAA_MM_GG.txt
```

Le classi sono **indipendenti**: ognuna ha il proprio log interno, quindi in un altro progetto si può importare anche una sola classe. La `Cls01_LOG` serve al codice dell'applicazione, non alle altre classi.

## Regole comuni a tutte le classi

- **Nomi**: `MSys_TB12_Cls##_DESCRIZIONE`, secondo la grammatica del Master Plan MSys (progetto, mini-progetto, tipo e numero, descrizione).
- **Indice in testata**: ogni classe elenca sezioni `#SS#`, paragrafi `#SS.PP#` e sottoparagrafi `#SS.PP.ss#` con una descrizione breve. Nel codice ogni punto ha la stessa etichetta: si trova con Ctrl+F.
- **Log**: una riga per evento, identica in `Debug.Print` e nel file:
  `2026-11-15 10:30:12 | Classe: MSys_TB12_Cls02_FILE | Funzione: CopiaFile | Pos: 06.01.03 | Esito: ERRORE | copia non riuscita (errore Windows 80): ...`
- **Esiti**: `INIZIO`, `OK`, `INFO`, `AVVISO`, `ERRORE`, `FINE`.
- **Posizione dell'errore**: ogni procedura aggiorna la posizione corrente; in caso di errore il log scrive `codice fermo a #SS.PP.ss#` e la proprietà `UltimoErrore` la riporta al chiamante.
- **Livello di dettaglio**: per impostazione si scrivono gli esiti delle operazioni e tutti gli errori. Con `LogDettagliato = True` si scrive anche ogni passo intermedio.
- **Cartella Logs**: creata automaticamente se manca. Si può cambiare con la proprietà `CartellaLog`.

## Struttura della cartella

```
MSys_TB99_LINK\
├─ 00_DOC_MASTER_PLAN\        questo documento e una scheda per classe (.md e .html)
│  ├─ ESEMPI\                 un file .txt di esempi per ogni classe
│  └─ STRUMENTI\              GENERA_HTML.bat + md2html.py: rigenera gli .html dai .md
├─ MDB\
│  ├─ MSys_TB99_LINK.mdb     classi, modulo di test, form
│  ├─ Logs\                   log delle classi e dei test
│  └─ BACKUP_CLAUDE_...\      copia del database prima della modifica
└─ OBJECT\
   ├─ CLASSI\                 le 4 classi e il test in .cls/.bas, pronti da importare
   └─ CLASSI_PRECEDENTI_...\  le classi sostituite, in testo
```

## Difetti corretti rispetto alle classi precedenti

1. **Percorsi lunghi non funzionanti**: la classe FileSystem usava le API ANSI (`...A`), che non accettano il prefisso `\\?\`. Ora tutte le API sono Unicode (`...W`).
2. **Scrittura fuori memoria**: `GetFileAttributesEx` riceveva una variabile di 4 byte al posto di una struttura di 36. Ora riceve la struttura `WIN32_FILE_ATTRIBUTE_DATA` completa.
3. **Copia, spostamento, eliminazione e creazione oltre 260 caratteri**: passavano da `FileSystemObject`, che non li supporta. Ora usano `CopyFileW`, `MoveFileExW`, `DeleteFileW`, `CreateDirectoryW`, `RemoveDirectoryW`.
4. **Finestra di selezione a 64 bit**: la struttura `OPENFILENAME` aveva `lCustData` come `Long` e la dimensione calcolata con `Len`. Ora le finestre usano `Application.FileDialog`, che funziona a 32 e 64 bit, con selezione multipla e scelta della cartella.
5. **CreaCartella**: non creava le cartelle intermedie. Ora le crea tutte.
6. **DBInspector**: eseguiva tre query di accodamento che nel database non esistono. Ora elenca gli oggetti e li scrive direttamente nell'inventario, senza doppioni.
7. **Manager**: aveva scritte nel codice 15 query di un altro progetto (PRES3000, LLPP_ATTI). Ora l'elenco si passa a `EseguiElencoQuery`.
8. **Logger**: in caso di errore mostrava un messaggio che bloccava il programma. Ora scrive un file di emergenza in `%TEMP%` e non si ferma.

## Test

- **Automatici**: nella finestra Immediata `TEST_TUTTI` (oppure `TEST_Cls02_FILE` per una sola classe). Lavorano in `%TEMP%` e su oggetti `zz_TEST_*`, che vengono eliminati alla fine. Il test della classe FILE crea davvero un percorso di 332 caratteri e ci copia, sposta ed elimina file.
- **Interattivi**: `TEST_INTERATTIVI` apre le finestre di selezione, la scheda proprietà e una cartella di oltre 280 caratteri in Esplora file.
- **Risultato**: `Logs\MSys_TB12_Mdl01_TEST_AAAA_MM_GG.txt`, una riga per verifica con la posizione (es. `04.02.02`) e OK o KO. Nei log delle classi alcune righe `ERRORE` e `AVVISO` sono volute: sono i test dei casi di errore.

## Come usare le classi in un altro progetto

1. Nell'editor VBA del progetto di destinazione: **File › Importa file…** e scegli i `.cls` in `OBJECT\CLASSI\`.
2. Per `Cls03_DATABASE` e `Cls04_OGGETTI` serve il riferimento DAO (**Strumenti › Riferimenti › Microsoft Office … Access database engine Object Library**), presente di norma in ogni database Access.
3. **Debug › Compila**. Gli esempi pronti sono in `00_DOC_MASTER_PLAN\ESEMPI\`.

## Da decidere

- ~~Usare `Mdl96_LOG_CONDIVISO` nelle classi~~ → deciso il 06/12/2026: il log passa da `Cls01_LOG` (vedi "Regole per le classi esportabili").
- ~~Portare `FrmS04_SERVIZI` e le query `MSysObjects_Qry01_05/06`~~ → non previste in TB12: la form è la `fileDialog` con ancora il percorso `Y:\` di LLPP e le API ANSI; le query fanno ciò che `Cls04`/`cls05` fanno nel codice e non hanno il prefisso TB12.

- La form `fileDialog` contiene codice di un altro progetto (Codice Opera LLPP) con proprie API e propri log. Si può collegare a `MSys_TB12_Cls02_FILE` oppure spostarla nel progetto LLPP.
- La form `MSys_TB99_LINK_FrmM01_GESTIONI` segue ancora il vecchio schema di nome. Secondo la grammatica diventerebbe `MSys_TB12_Frm01_M01_GESTIONI`.
- `AccodaTuttiGliOggetti` scrive in `Msys_TB03_ELENCO_ObjProgetti`: in questo database la tabella non è collegata. Va collegata, oppure si indica un'altra tabella con la proprietà `TabellaElenco`.
