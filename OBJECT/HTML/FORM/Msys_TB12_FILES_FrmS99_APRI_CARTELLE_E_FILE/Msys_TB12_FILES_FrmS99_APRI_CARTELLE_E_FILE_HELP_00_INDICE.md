---
titolo: APRI CARTELLE E FILE - guida generale
menu: Guida generale
guida: Guida della sottomaschera APRI CARTELLE E FILE
sottotitolo: Sottomaschera <b>Msys_TB12_FILES_FrmS99_APRI_CARTELLE_E_FILE</b> - si distribuisce a tutti i progetti MSys
versione: 2.0 del 22/11/2026 (riscritta sulla classe MSys_TB12_Cls02_FILE)
---
> **A cosa serve.** Da qualunque progetto MSys permette di **muoversi tra le cartelle del progetto**, **aprire file e
> cartelle** e **aprire il frontend e i backend** del progetto, senza conoscerne i percorsi. La sottomaschera non ha
> percorsi scritti nel codice: li ricava dal database in cui si trova (il **progetto ospite**), dalle sue tabelle
> collegate e dal registro dei progetti della TB12.

## Dove si trova

- È una pagina della form unica `Msys_TB12_FILES_FrmM01_GESTIONI` (**APRI CARTELLE E FILE**); si può aprire anche da sola.
- Arriva in ogni progetto con il pulsante **DISTRIBUISCI** della TB12 (è nell'elenco OGGETTI DA DISTRIBUIRE).
- Per mostrarla in un progetto basta una riga nella pagina SERVIZI della TB12 con
  `SOTTOFORM = Msys_TB12_FILES_FrmS99_APRI_CARTELLE_E_FILE`.

## Com'è fatta

```
 PROGETTO [ MSys_TB99_LINK  v ] [OSPITE]   Cartella progetto  C:\...\MSys_TB99_LINK
 +-- DATABASE DEL PROGETTO ----------- [?] -+  +-- CARTELLA MOSTRATA ------------------------------ [?] -+
 | QUESTO DATABASE  | MSys_TB99_LINK.mdb    |  | C:\...\MSys_TB99_LINK          [SU][SFOGLIA][ESPLORA]  |
 | BACKEND (3 tab.) | MSys_DF01.mdb         |  | Filtro file [*.mdb]  [AGGIORNA]                        |
 | REGISTRO TB12    | Msys_TB12_FILES.mdb   |  | [cartella]  MDB                                        |
 | [APRI DATABASE] [VAI ALLA SUA CARTELLA]  |  | MDB         MSys_TB99_LINK.mdb   1,2 MB  22/11/2026    |
 | VAI ALLE CARTELLE DEL PROGETTO           |  | Selezionato  C:\...\MSys_TB99_LINK.mdb                 |
 | [PROGETTO] [MDB] [OBJECT] [HELP HTML]    |  | [APRI] [SCEGLI E APRI FILE...] [PROPRIETA'] [COPIA]    |
 | [LOGS]                                   |  |                                                        |
 +------------------------------------------+  +--------------------------------------------------------+
 riga di stato: cosa e' successo (cartelle e file trovati, file aperto, errori)
```

- **In alto**: il progetto mostrato e la sua cartella.
- **A sinistra**: i database del progetto e i pulsanti per saltare alle cartelle tipiche (PROGETTO, MDB, OBJECT, HTML, LOGS).
- **A destra**: il navigatore: cartella mostrata, filtro, elenco di sottocartelle e file, azioni sull'elemento selezionato.
- **In basso**: la riga di stato.

## Uso in tre gesti

1. **Doppio clic su una cartella** dell'elenco a destra: ci entra. **SU** torna indietro.
2. **Doppio clic su un file**: lo apre con il suo programma (PDF, Word, Excel, testo, html...).
3. **Doppio clic su un database** (a sinistra o a destra): lo apre in una **nuova finestra di Access**.

Un clic semplice seleziona l'elemento: il percorso compare in **Selezionato** e i pulsanti APRI, PROPRIETA'
e COPIA PERCORSO lavorano su quello.

## Il progetto ospite e gli altri progetti

All'apertura il progetto è quello in cui si trova la form (per esempio in `MSys_TB99_LINK.mdb` è `MSys_TB99_LINK`).
Dalla casella **PROGETTO** si può scegliere un altro progetto del registro TB12: la form usa il suo `PATH_DB`
e mostra le sue cartelle e i suoi database. **OSPITE** riporta al progetto di partenza.

## Le pagine di questa guida

| Pagina | Contenuto | Pulsante |
|---|---|---|
| [Navigazione](Msys_TB12_FILES_FrmS99_APRI_CARTELLE_E_FILE_HELP_01_NAVIGAZIONE.html) | cartelle del progetto, elenco, filtro, apertura dei file | **?** accanto a CARTELLA MOSTRATA |
| [Database](Msys_TB12_FILES_FrmS99_APRI_CARTELLE_E_FILE_HELP_02_DATABASE.html) | frontend, backend, registro TB12, stato aperto/chiuso | **?** accanto a DATABASE DEL PROGETTO |
| [Pulsanti](Msys_TB12_FILES_FrmS99_APRI_CARTELLE_E_FILE_HELP_03_PULSANTI.html) | ogni pulsante e ogni casella, uno per uno | **? PULSANTI** in alto |

Passando il mouse su ogni pulsante compare anche un suggerimento breve.

## Note tecniche

- Il lavoro con file e cartelle lo fa la classe `MSys_TB12_Cls02_FILE`: API Windows Unicode, funziona a 32 e 64 bit e
  con percorsi oltre 260 caratteri. Gli errori della classe finiscono in `<cartella del database>\Logs\`.
- Il registro dei progetti e gli help li gestisce il modulo `MSys_TB12_Mdl03_SERVIZI`. Senza il registro collegato
  la form funziona lo stesso, solo per il progetto ospite.
- Gli help si cercano prima nel progetto ospite, poi nella TB12: basta scriverli una volta qui.
- La versione precedente della form (prove con percorsi fissi) è conservata come
  `Msys_TB12_FILES_FrmS99_APRI_CARTELLE_E_FILE_OLD_2026_11_22`.
