---
titolo: Pagina OGGETTI DA DISTRIBUIRE - il pacchetto per i microprogetti
menu: Indice
guida: Guida della pagina OGGETTI DA DISTRIBUIRE
sottotitolo: Sottomaschera <b>Msys_TB12_FILES_FrmS03_OGGETTI</b> - pagina 3 della form unica in Msys_TB12_FILES
versione: 1.0 del 22/11/2026
---
> **A cosa serve.** È l'elenco di **cosa viene installato in un microprogetto** quando si preme **DISTRIBUISCI**
> nella pagina PROGETTI: gli oggetti da copiare da TB12 e le tabelle da collegare a TB12.
> Aggiungendo una riga, il nuovo oggetto arriva in tutti i progetti alla prossima distribuzione.

Tabella: `Msys_TB12_FILES_OGGETTI` (fisica in TB12).

## I campi

| Campo | Cosa contiene | Esempio |
|---|---|---|
| `ORDINE` | ordine di esecuzione | `1` |
| `TIPO` | cosa fare con l'oggetto (vedi sotto) | `MODULI` |
| `NOME` | nome dell'oggetto **nel database TB12** (deve esistere qui) | `MSys_TB12_Cls01_LOG` |
| `DESCRIZIONE` | a cosa serve | `classe log` |
| `ATTIVO` | togliendo la spunta l'oggetto non viene più distribuito | ☑ |
| `NOTE` | annotazioni libere | |

`TIPO` + `NOME` è unico.

## I tipi

| TIPO | Azione di DISTRIBUISCI |
|---|---|
| `MODULI` | copia il modulo o la classe (sostituisce quello con lo stesso nome) |
| `FORMS` | copia la form |
| `QUERY`, `REPORTS`, `MACRO` | copia l'oggetto |
| `COLLEGA` | crea nel microprogetto il **collegamento** alla tabella di TB12 (i dati restano in TB12) |

## Il pacchetto attuale

| Ordine | Tipo | Nome | Perché serve |
|---|---|---|---|
| 1-4 | MODULI | `MSys_TB12_Cls01_LOG` ... `MSys_TB12_Cls04_OGGETTI` | le 4 classi comuni |
| 5 | MODULI | `MSys_TB12_Mdl03_SERVIZI` | il motore che imposta la form dal registro |
| 6 | FORMS | `Msys_TB12_FILES_FrmM01_GESTIONI` | la form unica dei servizi |
| 6 | FORMS | `Msys_TB12_FILES_FrmS99_APRI_CARTELLE_E_FILE` | pagina APRI CARTELLE E FILE: cartelle, file, frontend e backend del progetto ospite |
| 7-9 | COLLEGA | `Msys_TB12_FILES_PROGETTI`, `Msys_TB12_FILES`, `Msys_TB12_FILES_OGGETTI` | il registro letto dalla form |

**Non togliere** le righe 5, 6, 7 e 8: senza il motore, la form o le due tabelle del registro, la form unica nel
microprogetto non funziona. Il modulo help `MSys_TB12_Mdl02_HELP` non serve: il motore ha le sue funzioni di help.

## Attenzione

- Gli oggetti copiati **sostituiscono** quelli con lo stesso nome nel microprogetto: non modificare le classi nei
  microprogetti, ma solo qui in TB12, poi DISTRIBUISCI.
- Un oggetto aggiunto qui deve compilare anche negli altri database: se usa altri moduli, vanno aggiunti anch'essi.
