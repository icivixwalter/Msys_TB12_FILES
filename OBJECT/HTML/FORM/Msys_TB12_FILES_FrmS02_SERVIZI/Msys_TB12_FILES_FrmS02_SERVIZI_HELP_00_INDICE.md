---
titolo: Pagina SERVIZI - le pagine della form per ogni progetto
menu: Indice
guida: Guida della pagina SERVIZI (PAGINE)
sottotitolo: Sottomaschera <b>Msys_TB12_FILES_FrmS02_SERVIZI</b> - pagina 2 della form unica in Msys_TB12_FILES
versione: 1.0 del 22/11/2026
---
> **A cosa serve.** Qui si decide **cosa mostra la form unica in ogni microprogetto**. Ogni riga è una pagina
> (scheda) della form: titolo della scheda, sottomaschera che contiene, suggerimento e help.
> È il punto in cui si personalizza la form, senza mai modificarla.

Tabella: `Msys_TB12_FILES` (fisica in TB12, collegata in ogni microprogetto). Foglio dati ordinato per progetto e pagina.

## I campi

| Campo | Cosa contiene | Esempio |
|---|---|---|
| `PROGETTO` | il progetto a cui appartiene la pagina: stesso nome della pagina PROGETTI | `MSys_TB99_LINK` |
| `ORDINE` | numero della scheda, da 1 a 12 (`Pag_01` ... `Pag_12`). Un solo record per progetto e numero | `2` |
| `CAPTION` | testo della linguetta della scheda | `ESPORTA DATI + LINK TABELLE` |
| `SOTTOFORM` | nome della form mostrata nella scheda. **Deve esistere nel database del progetto** | `Msys_TB99_LINK_FrmS01_ESPORTA_DATI_BACKUP` |
| `DESCRIZIONE` | suggerimento che compare passando il mouse sulla linguetta | |
| `HELP_TIPO` | cartella dell'help: `FORM`, `MODULE`, `QUERY` ... (predefinito `FORM`) | `FORM` |
| `HELP_OGGETTO` | oggetto di cui aprire l'help con **HELP PAGINA**; vuoto = la `SOTTOFORM` | `Msys_TB99_LINK_FrmS01_ESPORTA_DATI_BACKUP` |
| `HELP_PAGINA` | pagina dell'help (predefinito `00_INDICE`) | `01_COLLEGAMENTI` |
| `ATTIVO` | togliendo la spunta la scheda sparisce senza cancellare la riga | ☑ |
| `NOTE` | annotazioni libere | |

## Cosa succede all'apertura della form

1. la form ricava il nome del progetto dal database in cui si trova;
2. legge qui le righe **attive** di quel progetto con `ORDINE` da 1 a 12;
3. per ognuna imposta linguetta, sottomaschera e suggerimento, e mostra la scheda;
4. nasconde le schede senza riga; apre la `PAGINA_INIZIALE` indicata nella pagina PROGETTI.

Casi particolari:

- `SOTTOFORM` vuota: la scheda compare vuota (utile per un servizio ancora da fare);
- `SOTTOFORM` che non esiste nel database: la linguetta mostra **[manca]** e il suggerimento dice quale form manca;
- nessuna riga attiva: compare una sola scheda "NESSUN SERVIZIO REGISTRATO".

Le modifiche si vedono **alla successiva apertura** della form.

## L'help delle pagine

**HELP PAGINA** apre `<progetto>\OBJECT\HTML\<HELP_TIPO>\<HELP_OGGETTO>\<HELP_OGGETTO>_HELP_<HELP_PAGINA>.html`.
Se la pagina indicata non esiste prova l'indice `00_INDICE`; se manca anche quello apre la guida della form unica.
Gli help si scrivono come file `.md` e si trasformano in `.html` con `OBJECT\HTML\GENERA_HELP_HTML.bat`.

## Registrare le pagine di una vecchia form

Se un microprogetto ha già una sua form a schede, nel **suo** database, nella finestra Immediata:

```
? SERVIZI_ImportaPagineDaForm_pf("NomeDellaVecchiaForm")
```

registra una riga per ogni scheda con didascalia e sottomaschera (le pagine già registrate non vengono toccate).
