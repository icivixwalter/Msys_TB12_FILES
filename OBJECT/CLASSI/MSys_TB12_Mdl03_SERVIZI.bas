Attribute VB_Name = "MSys_TB12_Mdl03_SERVIZI"
Option Compare Database
Option Explicit
'==================================================================================================
' MSys_TB12_Mdl03_SERVIZI  -  form unica dei servizi MSys guidata dal registro del progetto base TB12
'  PROGETTO  : Msys_TB12_FILES (progetto base). Si distribuisce ai microprogetti con SERVIZI_Distribuisci_pf.
'  TABELLE   : fisiche in Msys_TB12_FILES.mdb, collegate in ogni microprogetto
'              Msys_TB12_FILES_PROGETTI = un record per microprogetto (titolo, database, pagina iniziale)
'              Msys_TB12_FILES          = registro dei servizi: un record per pagina della form (ORDINE 1..12)
'              Msys_TB12_FILES_OGGETTI  = casi speciali della distribuzione (AZIONE: ELIMINA, INSTALLA, COLLEGA, ESCLUDI)
'  FORM      : Msys_TB12_FILES_FrmM01_GESTIONI = 12 pagine fisse Pag_01..Pag_12 con SottoForm_01..12
'              all'apertura legge il registro del proprio progetto e mostra solo le pagine attive
'  PROGETTO CORRENTE : nome del database senza estensione (es. MSys_TB99_LINK)
'  HELP      : pagine   -> <progetto>\OBJECT\HTML\<HELP_TIPO>\<HELP_OGGETTO>\<HELP_OGGETTO>_HELP_<HELP_PAGINA>.html
'              classi   -> <cartella TB12>\OBJECT\HTML\INDICE_MODULE.html (TB12 ricavato dal collegamento)
'  VERSIONE  : 1.3 - 2026-11-22 (1.3: la distribuzione cancella ogni oggetto TB12 nella destinazione e ricopia
'              TUTTI gli oggetti Msys_TB12* + ricollega TUTTE le tabelle Msys_TB12*; 1.2: copia di sicurezza)
'  INDICE
'    #01# costanti e variabili
'    #02# SERVIZI_Progetto_pf            nome del progetto corrente
'    #03# SERVIZI_TabelleOk_pf           le tabelle del registro ci sono e si aprono?
'    #04# SERVIZI_RegistraProgetto_pf    crea (o aggiorna il percorso di) un progetto nel registro
'    #05# SERVIZI_ImpostaForm_pf         titolo, pagine e sottomaschere della form dal registro
'         #05.01# progetto  #05.02# servizi  #05.03# pagine attive  #05.04# pagina iniziale  #05.05# pagine nascoste
'    #06# SERVIZI_ApriHelpPagina_pf      help della pagina corrente
'    #07# SERVIZI_ApriHelpClassi_pf      indice degli help delle classi nel progetto base TB12
'    #08# SERVIZI_ImportaPagineDaForm_pf registra le pagine di una vecchia form a schede (migrazione)
'    #09# SERVIZI_Distribuisci_pf        cancella ogni oggetto TB12 nella destinazione, ricopia tutti gli oggetti TB12,
'                                        ricollega le tabelle TB12, registra il progetto
'         #09.01# controlli  #09.02# copia di sicurezza  #09.03# elenco oggetti TB12  #09.04# seconda istanza
'         #09.05# pulizia  #09.06# importazione  #09.07# compilazione  #09.08# chiusura istanza
'         #09.09# collegamenti e registrazione
'    #10# SERVIZI_PercorsoTB12_pf        database fisico del registro (dal collegamento)
'    #11# SERVIZI_ApriHelpOggetto_pf     help di un oggetto: progetto corrente, poi progetto base TB12
'    #90# funzioni private
'==================================================================================================

'#01# costanti e variabili
Public Const SERVIZI_TAB_PROGETTI As String = "Msys_TB12_FILES_PROGETTI"
Public Const SERVIZI_TAB_SERVIZI As String = "Msys_TB12_FILES"
Public Const SERVIZI_TAB_OGGETTI As String = "Msys_TB12_FILES_OGGETTI"
Public Const SERVIZI_FORM As String = "Msys_TB12_FILES_FrmM01_GESTIONI"
Public Const SERVIZI_N_PAGINE As Integer = 12
Private m_UltimoErrore_s As String
#If VBA7 Then
    Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, lpdwProcessId As Long) As Long
#Else
    Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As Long, lpdwProcessId As Long) As Long
#End If

Public Function SERVIZI_UltimoErrore_pf() As String
    SERVIZI_UltimoErrore_pf = m_UltimoErrore_s
End Function

Public Function SERVIZI_Progetto_pf() As String
'#02# nome del database corrente senza estensione
    Dim s As String
    s = CurrentProject.Name
    If InStrRev(s, ".") > 0 Then s = Left$(s, InStrRev(s, ".") - 1)
    SERVIZI_Progetto_pf = s
End Function

Public Function SERVIZI_TabelleOk_pf() As Boolean
'#03# tabelle PROGETTI e SERVIZI presenti (locali o collegate) e raggiungibili
    m_UltimoErrore_s = vbNullString
    SERVIZI_TabelleOk_pf = TabellaApribile(SERVIZI_TAB_PROGETTI) And TabellaApribile(SERVIZI_TAB_SERVIZI)
    If Not SERVIZI_TabelleOk_pf Then
        m_UltimoErrore_s = "#03# Registro dei servizi non disponibile." & vbCrLf & _
            "Collegare le tabelle " & SERVIZI_TAB_PROGETTI & " e " & SERVIZI_TAB_SERVIZI & vbCrLf & _
            "dal database Msys_TB12_FILES.mdb (oppure usare il servizio DISTRIBUISCI della TB12)."
    End If
End Function

Public Function SERVIZI_RegistraProgetto_pf(Optional ByVal PROGETTO As String = vbNullString, _
                                            Optional ByVal titolo As String = vbNullString, _
                                            Optional ByVal percorsoDb As String = vbNullString, _
                                            Optional ByVal aggiornaPercorso As Boolean = False) As Boolean
'#04# se il progetto manca lo crea; se c'e' aggiorna il percorso solo con aggiornaPercorso = True
    On Error GoTo ERRORE
    If Len(PROGETTO) = 0 Then PROGETTO = SERVIZI_Progetto_pf()
    If Len(percorsoDb) = 0 Then percorsoDb = CurrentProject.FullName
    If Len(titolo) = 0 Then titolo = "SERVIZI " & PROGETTO
    If DCount("*", SERVIZI_TAB_PROGETTI, "PROGETTO=" & Sq(PROGETTO)) = 0 Then
        CurrentDb.Execute "INSERT INTO " & SERVIZI_TAB_PROGETTI & " (PROGETTO, TITOLO_FORM, PATH_DB, PAGINA_INIZIALE, ATTIVO, DATA_INS) " & _
                          "VALUES (" & Sq(PROGETTO) & ", " & Sq(titolo) & ", " & Sq(percorsoDb) & ", 1, True, Now())", dbFailOnError
    ElseIf aggiornaPercorso Then
        CurrentDb.Execute "UPDATE " & SERVIZI_TAB_PROGETTI & " SET PATH_DB=" & Sq(percorsoDb) & ", DATA_MOD=Now() " & _
                          "WHERE PROGETTO=" & Sq(PROGETTO), dbFailOnError
    End If
    SERVIZI_RegistraProgetto_pf = True
    Exit Function
ERRORE:
    m_UltimoErrore_s = "#04# " & Err.Description
End Function

Public Function SERVIZI_ImpostaForm_pf(ByVal frm As Form, Optional ByVal PROGETTO As String = vbNullString) As Long
'#05# restituisce il numero di pagine attive; -1 se il registro non e' disponibile o in caso di errore
    Dim rs As DAO.Recordset, i As Integer, k As Integer, nAttive As Long, iPrima As Integer, iIniziale As Integer
    Dim bOn(1 To SERVIZI_N_PAGINE) As Boolean, sCap(1 To SERVIZI_N_PAGINE) As String
    Dim sSub(1 To SERVIZI_N_PAGINE) As String, sTip(1 To SERVIZI_N_PAGINE) As String
    Dim sTitolo As String, sPos As String
    On Error GoTo ERRORE
    SERVIZI_ImpostaForm_pf = -1
    If Len(PROGETTO) = 0 Then PROGETTO = SERVIZI_Progetto_pf()
    If Not SERVIZI_TabelleOk_pf() Then Exit Function
    '#05.01# progetto: al primo avvio si registra da solo
    sPos = "05.01"
    If DCount("*", SERVIZI_TAB_PROGETTI, "PROGETTO=" & Sq(PROGETTO)) = 0 Then SERVIZI_RegistraProgetto_pf PROGETTO
    Set rs = CurrentDb.OpenRecordset("SELECT TITOLO_FORM, PAGINA_INIZIALE FROM " & SERVIZI_TAB_PROGETTI & _
                                     " WHERE PROGETTO=" & Sq(PROGETTO), dbOpenSnapshot)
    If Not rs.EOF Then
        sTitolo = Nz(rs!TITOLO_FORM, vbNullString)
        iIniziale = Nz(rs!PAGINA_INIZIALE, 1)
    End If
    rs.Close
    If Len(sTitolo) = 0 Then sTitolo = "SERVIZI " & PROGETTO
    frm.Caption = sTitolo
    On Error Resume Next
    frm.Controls("LBL_TITOLO_01").Caption = sTitolo
    On Error GoTo ERRORE
    '#05.02# servizi attivi del progetto
    sPos = "05.02"
    Set rs = CurrentDb.OpenRecordset("SELECT ORDINE, CAPTION, SOTTOFORM, DESCRIZIONE FROM " & SERVIZI_TAB_SERVIZI & _
                                     " WHERE PROGETTO=" & Sq(PROGETTO) & " AND ATTIVO=True AND ORDINE BETWEEN 1 AND " & SERVIZI_N_PAGINE & _
                                     " ORDER BY ORDINE", dbOpenSnapshot)
    Do While Not rs.EOF
        k = rs!ORDINE
        bOn(k) = True
        sCap(k) = Nz(rs!Caption, "Pagina " & k)
        sSub(k) = Nz(rs!SOTTOFORM, vbNullString)
        sTip(k) = Nz(rs!DESCRIZIONE, vbNullString)
        rs.MoveNext
    Loop
    rs.Close
    '#05.03# pagine attive: didascalia, sottomaschera, visibili
    sPos = "05.03"
    For i = 1 To SERVIZI_N_PAGINE
        If bOn(i) Then
            ImpostaPagina frm, i, sCap(i), sSub(i), sTip(i)
            nAttive = nAttive + 1
            If iPrima = 0 Then iPrima = i
        End If
    Next i
    If nAttive = 0 Then
        ImpostaPagina frm, 1, "NESSUN SERVIZIO REGISTRATO PER " & PROGETTO, vbNullString, _
                      "Aggiungere le pagine nella tabella " & SERVIZI_TAB_SERVIZI & " (progetto " & PROGETTO & ")"
        iPrima = 1
    End If
    '#05.04# pagina iniziale (se non attiva, la prima attiva)
    sPos = "05.04"
    If iIniziale < 1 Or iIniziale > SERVIZI_N_PAGINE Then iIniziale = iPrima
    If Not bOn(iIniziale) Then iIniziale = iPrima
    frm.Controls("TabCtl_01").Value = frm.Controls(NomePagina(iIniziale)).PageIndex
    '#05.05# pagine non usate nascoste
    sPos = "05.05"
    For i = 1 To SERVIZI_N_PAGINE
        If Not bOn(i) And Not (nAttive = 0 And i = 1) Then frm.Controls(NomePagina(i)).Visible = False
    Next i
    SERVIZI_ImpostaForm_pf = nAttive
    Exit Function
ERRORE:
    m_UltimoErrore_s = "#" & sPos & "# " & Err.Description
    SERVIZI_ImpostaForm_pf = -1
End Function

Public Function SERVIZI_ApriHelpPagina_pf(ByVal frm As Form, Optional ByVal PROGETTO As String = vbNullString) As Boolean
'#06# help della pagina corrente; senza help registrato apre la guida della form unica (in TB12)
    Dim rs As DAO.Recordset, k As Integer, sTipo As String, sOgg As String, sPag As String, F As String
    On Error GoTo ERRORE
    If Len(PROGETTO) = 0 Then PROGETTO = SERVIZI_Progetto_pf()
    k = PaginaCorrente(frm)
    If k > 0 And SERVIZI_TabelleOk_pf() Then
        Set rs = CurrentDb.OpenRecordset("SELECT HELP_TIPO, HELP_OGGETTO, HELP_PAGINA, SOTTOFORM FROM " & SERVIZI_TAB_SERVIZI & _
                                         " WHERE PROGETTO=" & Sq(PROGETTO) & " AND ORDINE=" & k, dbOpenSnapshot)
        If Not rs.EOF Then
            sTipo = Nz(rs!HELP_TIPO, "FORM")
            sOgg = Nz(rs!HELP_OGGETTO, Nz(rs!SOTTOFORM, vbNullString))
            sPag = Nz(rs!HELP_PAGINA, "00_INDICE")
        End If
        rs.Close
    End If
    If Len(sOgg) > 0 Then
        F = TrovaHelp(sTipo, sOgg, sPag)
        If Len(F) > 0 Then SERVIZI_ApriHelpPagina_pf = ApriFile(F): Exit Function
    End If
    '#06.01# nessun help della pagina: guida della form unica (nel progetto o nel progetto base)
    F = TrovaHelp("FORM", SERVIZI_FORM, "00_INDICE")
    If Len(F) = 0 Then
        MsgBox "Nessun help per questa pagina." & vbCrLf & _
               IIf(Len(sOgg) > 0, "Atteso: " & FileHelp(HELP_RadiceLocale(), sTipo, sOgg, sPag), _
                   "Indicare HELP_OGGETTO nella tabella " & SERVIZI_TAB_SERVIZI), vbInformation, "Help"
        Exit Function
    End If
    SERVIZI_ApriHelpPagina_pf = ApriFile(F)
    Exit Function
ERRORE:
    MsgBox "Impossibile aprire l'help:" & vbCrLf & Err.Description, vbExclamation, "Help"
End Function

Public Function SERVIZI_ApriHelpClassi_pf() As Boolean
'#07# indice degli help delle classi: prima nel progetto base TB12, poi nel progetto corrente
    Dim F As String
    F = HELP_RadiceDiDb(SERVIZI_PercorsoTB12_pf()) & "INDICE_MODULE.html"
    If Len(Dir$(F)) = 0 Then F = HELP_RadiceLocale() & "INDICE_MODULE.html"
    If Len(Dir$(F)) = 0 Then
        MsgBox "Indice degli help delle classi non trovato:" & vbCrLf & F & vbCrLf & vbCrLf & _
               "Generare le pagine con OBJECT\HTML\GENERA_HELP_HTML.bat del progetto Msys_TB12_FILES", vbExclamation, "Help classi"
        Exit Function
    End If
    SERVIZI_ApriHelpClassi_pf = ApriFile(F)
End Function

Public Function SERVIZI_ApriHelpOggetto_pf(ByVal sTipo As String, ByVal sOgg As String, Optional ByVal sPag As String = "00_INDICE") As Boolean
'#11# help di un oggetto (es. "FORM", Me.Name, "01_NAVIGAZIONE"): cerca la pagina nel progetto corrente, poi nel
'     progetto base TB12; se la pagina manca apre l'indice 00 dell'oggetto. Cosi' un help scritto una volta in TB12
'     funziona in tutti i progetti in cui l'oggetto e' stato distribuito.
    Dim F As String
    F = TrovaHelp(sTipo, sOgg, sPag)
    If Len(F) = 0 Then
        MsgBox "Help non trovato per " & sOgg & " (" & sPag & ")." & vbCrLf & vbCrLf & "Cercato in:" & vbCrLf & _
               FileHelp(HELP_RadiceLocale(), sTipo, sOgg, sPag) & vbCrLf & _
               FileHelp(HELP_RadiceDiDb(SERVIZI_PercorsoTB12_pf()), sTipo, sOgg, sPag), vbInformation, "Help"
        Exit Function
    End If
    SERVIZI_ApriHelpOggetto_pf = ApriFile(F)
End Function

Public Function SERVIZI_ImportaPagineDaForm_pf(ByVal nomeForm As String, Optional ByVal PROGETTO As String = vbNullString, _
                                               Optional ByVal nomeTab As String = vbNullString) As Long
'#08# legge una form a schede del database corrente e registra una riga per pagina (didascalia + sottomaschera).
'     Le pagine gia' registrate (stesso PROGETTO e ORDINE) non vengono toccate. Restituisce le righe aggiunte; -1 se errore
    Dim frm As Form, c As Control, ctlTab As Control, pg As Page, c2 As Control
    Dim k As Integer, sCap As String, sSub As String, n As Long, bAperta As Boolean
    On Error GoTo ERRORE
    If Len(PROGETTO) = 0 Then PROGETTO = SERVIZI_Progetto_pf()
    If Not SERVIZI_TabelleOk_pf() Then SERVIZI_ImportaPagineDaForm_pf = -1: Exit Function
    DoCmd.OpenForm nomeForm, acDesign, , , , acHidden
    bAperta = True
    Set frm = Forms(nomeForm)
    For Each c In frm.Controls
        If c.ControlType = acTabCtl Then
            If Len(nomeTab) = 0 Or c.Name = nomeTab Then Set ctlTab = c: Exit For
        End If
    Next c
    If ctlTab Is Nothing Then m_UltimoErrore_s = "#08# nessun controllo a schede in " & nomeForm: GoTo USCITA
    For Each pg In ctlTab.Pages
        k = pg.PageIndex + 1
        If k > SERVIZI_N_PAGINE Then Exit For
        sSub = vbNullString
        For Each c2 In pg.Controls
            If c2.ControlType = acSubform Then sSub = c2.SourceObject: Exit For
        Next c2
        If Left$(sSub, 5) = "Form." Then sSub = Mid$(sSub, 6)
        sCap = pg.Caption
        If Len(sCap) > 0 Or Len(sSub) > 0 Then
            If Len(sCap) = 0 Then sCap = pg.Name
            If DCount("*", SERVIZI_TAB_SERVIZI, "PROGETTO=" & Sq(PROGETTO) & " AND ORDINE=" & k) = 0 Then
                CurrentDb.Execute "INSERT INTO " & SERVIZI_TAB_SERVIZI & " (PROGETTO, ORDINE, CAPTION, SOTTOFORM, HELP_TIPO, HELP_OGGETTO, " & _
                                  "HELP_PAGINA, ATTIVO, DATA_INS, NOTE) VALUES (" & Sq(PROGETTO) & ", " & k & ", " & Sq(sCap) & ", " & _
                                  SqN(sSub) & ", 'FORM', " & SqN(sSub) & ", '00_INDICE', True, Now(), " & _
                                  Sq("importata dalla form " & nomeForm) & ")", dbFailOnError
                n = n + 1
            End If
        End If
    Next pg
    SERVIZI_ImportaPagineDaForm_pf = n
USCITA:
    If bAperta Then DoCmd.Close acForm, nomeForm, acSaveNo
    Exit Function
ERRORE:
    m_UltimoErrore_s = "#08# " & Err.Description
    SERVIZI_ImportaPagineDaForm_pf = -1
    Resume USCITA
End Function

Public Function SERVIZI_Distribuisci_pf(ByVal percorsoDb As String, Optional ByVal PROGETTO As String = vbNullString, _
                                        Optional ByVal titolo As String = vbNullString) As String
'#09# da eseguire nel progetto base TB12 (anche dalla form unica aperta). Il database di destinazione deve essere CHIUSO.
'     REGOLA: nella destinazione si CANCELLA ogni oggetto TB12 (nome Msys_TB12*) e si RICOSTRUISCE tutto da TB12:
'       - oggetti installati = TUTTI gli oggetti Msys_TB12* di TB12 (query, form, report, macro, moduli),
'         tranne le copie di backup (*_OLD_*) e le righe con AZIONE = ESCLUDI
'       - tabelle collegate  = TUTTE le tabelle LOCALI Msys_TB12* di TB12
'     Msys_TB12_FILES_OGGETTI (righe ATTIVO) serve solo per i casi speciali:
'       AZIONE = ELIMINA  -> oggetto vecchio da togliere dalla destinazione (es. nomi TB15 rinominati)
'       AZIONE = INSTALLA -> oggetto in piu' da copiare anche se non ha il prefisso Msys_TB12
'       AZIONE = COLLEGA  -> tabella in piu' da collegare
'       AZIONE = ESCLUDI  -> oggetto Msys_TB12 da NON copiare
'     #09.01# controlli: il database esiste, non e' il corrente, nessuno lo usa (apertura esclusiva di prova)
'     #09.02# copia di sicurezza in <cartella del database>\BACKUP_TB12_DISTRIBUISCI_<data>\
'     #09.03# elenco degli oggetti e delle tabelle TB12 da distribuire (letti da TB12 + casi speciali)
'     #09.04# apertura del database in una seconda istanza di Access nascosta
'     #09.05# pulizia: cancellazione di ogni oggetto Msys_TB12*, dei collegamenti Msys_TB12* e degli oggetti ELIMINA
'     #09.06# installazione: la destinazione IMPORTA da TB12 (cosi' funziona anche se la form e' aperta qui)
'     #09.07# compilazione del database di destinazione
'     #09.08# chiusura dell'istanza (forzata se non si chiude da sola)
'     #09.09# collegamenti alle tabelle TB12 e registrazione del progetto
'     Restituisce il riepilogo, una riga per operazione (OK, TOLTO, AVVISO, ERRORE).
    Dim rs As DAO.Recordset, app As Object, oFile As MSys_TB12_Cls02_clsFileSystem, oDb As MSys_TB12_Cls03_DATABASE
    Dim dbTest As DAO.Database, dbD As DAO.Database, td As DAO.TableDef, sRep As String, nErr As Long, sPos As String, sBk As String, sE As String
    Dim sAz As String, sTipo As String, sNome As String, nTipo As Long, lPid As Long, bComp As Boolean
    Dim colTab As New Collection, colIns As New Collection, colDel As New Collection, colEsc As New Collection
    Dim colTogli As New Collection, colNo As New Collection, v As Variant, w As Variant, i As Long, nTolti As Long
    Dim dbs As DAO.Database
    On Error GoTo ERRORE
    '#09.01# controlli
    sPos = "09.01"
    If Len(Dir$(percorsoDb)) = 0 Then SERVIZI_Distribuisci_pf = "ERRORE: database inesistente " & percorsoDb: Exit Function
    If StrComp(percorsoDb, CurrentProject.FullName, vbTextCompare) = 0 Then
        SERVIZI_Distribuisci_pf = "ERRORE: la destinazione e' il database corrente": Exit Function
    End If
    On Error Resume Next
    Set dbTest = DBEngine.OpenDatabase(percorsoDb, True, False)
    sE = Err.Description
    On Error GoTo ERRORE
    If dbTest Is Nothing Then
        SERVIZI_Distribuisci_pf = "ERRORE: il database e' in uso (aperto in Access o da un collegamento): chiuderlo e riprovare." & _
                                  vbCrLf & percorsoDb & vbCrLf & "(" & sE & ")"
        Exit Function
    End If
    dbTest.Close: Set dbTest = Nothing
    If Len(PROGETTO) = 0 Then
        PROGETTO = Mid$(percorsoDb, InStrRev(percorsoDb, "\") + 1)
        PROGETTO = Left$(PROGETTO, InStrRev(PROGETTO, ".") - 1)
    End If
    '#09.02# copia di sicurezza
    sPos = "09.02"
    Set oFile = New MSys_TB12_Cls02_clsFileSystem
    sBk = oFile.UnisciPercorso(oFile.GetFolderPath(percorsoDb), "BACKUP_TB12_DISTRIBUISCI_" & Format$(Now, "yyyy_mm_dd_hh_nn_ss"))
    If Not oFile.CopiaFile(percorsoDb, oFile.UnisciPercorso(sBk, oFile.GetFileName(percorsoDb))) Then
        SERVIZI_Distribuisci_pf = "ERRORE: copia di sicurezza non riuscita, nessuna modifica fatta. " & oFile.UltimoErrore: Exit Function
    End If
    sRep = "COPIA   di sicurezza: " & sBk & vbCrLf
    '#09.03# elenco di cosa distribuire
    sPos = "09.03"
    '#09.03.01# casi speciali dalla tabella: ESCLUDI, ELIMINA, INSTALLA extra, COLLEGA extra
    Set rs = CurrentDb.OpenRecordset("SELECT AZIONE, TIPO, NOME FROM " & SERVIZI_TAB_OGGETTI & _
                                     " WHERE ATTIVO=True ORDER BY ORDINE, ID", dbOpenSnapshot)
    Do While Not rs.EOF
        sAz = UCase$(Nz(rs!AZIONE, "INSTALLA")): sTipo = UCase$(Nz(rs!tipo, vbNullString)): sNome = Nz(rs!nome, vbNullString)
        nTipo = TipoAccessDi(sTipo)
        If sAz = "COLLEGA" Then
            AggiungiUnico colTab, Array("TABLE", sNome, 0), "0|" & UCase$(sNome)
        ElseIf nTipo < 0 Or (sAz <> "INSTALLA" And sAz <> "ELIMINA" And sAz <> "ESCLUDI") Then
            sRep = sRep & "ERRORE  riga non valida in " & SERVIZI_TAB_OGGETTI & ": " & sAz & " " & sTipo & " " & sNome & vbCrLf: nErr = nErr + 1
        ElseIf sAz = "ESCLUDI" Then
            AggiungiUnico colEsc, sNome, nTipo & "|" & UCase$(sNome)
        ElseIf sAz = "ELIMINA" Then
            AggiungiUnico colDel, Array(sTipo, sNome, nTipo), nTipo & "|" & UCase$(sNome)
        Else
            AggiungiUnico colIns, Array(sTipo, sNome, nTipo), nTipo & "|" & UCase$(sNome)
        End If
        rs.MoveNext
    Loop
    rs.Close: Set rs = Nothing
    '#09.03.02# tutti gli oggetti Msys_TB12* di TB12 (tranne *_OLD_* ed ESCLUDI)
    For i = 1 To 5
        For Each w In NomiOggetti(Application, i)
            If DaCopiareTB12(CStr(w)) And Not InCollezione(colEsc, i & "|" & UCase$(w)) Then
                AggiungiUnico colIns, Array(NomeTipo(i), CStr(w), i), i & "|" & UCase$(w)
            End If
        Next w
    Next i
    '#09.03.03# tutte le tabelle LOCALI Msys_TB12* di TB12 da collegare
    Set dbs = CurrentDb
    For Each td In dbs.TableDefs
        If DaCopiareTB12(td.Name) And Len(td.Connect) = 0 And (td.Attributes And dbSystemObject) = 0 Then
            AggiungiUnico colTab, Array("TABLE", td.Name, 0), "0|" & UCase$(td.Name)
        End If
    Next td
    Set td = Nothing: Set dbs = Nothing
    '#09.04# seconda istanza di Access sul database di destinazione
    sPos = "09.04"
    Set app = CreateObject("Access.Application")
    lPid = PidIstanza(app)
    app.AutomationSecurity = 1
    app.OpenCurrentDatabase percorsoDb, False
    app.DoCmd.SetWarnings False
    '#09.05# pulizia della destinazione
    sPos = "09.05"
    '#09.05.01# oggetti Msys_TB12* (di qualsiasi tipo, anche se in TB12 non ci sono piu') e oggetti ELIMINA
    For i = 1 To 5
        For Each w In NomiOggetti(app, i)          ' solo NOMI: nessun oggetto della seconda istanza resta in memoria
            If NomeTB12(CStr(w)) Or InCollezione(colDel, i & "|" & UCase$(w)) Or _
               InCollezione(colIns, i & "|" & UCase$(w)) Then
                AggiungiUnico colTogli, Array(NomeTipo(i), CStr(w), i), i & "|" & UCase$(w)
            End If
        Next w
    Next i
    For Each v In colTogli
        If EliminaInIstanza(app, CLng(v(2)), CStr(v(1))) Then
            nTolti = nTolti + 1
            sRep = sRep & "TOLTO   " & v(0) & " " & v(1) & vbCrLf
        Else
            sRep = sRep & "ERRORE  non riesco a togliere " & v(0) & " " & v(1) & "  " & m_UltimoErrore_s & vbCrLf
            nErr = nErr + 1
            colNo.Add v(1), CStr(v(2)) & "|" & UCase$(v(1))
        End If
    Next v
    '#09.05.02# tabelle Msys_TB12* della destinazione: i collegamenti si cancellano, le tabelle locali NO (dati)
    '           l'elenco si legge con DAO in QUESTO processo (sola lettura): un oggetto DAO della seconda
    '           istanza (app.CurrentDb) impedirebbe poi ad Access di chiudersi
    Set dbD = DBEngine.OpenDatabase(percorsoDb, False, True)
    Set colTogli = New Collection
    For Each td In dbD.TableDefs
        If NomeTB12(td.Name) Or InCollezione(colTab, "0|" & UCase$(td.Name)) Then
            If Len(td.Connect) > 0 Then
                colTogli.Add td.Name
            ElseIf (td.Attributes And dbSystemObject) = 0 Then
                sRep = sRep & "ERRORE  nella destinazione c'e' una tabella LOCALE " & td.Name & ": non la cancello (puo' contenere dati)" & vbCrLf
                nErr = nErr + 1
            End If
        End If
    Next td
    Set td = Nothing
    dbD.Close: Set dbD = Nothing
    For Each v In colTogli
        If EliminaInIstanza(app, 0, CStr(v)) Then
            nTolti = nTolti + 1
            sRep = sRep & "TOLTO   collegamento " & v & vbCrLf
        Else
            sRep = sRep & "ERRORE  non riesco a togliere il collegamento " & v & "  " & m_UltimoErrore_s & vbCrLf: nErr = nErr + 1
        End If
    Next v
    sRep = sRep & "OK      pulizia: " & nTolti & " oggetti TB12 tolti dalla destinazione" & vbCrLf
    '#09.06# installazione: importazione da TB12 nella destinazione
    sPos = "09.06"
    For Each v In colIns
        If InCollezione(colNo, CStr(v(2)) & "|" & UCase$(v(1))) Then
            sRep = sRep & "SALTATO " & v(0) & " " & v(1) & "  (la versione precedente non e' stata tolta)" & vbCrLf
        ElseIf ImportaInIstanza(app, CLng(v(2)), CStr(v(1))) Then
            sRep = sRep & "OK      " & v(0) & " " & v(1) & vbCrLf
        Else
            sRep = sRep & "ERRORE  " & v(0) & " " & v(1) & "  " & m_UltimoErrore_s & vbCrLf: nErr = nErr + 1
        End If
    Next v
    '#09.07# compilazione
    sPos = "09.07"
    On Error Resume Next
    app.DoCmd.RunCommand 126            ' acCmdCompileAndSaveAllModules
    bComp = app.IsCompiled
    On Error GoTo ERRORE
    If bComp Then
        sRep = sRep & "OK      compilazione del database" & vbCrLf
    Else
        sRep = sRep & "ERRORE  il database non compila: aprirlo e usare Debug > Compila per vedere la riga" & vbCrLf: nErr = nErr + 1
    End If
    '#09.08# chiusura dell'istanza
    sPos = "09.08"
    sRep = sRep & ChiudiIstanza(app, lPid)
    Set app = Nothing
    '#09.09# collegamenti e registrazione
    sPos = "09.09"
    If colTab.Count > 0 Then
        Set oDb = New MSys_TB12_Cls03_DATABASE
        If oDb.Apri(percorsoDb) Then
            For Each v In colTab
                If oDb.CollegaTabella(CurrentProject.FullName, CStr(v(1))) Then
                    sRep = sRep & "OK      COLLEGA " & v(1) & vbCrLf
                Else
                    sRep = sRep & "ERRORE  COLLEGA " & v(1) & "  " & oDb.UltimoErrore & vbCrLf: nErr = nErr + 1
                End If
            Next v
            oDb.Chiudi
        Else
            sRep = sRep & "ERRORE  apertura per i collegamenti  " & oDb.UltimoErrore & vbCrLf: nErr = nErr + 1
        End If
    End If
    If SERVIZI_RegistraProgetto_pf(PROGETTO, titolo, percorsoDb, True) Then
        sRep = sRep & "OK      progetto " & PROGETTO & " registrato" & vbCrLf
    Else
        sRep = sRep & "ERRORE  registrazione " & PROGETTO & "  " & m_UltimoErrore_s & vbCrLf: nErr = nErr + 1
    End If
    SERVIZI_Distribuisci_pf = IIf(nErr = 0, "DISTRIBUZIONE COMPLETATA", "DISTRIBUZIONE CON " & nErr & " ERRORI") & _
                              " -> " & percorsoDb & vbCrLf & sRep
    Exit Function
ERRORE:
    sE = "#" & sPos & "# " & Err.Description
    On Error Resume Next
    If Not app Is Nothing Then sRep = sRep & ChiudiIstanza(app, lPid)
    SERVIZI_Distribuisci_pf = "DISTRIBUZIONE INTERROTTA: " & sE & vbCrLf & _
                              IIf(Len(sBk) > 0, "Il database originale e' in " & sBk & vbCrLf, "") & sRep
End Function

Public Function SERVIZI_PercorsoTB12_pf() As String
'#10# database fisico della tabella del registro: dal collegamento, oppure il database corrente se e' locale
    Dim sCon As String, p As Long
    On Error Resume Next
    sCon = CurrentDb.TableDefs(SERVIZI_TAB_SERVIZI).Connect
    On Error GoTo 0
    p = InStr(1, sCon, "DATABASE=", vbTextCompare)
    If p = 0 Then SERVIZI_PercorsoTB12_pf = CurrentProject.FullName: Exit Function
    sCon = Mid$(sCon, p + 9)
    If InStr(sCon, ";") > 0 Then sCon = Left$(sCon, InStr(sCon, ";") - 1)
    SERVIZI_PercorsoTB12_pf = sCon
End Function

'#90# funzioni private ==============================================================================
Private Sub ImpostaPagina(ByVal frm As Form, ByVal i As Integer, ByVal sCap As String, ByVal sSub As String, ByVal sTip As String)
    Dim pg As Page, sf As SubForm
    sCap = sCap & " (" & i & ")"          ' numero della pagina nella didascalia, es. PROGETTI (1)
    Set pg = frm.Controls(NomePagina(i))
    Set sf = frm.Controls("SottoForm_" & Format$(i, "00"))
    If Len(sSub) = 0 Then
        If Len(sf.SourceObject) > 0 Then sf.SourceObject = vbNullString
    ElseIf FormEsiste(sSub) Then
        If sf.SourceObject <> sSub And sf.SourceObject <> "Form." & sSub Then sf.SourceObject = sSub
    Else
        If Len(sf.SourceObject) > 0 Then sf.SourceObject = vbNullString
        sCap = sCap & " [manca]"
        sTip = "Sottomaschera non presente in questo database: " & sSub
    End If
    pg.Caption = sCap
    pg.ControlTipText = sTip
    pg.Visible = True
End Sub

Private Function NomePagina(ByVal i As Integer) As String
    NomePagina = "Pag_" & Format$(i, "00")
End Function

Private Function PaginaCorrente(ByVal frm As Form) As Integer
    Dim ctl As Control, s As String
    On Error Resume Next
    Set ctl = frm.Controls("TabCtl_01")
    s = ctl.Pages(ctl.Value).Name
    If Left$(s, 4) = "Pag_" Then PaginaCorrente = Val(Mid$(s, 5))
End Function

Private Function FormEsiste(ByVal nome As String) As Boolean
    Dim ao As AccessObject
    For Each ao In CurrentProject.AllForms
        If StrComp(ao.Name, nome, vbTextCompare) = 0 Then FormEsiste = True: Exit Function
    Next ao
End Function

Private Function TabellaApribile(ByVal nome As String) As Boolean
    Dim rs As DAO.Recordset
    On Error Resume Next
    Set rs = CurrentDb.OpenRecordset("SELECT TOP 1 * FROM [" & nome & "]", dbOpenSnapshot)
    TabellaApribile = (Err.Number = 0)
    If Not rs Is Nothing Then rs.Close
End Function

Private Function HELP_RadiceLocale() As String
    HELP_RadiceLocale = HELP_RadiceDiDb(CurrentProject.FullName)
End Function

Private Function HELP_RadiceDiDb(ByVal percorsoDb As String) As String
'   <progetto>\MDB\nome.mdb  ->  <progetto>\OBJECT\HTML\
    Dim p As String
    p = Left$(percorsoDb, InStrRev(percorsoDb, "\") - 1)
    HELP_RadiceDiDb = Left$(p, InStrRev(p, "\")) & "OBJECT\HTML\"
End Function

Private Function TrovaHelp(ByVal sTipo As String, ByVal sOgg As String, ByVal sPag As String) As String
'   ordine: progetto corrente (pagina, indice 00), progetto base TB12 (pagina, indice 00); vuoto se non trovato
    Dim r(1 To 2) As String, i As Integer, F As String
    r(1) = HELP_RadiceLocale()
    r(2) = HELP_RadiceDiDb(SERVIZI_PercorsoTB12_pf())
    For i = 1 To 2
        F = FileHelp(r(i), sTipo, sOgg, sPag)
        If Len(Dir$(F)) > 0 Then TrovaHelp = F: Exit Function
        F = FileHelp(r(i), sTipo, sOgg, "00_INDICE")
        If Len(Dir$(F)) > 0 Then TrovaHelp = F: Exit Function
    Next i
End Function

Private Function FileHelp(ByVal radice As String, ByVal sTipo As String, ByVal sOgg As String, ByVal sPag As String) As String
    FileHelp = radice & UCase$(sTipo) & "\" & sOgg & "\" & sOgg & "_HELP_" & sPag & ".html"
End Function

Private Function ApriFile(ByVal F As String) As Boolean
    On Error GoTo ERRORE
    Application.FollowHyperlink F
    ApriFile = True
    Exit Function
ERRORE:
    MsgBox "Impossibile aprire:" & vbCrLf & F & vbCrLf & vbCrLf & Err.Description, vbExclamation, "Help"
End Function

Private Function Sq(ByVal s As String) As String
    Sq = "'" & Replace(s, "'", "''") & "'"
End Function

Private Function SqN(ByVal s As String) As String
    If Len(s) = 0 Then SqN = "Null" Else SqN = Sq(s)
End Function

'--- funzioni private della distribuzione (#09#) ---------------------------------------------------
Private Function TipoAccessDi(ByVal sTipo As String) As Long
'   TABLE 0, QUERY 1, FORMS 2, REPORTS 3, MACRO 4, MODULI 5; -1 se sconosciuto
    Select Case UCase$(sTipo)
        Case "TABLE":              TipoAccessDi = 0
        Case "QUERY":              TipoAccessDi = 1
        Case "FORMS", "FORM":      TipoAccessDi = 2
        Case "REPORTS", "REPORT":  TipoAccessDi = 3
        Case "MACRO":              TipoAccessDi = 4
        Case "MODULI", "MODULE":   TipoAccessDi = 5
        Case Else:                 TipoAccessDi = -1
    End Select
End Function

Private Function OggettoInIstanza(ByVal app As Object, ByVal nTipo As Long, ByVal nome As String) As Boolean
    Dim col As Object, o As Object
    On Error GoTo FINE
    Select Case nTipo
        Case 0: Set col = app.CurrentData.AllTables
        Case 1: Set col = app.CurrentData.AllQueries
        Case 2: Set col = app.CurrentProject.AllForms
        Case 3: Set col = app.CurrentProject.AllReports
        Case 4: Set col = app.CurrentProject.AllMacros
        Case 5: Set col = app.CurrentProject.AllModules
    End Select
    For Each o In col
        If StrComp(o.Name, nome, vbTextCompare) = 0 Then OggettoInIstanza = True: Exit Function
    Next o
FINE:
End Function

Private Function EliminaInIstanza(ByVal app As Object, ByVal nTipo As Long, ByVal nome As String) As Boolean
    On Error GoTo ERRORE
    app.DoCmd.DeleteObject nTipo, nome
    EliminaInIstanza = Not OggettoInIstanza(app, nTipo, nome)
    If Not EliminaInIstanza Then m_UltimoErrore_s = "oggetto ancora presente dopo l'eliminazione"
    Exit Function
ERRORE:
    m_UltimoErrore_s = "errore " & Err.Number & ": " & Err.Description
End Function

Private Function ImportaInIstanza(ByVal app As Object, ByVal nTipo As Long, ByVal nome As String) As Boolean
'   la destinazione importa dal database corrente (TB12): legge il file, quindi va bene anche se qui l'oggetto e' aperto
    On Error GoTo ERRORE
    app.DoCmd.TransferDatabase 0, "Microsoft Access", CurrentProject.FullName, nTipo, nome, nome, False
    ImportaInIstanza = OggettoInIstanza(app, nTipo, nome)
    If Not ImportaInIstanza Then m_UltimoErrore_s = "oggetto non presente dopo l'importazione"
    Exit Function
ERRORE:
    m_UltimoErrore_s = "errore " & Err.Number & ": " & Err.Description
End Function

Private Function PidIstanza(ByVal app As Object) As Long
    Dim pid As Long
    On Error Resume Next
    GetWindowThreadProcessId app.hWndAccessApp, pid
    PidIstanza = pid
End Function

Private Function ProcessoAttivo(ByVal pid As Long) As Boolean
    Dim o As Object
    On Error Resume Next
    If pid = 0 Then Exit Function
    Set o = GetObject("winmgmts:\\.\root\cimv2").ExecQuery("SELECT ProcessId FROM Win32_Process WHERE ProcessId=" & pid)
    ProcessoAttivo = (o.Count > 0)
End Function

Private Function ChiudiIstanza(ByRef app As Object, ByVal pid As Long) As String
'   chiude il database e Access; se il processo resta vivo (succede con l'automazione) lo termina dopo 20 secondi
    Dim t As Single
    On Error Resume Next
    app.CloseCurrentDatabase
    app.Quit 2                          ' acQuitSaveNone
    Set app = Nothing
    t = Timer
    Do While ProcessoAttivo(pid) And Abs(Timer - t) < 20
        DoEvents
    Loop
    If ProcessoAttivo(pid) Then
        Shell "taskkill /F /PID " & pid, vbHide
        ChiudiIstanza = "AVVISO  la seconda istanza di Access non si chiudeva: terminata (processo " & pid & ")" & vbCrLf
    Else
        ChiudiIstanza = "OK      seconda istanza di Access chiusa" & vbCrLf
    End If
End Function

Private Function InCollezione(ByVal col As Collection, ByVal chiave As String) As Boolean
    Dim v As Variant
    On Error GoTo FINE
    v = col(chiave)
    InCollezione = True
FINE:
End Function

Private Function NomeTB12(ByVal nome As String) As Boolean
'   oggetto del progetto base: nome che inizia con Msys_TB12 (maiuscole/minuscole indifferenti)
    NomeTB12 = (UCase$(Left$(nome, 9)) = "MSYS_TB12")
End Function

Private Function DaCopiareTB12(ByVal nome As String) As Boolean
'   oggetto TB12 da distribuire: prefisso Msys_TB12 e non e' una copia di backup (*_OLD_*)
    DaCopiareTB12 = NomeTB12(nome) And InStr(1, nome, "_OLD_", vbTextCompare) = 0
End Function

Private Function NomeTipo(ByVal nTipo As Long) As String
    Select Case nTipo
        Case 0: NomeTipo = "TABLE"
        Case 1: NomeTipo = "QUERY"
        Case 2: NomeTipo = "FORMS"
        Case 3: NomeTipo = "REPORTS"
        Case 4: NomeTipo = "MACRO"
        Case 5: NomeTipo = "MODULI"
    End Select
End Function

Private Function ColOggetti(ByVal app As Object, ByVal nTipo As Long) As Object
'   collezione AllXxx dell'applicazione indicata (corrente o seconda istanza) per il tipo Access
    Select Case nTipo
        Case 0: Set ColOggetti = app.CurrentData.AllTables
        Case 1: Set ColOggetti = app.CurrentData.AllQueries
        Case 2: Set ColOggetti = app.CurrentProject.AllForms
        Case 3: Set ColOggetti = app.CurrentProject.AllReports
        Case 4: Set ColOggetti = app.CurrentProject.AllMacros
        Case 5: Set ColOggetti = app.CurrentProject.AllModules
    End Select
End Function

Private Sub AggiungiUnico(ByVal col As Collection, ByVal v As Variant, ByVal chiave As String)
    If Not InCollezione(col, chiave) Then col.Add v, chiave
End Sub

Private Function NomiOggetti(ByVal app As Object, ByVal nTipo As Long) As Collection
'   nomi degli oggetti di un tipo (corrente o seconda istanza). Restituisce solo stringhe: gli oggetti
'   dell'altra istanza restano qui dentro e vengono rilasciati all'uscita (altrimenti Access non si chiude)
    Dim col As Object, o As Object, res As New Collection
    Set col = ColOggetti(app, nTipo)
    For Each o In col
        res.Add o.Name
    Next o
    Set o = Nothing: Set col = Nothing
    Set NomiOggetti = res
End Function

Private Function MasterPlanDiDb(ByVal percorsoDb As String) As String
'   <progetto>\MDB\nome.mdb  ->  <progetto>\MASTER_PLAN\MSys_TB12_00_MASTER_PLAN.html
    Dim p As String
    p = Left$(percorsoDb, InStrRev(percorsoDb, "\") - 1)
    MasterPlanDiDb = Left$(p, InStrRev(p, "\")) & "MASTER_PLAN\MSys_TB12_00_MASTER_PLAN.html"
End Function

Public Function SERVIZI_ApriMasterPlan_pf() As Boolean
'#12# master plan del progetto base TB12: prima nella cartella di TB12 (dal collegamento), poi nel progetto corrente
    Dim F As String
    F = MasterPlanDiDb(SERVIZI_PercorsoTB12_pf())
    If Len(Dir$(F)) = 0 Then F = MasterPlanDiDb(CurrentProject.FullName)
    If Len(Dir$(F)) = 0 Then
        MsgBox "Master plan non trovato:" & vbCrLf & F & vbCrLf & vbCrLf & _
               "Generare l'html con MASTER_PLAN\STRUMENTI\GENERA_HTML.bat del progetto Msys_TB12_FILES", vbExclamation, "Master plan"
        Exit Function
    End If
    SERVIZI_ApriMasterPlan_pf = ApriFile(F)
End Function
