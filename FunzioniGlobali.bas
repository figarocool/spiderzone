Attribute VB_Name = "FunzioniGlobali"
 
Global ValoredaScaricare(900)  As Variant
Global CalcoloTotale(900) As Variant
Global Percentuale(900) As Integer
Global MultiSocketID As Integer
Global Estensionedaleggere As String
Global IDREAD As String
Global ErrorLink As Boolean



'**************************************************************************************
'Dichiarazione API per settare finestra in primo piano
'**************************************************************************************
Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long

Public Const SWP_NOACTIVATE = &H10
Public Const SWP_SHOWWINDOW = &H40
Public Const SWP_NOMOVE = &H2
Public Const SWP_NOSIZE = &H1
Public Const HWND_TOPMOST = -1
Public Const HWND_NOTOPMOST = -2
Public Const HWND_BOTTOM = 1
Public Const HWND_TOP = 1


'************************************************************************
' Questa Funzione Serve Per leggere è scrivere nei file .ini
Public Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Public Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As String, ByVal lpFileName As String) As Long
'************************************************************************

Public WriteDati As Variant
Public ControlloTestata(900000) As Long
Public CicloControllo As Long

 


'Variabili Globali
Global ObjSottoPagine As Boolean
 Global DownloadList As String
 Global DownloadSocketClick As Long
 Global BufferSitoDownload As String
 Global NuovoTotale As Long
 Global BufferPagina As String
 Global PaginaSucessiva As String
 Global BufferSitoConID As String
 '*************************************************************************************
 '**** FUNZIONE CHE SERVE PER SISTEMARE GLI ACCENDI è I TAG ERRATI DELLA DESCRIZIONE  *
 '*************************************************************************************
 Function FormattazioneInTabella(TestodaFormattare As String)
 FormattazioneInTabella = Replace(Replace(Replace(Replace(Replace(TestodaFormattare, "&ograve;", "ò"), "&ugrave;", "ù"), "&egrave;", "è"), "<br />", " "), "&agrave", "à")
 End Function
 
 
 '****************************************************************
 'FUNZIONe PER CONTROLLARE SE ESISTONO NEL LINK LE PAGINE HTML   *
 '****************************************************************
 Function LetturaEstensioniHtml(Read As String)

Buffer = Split("*.html,*.php,*.asp,*.php3,*.htm", ",")
    
For Start = 0 To UBound(Buffer)
    LetturaEstensioniHtml = InStr(1, Read, Right(Buffer(Start), Len(Buffer(Start)) - 1))
    If LetturaEstensioniHtml > 0 Then
        LLetturaEstensioniHtml = Right(Buffer(Start), Len(Buffer(Start)) - 1)
        Exit Function
    End If
    LetturaEstensioniHtml = InStr(1, Read, UCase(Right(Buffer(Start), Len(Buffer(Start)))))
    If LetturaEstensioniHtml > 0 Then
       LetturaEstensioniHtml = UCase(Right(Buffer(Start), Len(Buffer(Start))))
       Exit Function
    End If
Next Start
 

 End Function
'*******************************************************************
' FUNZIONE PER  CONTROLLARE LE ESTENSIONI                          *
'*******************************************************************

Function LetturaEstensioni(Read As String)
Dim Ret As String, NC As Long
Ret = String(255, 0)

NC = GetPrivateProfileString(App.Title, "Estensione", "Default", Ret, 255, App.Path & "\" & "main.ini")
If NC <> 0 Then Estensionedaleggere = Left$(Ret, NC)
    Buffer = Split(Estensionedaleggere, ",")
    
For Start = 0 To UBound(Buffer)
    LetturaEstensioni = InStr(1, Read, Right(Buffer(Start), Len(Buffer(Start)) - 1))
    If LetturaEstensioni > 0 Then
        LetturaEstensioni = Right(Buffer(Start), Len(Buffer(Start)) - 1)
        Exit Function
    End If
    LetturaEstensioni = InStr(1, Read, UCase(Right(Buffer(Start), Len(Buffer(Start)))))
    If LetturaEstensioni > 0 Then
       LetturaEstensioni = UCase(Right(Buffer(Start), Len(Buffer(Start))))
       Exit Function
    End If
Next Start
End Function


'**********************************************************************
' FUNZIONE DI CONTROLLO E DI AVVIO PER VEDERE SE IN QUELLA STINGA
' ESISTONO REALMENTE I FILE DA SCARICARE
' SE NON AVVIENE APRE IL WEBBROWSER E/O FTP CLIENT
'**********************************************************************
Function controlloWebStinga(StingaDaControllare As String)

Dim IndirizzoIP As t_RestoElaborazione
Dim IndirizzoFtp As t_RestoElaborazione
Dim Stingadicontrollo As t_RestoElaborazione
Dim StingaUnica As String
Dim Estensione As String
Dim DownloadConSocket As Boolean


StingaUnica = StingaDaControllare
IndirizzoIP = TrackMid(StingaUnica, "http://", "/")
IndirizzoFtp = TrackMid(StingaUnica, "ftp://", "/")
Estensione = LetturaEstensioni(IndirizzoIP.ParteRimanenteStringa)
DownloadConSocket = False
If StingaDaControllare = "" Then Exit Function

CalcoloEstensione = Len(Estensione) - 1
    If CalcoloEstensione > 0 And Len(IndirizzoFtp.ValoreTrovato) = 0 And InStr(1, IndirizzoIP.ParteRimanenteStringa, "?ID=") = 0 Then
       DownloadSocketClick = DownloadSocketClick + 1
       DownloadUrl IndirizzoIP.ValoreTrovato, "/" & IndirizzoIP.ParteRimanenteStringa, FrmPrincipale.txtCartella.Text & "\" & FrmPrincipale.ListFile.ListItems.Item(FrmPrincipale.ListFile.SelectedItem.Index).Text & Estensione
       FrmPrincipale.ListDownload.ListItems.Add FrmPrincipale.ListDownload.ListItems.Count + 1, , FrmPrincipale.ListFile.ListItems.Item(FrmPrincipale.ListFile.SelectedItem.Index).Text & Estensione
       DownloadConSocket = True
    End If
    '****************************************************************
    ' QUESTO IF SERVE PER CONTROLLARE SE E' UNA SEMPLICE PAGINA WEB *
    '****************************************************************
    If Len(IndirizzoFtp.ValoreTrovato) = 0 And InStr(1, IndirizzoIP.ParteRimanenteStringa, "?ID=") = 0 And DownloadConSocket = False And InStr(1, StingaUnica, "softpedia.com") = 0 Then
        FrmBrowser.txtURL = IndirizzoIP.ValoreTrovato & "/" & IndirizzoIP.ParteRimanenteStringa
        FrmBrowser.browser.Navigate IndirizzoIP.ValoreTrovato & "/" & IndirizzoIP.ParteRimanenteStringa
        FrmBrowser.Visible = True
    End If
    '****************************************************************
    ' QUESTO IF SERVE PER CONTROLLARE SE E' UN URL CON FTP          *
    '****************************************************************
    If Len(IndirizzoFtp.ValoreTrovato) <> 0 And DownloadConSocket = False Then
        FrmBrowser.txtURL = IndirizzoFtp.ValoreTrovato & "/" & IndirizzoFtp.ParteRimanenteStringa
        FrmBrowser.browser.Navigate IndirizzoFtp.ValoreTrovato & "/" & IndirizzoFtp.ParteRimanenteStringa
        FrmBrowser.Visible = False
    End If
 
    '****************************************************************
    ' QUESTO IF SERVE PER FAR PARTIRE LA PROCEDURA DI FORMATTAZIONE *
    ' DELLA PAGINA IL SOFTWARE.IT CON RIFERIMENTO ID PER PRELEVARE  *
    ' IL NOME DEL EXE.                                              *
    '****************************************************************
     If Len(IndirizzoFtp.ValoreTrovato) = 0 And InStr(1, IndirizzoIP.ParteRimanenteStringa, "?ID=") > 0 Then
        IDREAD = IndirizzoIP.ParteRimanenteStringa
        MultiSocketID = MultiSocketID + 1
        Load FrmPrincipale.ObjsoftwareID(MultiSocketID)
        FrmPrincipale.ObjsoftwareID(MultiSocketID).Connect "www.ilsoftware.it", 80
     End If
    '****************************************************************
    '* PROCEDURA DI FORMATTAZIONE PER SOFTPEDIA.COM                 *
    '****************************************************************
     If Len(IndirizzoFtp.ValoreTrovato) = 0 And InStr(1, StingaUnica, "softpedia.com") > 0 Then
          FINESTING = IndirizzoIP.ParteRimanenteStringa
          MultiSocketID = MultiSocketID + 1
          Load FrmPrincipale.ObjsoftwarePediaID(MultiSocketID)
          FrmPrincipale.ObjsoftwarePediaID(MultiSocketID).Connect "www.softpedia.com", 80
     End If
          
End Function


