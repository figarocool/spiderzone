VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.Form FrmPrincipale 
   Caption         =   "SpiderZone"
   ClientHeight    =   6900
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   10935
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   6900
   ScaleWidth      =   10935
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.Toolbar tbToolBar 
      Align           =   1  'Align Top
      Height          =   780
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   1376
      ButtonWidth     =   1773
      ButtonHeight    =   1376
      Style           =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   5
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "webServer"
            Key             =   "webServer"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Cerca"
            Key             =   "Cerca"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "In Download"
            Key             =   "Download"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Scaricati"
            Key             =   "Scaricati"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Staff"
            Key             =   "Staff"
         EndProperty
      EndProperty
   End
   Begin VB.Frame FrmRicerca 
      ClipControls    =   0   'False
      Height          =   5895
      Left            =   120
      TabIndex        =   10
      Top             =   840
      Visible         =   0   'False
      Width           =   10815
      Begin MSWinsockLib.Winsock ObjsoftwarePediaID 
         Index           =   0
         Left            =   10080
         Top             =   3840
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
      End
      Begin MSWinsockLib.Winsock ObjSoftPedia 
         Left            =   360
         Top             =   3720
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
      End
      Begin VB.Frame FrmCampoRicerca 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         TabIndex        =   12
         Top             =   120
         Width           =   10575
         Begin VB.CommandButton cmdRicerca 
            Appearance      =   0  'Flat
            Caption         =   "Ricerca"
            Height          =   315
            Left            =   9360
            TabIndex        =   15
            Top             =   240
            Width           =   1095
         End
         Begin VB.TextBox txtRicerca 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   960
            TabIndex        =   14
            Top             =   240
            Width           =   8295
         End
         Begin VB.CheckBox CheckMaxServer 
            Caption         =   "Visualizza solo i primi 10 di ogni server"
            Height          =   180
            Left            =   960
            TabIndex        =   13
            Top             =   600
            Width           =   3375
         End
         Begin VB.Label lbRicerca 
            Caption         =   "Ricerca:"
            BeginProperty Font 
               Name            =   "Terminal"
               Size            =   9
               Charset         =   255
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   240
            TabIndex        =   16
            Top             =   240
            Width           =   615
         End
      End
      Begin MSWinsockLib.Winsock ObjsoftwareID 
         Index           =   0
         Left            =   10080
         Top             =   3240
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
         RemotePort      =   80
      End
      Begin MSWinsockLib.Winsock ObjIlSoftware 
         Left            =   960
         Top             =   3120
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
         RemotePort      =   80
      End
      Begin MSWinsockLib.Winsock OBjScaricametoFile 
         Index           =   0
         Left            =   9480
         Top             =   3240
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
      End
      Begin MSComctlLib.ProgressBar FIndBar 
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   5280
         Width           =   10575
         _ExtentX        =   18653
         _ExtentY        =   450
         _Version        =   393216
         BorderStyle     =   1
         Appearance      =   0
         MousePointer    =   1
         Min             =   1e-4
         Scrolling       =   1
      End
      Begin MSWinsockLib.Winsock ObjDownload 
         Left            =   360
         Top             =   3120
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
         RemotePort      =   80
      End
      Begin MSComctlLib.ImageList ImageList1 
         Left            =   9120
         Top             =   2640
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   32
         ImageHeight     =   32
         MaskColor       =   16711935
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   4
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmSpiderZone.frx":0000
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmSpiderZone.frx":08DA
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmSpiderZone.frx":0C1C
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmSpiderZone.frx":100E
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin MSComctlLib.ListView ListFile 
         Height          =   4095
         Left            =   120
         TabIndex        =   17
         Top             =   1080
         Width           =   10575
         _ExtentX        =   18653
         _ExtentY        =   7223
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   0
      End
      Begin VB.Label lbRisultatiFinali 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   10320
         TabIndex        =   19
         Top             =   5595
         Width           =   375
      End
      Begin VB.Label lbRisultati 
         Caption         =   "Numero di Risultati Trovati:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   7920
         TabIndex        =   18
         Top             =   5595
         Width           =   2415
      End
   End
   Begin VB.Frame FrmDownload 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   5895
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Visible         =   0   'False
      Width           =   10815
      Begin VB.CommandButton TerminaDownload 
         Appearance      =   0  'Flat
         Caption         =   "Termina il Download"
         Height          =   375
         Left            =   120
         TabIndex        =   20
         Top             =   5400
         Visible         =   0   'False
         Width           =   2415
      End
      Begin MSComctlLib.ListView ListDownload 
         Height          =   5055
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   10575
         _ExtentX        =   18653
         _ExtentY        =   8916
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   0
      End
   End
   Begin VB.Frame FrmServer 
      Height          =   5895
      Left            =   120
      TabIndex        =   3
      Top             =   840
      Width           =   10815
      Begin MSComctlLib.ListView LstServer 
         Height          =   5535
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   10575
         _ExtentX        =   18653
         _ExtentY        =   9763
         View            =   3
         Arrange         =   2
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         Checkboxes      =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   0
      End
   End
   Begin VB.Frame FrmScaricati 
      BeginProperty Font 
         Name            =   "Terminal"
         Size            =   9
         Charset         =   255
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5895
      Left            =   120
      TabIndex        =   5
      Top             =   840
      Visible         =   0   'False
      Width           =   10815
      Begin VB.CommandButton cmdExplora 
         Caption         =   "Explora Cartella"
         Height          =   375
         Left            =   8400
         TabIndex        =   22
         Top             =   5280
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.CommandButton cmdCambia 
         Caption         =   "Cambia Cartella "
         Height          =   375
         Left            =   120
         TabIndex        =   21
         Top             =   5280
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.TextBox txtEstenzione 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   9720
         TabIndex        =   9
         Text            =   "*.*"
         Top             =   240
         Width           =   975
      End
      Begin MSComctlLib.ImageList libreriaFile 
         Left            =   9840
         Top             =   2760
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   1
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmSpiderZone.frx":1594
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.FileListBox FileScaricati 
         Height          =   675
         Left            =   9720
         TabIndex        =   8
         Top             =   3480
         Visible         =   0   'False
         Width           =   735
      End
      Begin MSComctlLib.ListView FileList 
         Height          =   4575
         Left            =   120
         TabIndex        =   7
         Top             =   600
         Width           =   10575
         _ExtentX        =   18653
         _ExtentY        =   8070
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         Icons           =   "libreriaFile"
         SmallIcons      =   "libreriaFile"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   0
      End
      Begin VB.TextBox txtCartella 
         Appearance      =   0  'Flat
         Height          =   270
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Menu File 
      Caption         =   "File"
      Begin VB.Menu ExploreDownload 
         Caption         =   "Explora la cartella di Download"
      End
      Begin VB.Menu spazio 
         Caption         =   "-"
      End
      Begin VB.Menu DownloadReport 
         Caption         =   "Download Report"
      End
      Begin VB.Menu Spazio03 
         Caption         =   "-"
      End
      Begin VB.Menu Exit 
         Caption         =   "Exit"
      End
      Begin VB.Menu Modifica 
         Caption         =   "Modifica"
      End
      Begin VB.Menu Anulla 
         Caption         =   "Anulla"
      End
      Begin VB.Menu Spazio02 
         Caption         =   "-"
      End
      Begin VB.Menu Taglia 
         Caption         =   "Taglia"
         Shortcut        =   ^X
      End
      Begin VB.Menu Copia 
         Caption         =   "Copia"
         Shortcut        =   ^C
      End
      Begin VB.Menu Incolla 
         Caption         =   "Incolla"
         Shortcut        =   ^V
      End
      Begin VB.Menu spazio04 
         Caption         =   "-"
      End
   End
   Begin VB.Menu Help 
      Caption         =   "Help"
   End
End
Attribute VB_Name = "FrmPrincipale"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function InitCommonControls Lib "Comctl32.dll" () As Long

 Dim SelectList As Boolean

Private Sub cmdCambia_Click()
    With FrmDirectory
        .Show
        .lstModuli.Selected(0) = True
    End With
End Sub

Private Sub DownloadEstensione_Click()
FrmEstensione.Show

End Sub

Private Sub ExploreDownload_Click()
 Shell "Explorer.exe" & " " & txtCartella.Text, vbNormalFocus
End Sub

Private Sub Form_Initialize()
FrmLogo.Show
Dim X As Long
X = InitCommonControls
 


End Sub
'*********************************************************************************
' FUNZIONE PER LA LISTA DEI FILE NELLA CARTELLA USANDO UNA LISTVIEW & UNA LISTFILE
'*********************************************************************************
 
Public Function GetColumns(Controllo As ListView)
      
            
            With Controllo.ColumnHeaders
                .Add , , "Nome file", 6000
                .Add , , "Percorso"
                .Add , , "Spazio"
            End With
        End Function
        
        Public Function GetFiles(Path As String, Controllo As ListView, sorgente As FileListBox)

            With Controllo.ListItems
            On Error Resume Next
                sorgente.Path = Path
                If Err.Number = 76 Then
                    FrmWizard.Show 0
                End If
                
                Dim I As Integer
                Dim X As Variant
                Dim LenFile
                
                    For I = 0 To sorgente.ListCount - 1
                        Set X = .Add(, , sorgente.List(I), , 1)
                            X.SubItems(1) = Path
                            LenFile = sorgente.List(I)
                            X.SubItems(2) = FileLen(Path & "\" & LenFile) & " byte"
                    Next I
            End With
        End Function
'*************************************


Private Sub cmdExplora_Click()
 Shell "Explorer.exe" & " " & txtCartella.Text, vbNormalFocus
 
End Sub

Private Sub cmdRicerca_Click()
 Dim Ciclo As Integer
 Dim ServerAttivi As Boolean
 lbRisultatiFinali.Caption = 0
 CicloControllo = 0
   ' Resetta La Barra DI Ricerca Dei ListFile
    ListFile.ListItems.Clear
    NuovoTotale = 0
    ' Se Nella WebSelect C'e' Selezionato il Sito Download.com
    ' Fa partire il ObjDownload
    For Ciclo = 1 To LstServer.ListItems.Count
     
     If LstServer.ListItems(Ciclo).Checked = True Then
        ServerAttivi = True
    End If
    
    Next Ciclo
    '*****************************************'
    ' SVUOTA ARRAY DEI LINK PER IL DOWNLOAD   '
    '*****************************************'
    DownloadList = ""
        
        If LstServer.ListItems(1).Checked = True And ServerAttivi = True Then
            ObjSottoPagine = False
            ObjDownload.Close
            ObjDownload.Connect "www.download.com", 80
             
        End If
        
          If LstServer.ListItems(2).Checked = True And ServerAttivi = True Then
            ObjilsoftwarePagineSucessive = False
            ObjIlSoftware.Close
            ObjIlSoftware.Connect "www.ilsoftware.it", 80
        End If
        
        If LstServer.ListItems(3).Checked = True And ServerAttivi = True Then
            ObjSoftPEdiaPagina = 1
            ObjSoftPedia.Close
            ObjSoftPedia.Connect "www.softpedia.com", 80
        End If
              
        If ServerAttivi = False Then
            MsgBox "Nessun Server selezionato nella lista", vbInformation
            Exit Sub
        End If
        
   
    ' Se non c'e' niente Selezionato Restituisce Il Seguente MEssaggio
    If Len(txtRicerca.Text) = 0 Then
        MsgBox "Riempire il Campo della Ricerda", vbInformation
        Exit Sub
    End If
    
End Sub


 



Private Sub FileList_DblClick()
Dim OpenFile As String
 OpenFile = txtCartella.Text & "\" & FileList.SelectedItem.Text
Shell "cmd.exe /c" & Chr(32) & """" & OpenFile & """", vbHide
End Sub

 

Private Sub Form_Load()
Dim Ret As String, NC As Long

 
 
 
 
   
    
    Ret = String(255, 0)
    NC = GetPrivateProfileString(App.Title, "Directory", "Default", Ret, 255, App.Path & "\" & "main.ini")
    If NC <> 0 Then Ret = Left$(Ret, NC)
    
   
      If NC > 0 Then
        txtCartella.Text = Ret
        GetColumns FileList
        GetFiles Ret, FileList, FileScaricati
    End If
 
    
    ' Questa Funzione Server Per Formattare la ListServer
     LstServer.ColumnHeaders.Add , , "Seleziona i Server da cui prendere i risultati "
     LstServer.ColumnHeaders.Item(1).Width = 5000
     LstServer.ColumnHeaders.Add , , "Descrizione"
     LstServer.ColumnHeaders.Item(2).Width = 5400
     
     ' Ora inserisco i siti Nella Lista
     
     LstServer.ListItems.Add , , "download.com"
     LstServer.ListItems.Add , , "ilsoftware.it"
     LstServer.ListItems.Add , , "softpedia.com"
     LstServer.ListItems.Item(1).SubItems(1) = "Portale Europe che contiene software stranieri"
     LstServer.ListItems.Item(2).SubItems(1) = "Portale dedicato al Software Italiano con ottime recensioni"
     LstServer.ListItems.Item(3).SubItems(1) = "Portale Inglese dedicato al Software Mondiale con ottime recensioni"
     tbToolBar.Buttons.Item(1).MixedState = True
     
    
    ' Questa Funzione Server Per Formattare la ListFile
    
    ListFile.ColumnHeaders.Add , , "Nome Applicazione"
    ListFile.ColumnHeaders.Add , , "Descrizione"
 
    ListFile.ColumnHeaders.Item(1).Width = 3000
    ListFile.ColumnHeaders.Item(2).Width = 7000
    

    
    ListDownload.ColumnHeaders.Add , , "Nome Applicazione"
    ListDownload.ColumnHeaders.Add , , "Avanzamento"
    
    ListDownload.ColumnHeaders.Item(1).Width = 3000
    ListDownload.ColumnHeaders.Item(2).Width = 7000
    
    NC = GetPrivateProfileString(App.Title, "Wizard", "Default", Ret, 255, App.Path & "\" & "main.ini")
    If NC <> 0 Then Ret = Left$(Ret, NC)
     If Ret = 0 Then
        FrmWizard.Visible = True
        FrmPrincipale.Visible = False
    End If
        

End Sub



 




 

 

 

 

 

Private Sub Form_Unload(Cancel As Integer)
End

End Sub

Private Sub ListDownload_DblClick()
Dim OpenFile As String
 OpenFile = txtCartella.Text & "\" & ListDownload.SelectedItem.Text
Shell "cmd.exe /c" & Chr(32) & """" & OpenFile & """", vbHide
 
End Sub

Private Sub ListFile_Click()
Dim ArrayDownload As Variant
Dim IndirizzoIP As t_RestoElaborazione
Dim IndirizzoFtp As t_RestoElaborazione
Dim StingaUnica As String
Dim CarattereA, CarattereB As String
Dim uguaglianza As Integer


If Len(DownloadList) = 0 Or ListFile.ListItems.Count = 0 Then Exit Sub
'*************************************************************
' QUESTA FUNZIONE CONTROLLA SE IL FILE E STATO GIA SCARICATO *
'*************************************************************
For Start = 0 To ListDownload.ListItems.Count
    If Start >= 1 Then
        '**********************************************
        ' CICLO DI CONTROLLO DEI CARATTERI UGUALI !!  *
        ' SE I CARATTERI UGUALi SONO MAGGIORI DI 4    *
        '**********************************************
        For Ciclo = 1 To Len(ListDownload.ListItems(Start)) - 4
            CarattereA = Mid(ListFile.SelectedItem.Text, Ciclo, 1)
            CarattereB = Mid(ListDownload.ListItems(Start), Ciclo, 1)
    If CarattereA = CarattereB Then uguaglianza = uguaglianza + 1
    If uguaglianza = 5 Then Exit Sub
    Next Ciclo
    End If
Next Start
    
ArrayDownload = Split(DownloadList, "###")
ListFile.ListItems.Item(ListFile.SelectedItem.Index).Bold = True
StingaUnica = ArrayDownload(ListFile.SelectedItem.Index)
controlloWebStinga StingaUnica
 


 End Sub
 


Private Sub ObjDownload_Close()
    ObjDownload.Close
    WebDownload "www.download.com", BufferSitoDownload
    BufferSitoDownload = ""
    FrmPrincipale.lbRisultatiFinali = FrmPrincipale.ListFile.ListItems.Count
    '****************************************************************
    '* SE IL CICLO CONTROLLO DEI DATI E' UGUALE A 0 CHIUDI LA BARRA *
    '****************************************************************
    If CicloControllo = 0 Then
          FrmPrincipale.FIndBar.Value = FrmPrincipale.FIndBar.Max
    End If
End Sub






Private Sub ObjIlSoftware_Close()
    ObjIlSoftware.Close
     WebIlSoftware "www.ilsoftware.it", BufferSitoIlsoftware, "Ricerca"
     FrmPrincipale.lbRisultatiFinali = FrmPrincipale.ListFile.ListItems.Count
    BufferSitoIlsoftware = ""
      If CicloControllo = 0 Then
          FrmPrincipale.FIndBar.Value = FrmPrincipale.FIndBar.Max
    End If
End Sub

Private Sub ObjIlSoftware_Connect()
'********************************************'
'*  SE LA VARIABILE OBJSOTTOPAGINE E' FALSA *'
'*  APRI LA 1 PAGINA DI RICERCA SE CAMBIA APRI LE SUCESSIVE *'
'***********************************************************

With ObjIlSoftware    '* ISTANZIA OGGETTO OBJSOFTWARE
    If ObjilsoftwarePagineSucessive = False Then
        .SendData "GET " & "/cercadl.asp?stringa=" & Replace(txtRicerca.Text, " ", "+") & "&ric=lib&dove=tutto" & " " & "HTTP/1.0" & vbCrLf
        ObjilsoftwarePagineSucessive = True
    Else
        .SendData "GET " & " http://www.ilsoftware.it/cercadl.asp?ric=lib&stringa=mp3&dove=tutto&ord=&num=" & NumeroPagineSucessive & " " & "HTTP/1.0" & vbCrLf
     End If
        .SendData "Accept: */*" & vbCrLf
        .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
        .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
        .SendData "Host: " & "www.ilsoftware.it" & vbCrLf
        .SendData vbCrLf
    
End With
End Sub

Private Sub ObjIlSoftware_DataArrival(ByVal bytesTotal As Long)
Dim bufferpachetto As String

    With ObjIlSoftware
        .GetData bufferpachetto, vbSring
                BufferSitoIlsoftware = BufferSitoIlsoftware & bufferpachetto
    End With
   FrmPrincipale.lbRisultatiFinali = FrmPrincipale.ListFile.ListItems.Count
    '*********************************************
    ' FUNZIONE DI INCREMENTAZIONE PER LA BARRA   *
    '*********************************************
             If CicloControllo = 0 Then
                    FIndBar.Value = 1
                    CicloControllo = 1
            Else
                CicloControllo = CicloControllo + 1
                FIndBar.Value = CicloControllo
          End If

      
End Sub



 


Private Sub OBjScaricametoFile_Close(Index As Integer)
If ErrorLink = True Then
     ListDownload.ListItems.Item(Index).SubItems(1) = "Inpossibili determinare il link giusto."
 End If
End Sub

Private Sub OBjScaricametoFile_DataArrival(Index As Integer, ByVal bytesTotal As Long)
Dim FileLocation As t_RestoElaborazione
Dim BufferTotaleLetto As t_RestoElaborazione
Dim Buffer As String
Dim Data As String
    OBjScaricametoFile(Index).GetData Data, vbString
    '***************************************************************
    ' FILELOCATION SERVE PER VEDERE DOVE RISIEDE VERAMENTE IL FILE *
    '***************************************************************
    FileLocation = TrackMid(Mid(Data, 1, InStr(1, Data, vbCrLf & vbCrLf)), "Location:", Chr(13))
    '********************************************************************************
    ' DA QUI POSSO PRELEVARe I PRIMI CAMPI DEL METODO GET/SERVER                    *
    ' UNA VOLTA TERMINATI SVUOTA LA VARIABILE IN MODO CHE INZI IL DOWNLOAD DEL FILE *
    '********************************************************************************
    Buffer = Data
    ErrorLink = False
    BufferTotaleLetto = TrackMid(Buffer, "Content-Length:", Chr(13))
    '****************************************************
    ' SE IL VALORE DI BUFFERTOTALELETTO E DIVERSO DA 0  *
    '****************************************************
 If Len(BufferTotaleLetto.ValoreTrovato) <> 0 Then
    ValoredaScaricare(Index) = BufferTotaleLetto.ValoreTrovato
    Data = Mid$(Data, InStr(1, Data, vbCrLf & vbCrLf) + 4)
End If
   
 
    '*******************************************************************
    ' SE IL FILELOCATION CHE SERVER PER INTESTAZIONE HTTP              *
    ' E VUOTO VUOL DIRE CHE NON E INTESTAZIONE QUINDI SCRIVI IL BUFFER *
    '*******************************************************************
If Len(FileLocation.ValoreTrovato) = 0 And ValoredaScaricare(Index) <> 0 And Len(Data) <> 0 Then
    CalcoloTotale(Index) = CalcoloTotale(Index) + Len(Data)
    Percentuale(Index) = Int(CalcoloTotale(Index) * 100 / ValoredaScaricare(Index))
    ListDownload.ListItems.Item(Index).SubItems(1) = ""
    ListDownload.ListItems.Item(Index).SubItems(1) = Percentuale(Index) & "%"
    Put Index, , Data
    '********************************************************
    ' SE LA PERCENTUALE = 100 CHIUDI IL SOCKET APERTO       *
    ' E IL FILE CHE STA SCRIVENDO.                          *
    '********************************************************
    If Percentuale(Index) >= 100 Then
        Close Index
        OBjScaricametoFile(Index).Close
        ListDownload.ListItems.Item(Index).SubItems(1) = "Download Completato."
    End If
 Else
    If Len(FileLocation.ValoreTrovato) > 0 And LetturaEstensioni(FileLocation.ValoreTrovato) > 0 Then
        ListDownload.ListItems.Item(Index).SubItems(1) = "Link Inesatto, Ricerca del nuovo Link."
        controlloWebStinga FileLocation.ValoreTrovato
     Else
        ListDownload.ListItems.Item(Index).SubItems(1) = "Secondo link Inesatto, si prega di verificarlo via web !"
     End If
 End If
 
 End Sub

Private Sub ObjDownload_Connect()
'********************************************'
'*  SE LA VARIABILE OBJSOTTOPAGINE E' FALSA *'
'*  APRI LA 1 PAGINA DI RICERCA SE CAMBIA APRI LE SUCESSIVE *'
'***********************************************************

With ObjDownload    '* ISTANZIA OGGETTO OBJDOWNLOAD
        If ObjSottoPagine = False Then
            .SendData "GET " & "/3120-20_4-0.html?qt=" & Replace(txtRicerca.Text, " ", "+") & " " & "HTTP/1.0" & vbCrLf
            ObjSottoPagine = True
        Else
            .SendData "GET /3120-20_4-0-" & PaginaSucessiva & "-" & "0.html?qt=" & txtRicerca.Text & " HTTP/1.0" & vbCrLf
        End If
        .SendData "Accept: */*" & vbCrLf
        .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
        .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
        .SendData "Host: " & "www.download.com" & vbCrLf
        .SendData vbCrLf
End With
End Sub

 
Private Sub ObjDownload_DataArrival(ByVal bytesTotal As Long)
Dim bufferpachetto As String

    With ObjDownload
        .GetData bufferpachetto, vbSring
                BufferSitoDownload = BufferSitoDownload & bufferpachetto
                FrmPrincipale.lbRisultatiFinali = FrmPrincipale.ListFile.ListItems.Count
    End With
          If CicloControllo = 0 Then
                    FIndBar.Value = 1
                    CicloControllo = 1
            Else
                CicloControllo = CicloControllo + 1
                FIndBar.Value = CicloControllo
          End If
End Sub

 

 

Private Sub ObjSoftPedia_Close()
    ObjSoftPedia.Close
     WebSoftPEdia "www.softpedia.com", BufferSitoSoftPEdia, "Ricerca"
     FrmPrincipale.lbRisultatiFinali = FrmPrincipale.ListFile.ListItems.Count
    BufferSitoSoftPEdia = ""
End Sub

Private Sub ObjSoftPedia_Connect()
'********************************************'
'*  SE LA VARIABILE OBJSOTTOPAGINE E' FALSA *'
'*  APRI LA 1 PAGINA DI RICERCA SE CAMBIA APRI LE SUCESSIVE *'
'***********************************************************

With ObjSoftPedia    '* ISTANZIA OGGETTO OBJSOFTPEDIA
    .SendData "GET " & "/progSearch/" & Replace(txtRicerca.Text, Chr(32), "%20") & "," & ObjSoftPEdiaPagina & " HTTP/1.0" & vbCrLf
    .SendData "Accept: */*" & vbCrLf
    .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
    .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
    .SendData "Host: " & "www.softpedia.com" & vbCrLf
    .SendData vbCrLf
End With
End Sub

 

Private Sub ObjSoftPedia_DataArrival(ByVal bytesTotal As Long)
Dim bufferpachetto As String
     FrmPrincipale.lbRisultatiFinali = FrmPrincipale.ListFile.ListItems.Count
    With ObjSoftPedia
        .GetData bufferpachetto, vbSring
                BufferSitoSoftPEdia = BufferSitoSoftPEdia & bufferpachetto
    End With
    
End Sub

Private Sub ObjsoftwareID_Close(Index As Integer)
    ObjsoftwareID(Index).Close
     WebIlSoftware "www.ilsoftware.it", BufferSitoConID, "ID"
     BufferSitoConID = ""
End Sub

Private Sub ObjsoftwareID_Connect(Index As Integer)
  With ObjsoftwareID(Index)
    .SendData "GET " & "/" & IDREAD & " HTTP/1.0" & vbCrLf
    .SendData "Accept: */*" & vbCrLf
    .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
    .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
    .SendData "Host: " & "www.ilsoftware.it" & vbCrLf
    .SendData vbCrLf
   End With
End Sub

 

Private Sub ObjsoftwareID_DataArrival(Index As Integer, ByVal bytesTotal As Long)
Dim bufferpachetto As String

    With ObjsoftwareID(Index)
        .GetData bufferpachetto, vbSring
                BufferSitoConID = BufferSitoConID & bufferpachetto
    End With
End Sub

Private Sub ObjsoftwarePediaID_Close(Index As Integer)
     ObjsoftwarePediaID(Index).Close
     WebSoftPEdia "www.softpedia.com", BufferSitoObjPEdiaID, "ID"
     BufferSitoObjPEdiaID = ""
End Sub

Private Sub ObjsoftwarePediaID_Connect(Index As Integer)
  With ObjsoftwarePediaID(Index)
    .SendData "GET " & "/" & FINESTING & " HTTP/1.0" & vbCrLf
    .SendData "Accept: */*" & vbCrLf
    .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
    .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
    .SendData "Host: " & "www.softpedia.com" & vbCrLf
    .SendData vbCrLf
   End With
End Sub
 

Private Sub ObjsoftwarePediaID_DataArrival(Index As Integer, ByVal bytesTotal As Long)
Dim bufferpachetto As String
    With ObjsoftwarePediaID(Index)
        .GetData bufferpachetto, vbSring
                BufferSitoObjPEdiaID = BufferSitoObjPEdiaID & bufferpachetto
    End With
End Sub

Private Sub tbToolBar_ButtonClick(ByVal Button As MSComctlLib.Button)

If Button = "Connetti" Then
     MsgBox LstServer.ListItems(1).Checked
     
End If
If Button = "webServer" Then
    FrmServer.Visible = True
    FrmDownload.Visible = False
    FrmRicerca.Visible = False
    FrmScaricati.Visible = False
    cmdCambia.Visible = False
    cmdExplora.Visible = False
    TerminaDownload.Visible = False
    tbToolBar.Buttons.Item(1).MixedState = True
    tbToolBar.Buttons.Item(2).MixedState = False
    tbToolBar.Buttons.Item(3).MixedState = False
    tbToolBar.Buttons.Item(4).MixedState = False
End If

If Button = "Cerca" Then
    FrmRicerca.Visible = True
    FrmDownload.Visible = False
    FrmServer.Visible = False
    FrmScaricati.Visible = False
    cmdCambia.Visible = False
    cmdExplora.Visible = False
    TerminaDownload.Visible = False
    tbToolBar.Buttons.Item(2).MixedState = True
    tbToolBar.Buttons.Item(3).MixedState = False
    tbToolBar.Buttons.Item(1).MixedState = False
    tbToolBar.Buttons.Item(4).MixedState = False
    
    
End If

If Button = "In Download" Then
    FrmDownload.Visible = True
    TerminaDownload.Visible = True
    FrmServer.Visible = False
    FrmRicerca.Visible = False
    FrmScaricati.Visible = False
    cmdCambia.Visible = False
    cmdExplora.Visible = False
    tbToolBar.Buttons.Item(1).MixedState = False
    tbToolBar.Buttons.Item(2).MixedState = False
    tbToolBar.Buttons.Item(3).MixedState = True
    tbToolBar.Buttons.Item(4).MixedState = False
End If

If Button = "Scaricati" Then
    cmdCambia.Visible = True
    cmdExplora.Visible = True
    FrmDownload.Visible = False
    FrmServer.Visible = False
    FrmRicerca.Visible = False
    FrmScaricati.Visible = True
    TerminaDownload.Visible = False
    tbToolBar.Buttons.Item(1).MixedState = False
    tbToolBar.Buttons.Item(2).MixedState = False
    tbToolBar.Buttons.Item(3).MixedState = False
    tbToolBar.Buttons.Item(4).MixedState = True
    FileScaricati.Refresh
    FrmPrincipale.FileList.ColumnHeaders.Clear
    FrmPrincipale.FileList.ListItems.Clear
    GetColumns FrmPrincipale.FileList
    GetFiles txtCartella.Text, FrmPrincipale.FileList, FrmPrincipale.FileScaricati
     
End If
    
If Button = "Staff" Then
    FrmAbout.Visible = True
    End If
    
    
End Sub


Private Sub TerminaDownload_Click()
    If ListDownload.ListItems.Count <> 0 Then
           OBjScaricametoFile(ListDownload.SelectedItem.Index).Close
           ListDownload.ListItems.Item(ListDownload.SelectedItem.Index).SubItems(1) = "Download Terminato"
    End If
 
End Sub

Private Sub txtEstenzione_Change()
    FileScaricati.Pattern = txtEstenzione.Text
    FileList.ListItems.Clear
    FrmPrincipale.FileList.ColumnHeaders.Clear
    GetColumns FileList
    GetFiles txtCartella.Text, FileList, FileScaricati
End Sub



Private Sub txtRicerca_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdRicerca_Click
End If
    
End Sub
