VERSION 5.00
Begin VB.Form FrmWizard 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Wizard del Primo Avvio di SpiderZone"
   ClientHeight    =   5595
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8220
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5595
   ScaleWidth      =   8220
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdIndietro 
      Caption         =   "< Indietro "
      Height          =   375
      Left            =   5040
      TabIndex        =   1
      Top             =   5160
      Width           =   1455
   End
   Begin VB.CommandButton cmdAvanti 
      Caption         =   "Avanti >"
      Height          =   375
      Left            =   6720
      TabIndex        =   0
      Top             =   5160
      Width           =   1455
   End
   Begin VB.Frame FrmPresentazione 
      BackColor       =   &H00FFFFFF&
      Height          =   5175
      Left            =   -120
      TabIndex        =   2
      Top             =   -120
      Width           =   8415
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   4095
         Left            =   120
         Picture         =   "FrmWizard.frx":0000
         ScaleHeight     =   4095
         ScaleWidth      =   2655
         TabIndex        =   25
         Top             =   0
         Width           =   2655
      End
      Begin VB.Label Label3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Per continuare, cliccare su Avanti."
         Height          =   255
         Left            =   3120
         TabIndex        =   5
         Top             =   4680
         Width           =   2535
      End
      Begin VB.Label Label2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Questo Winzard ti aiuterà a fare i primi passi nella configurazione di SpiderZone"
         Height          =   495
         Left            =   3120
         TabIndex        =   4
         Top             =   1320
         Width           =   4575
      End
      Begin VB.Label Label1 
         BackColor       =   &H8000000E&
         Caption         =   "BENVENUTO su Spiderzone"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3120
         TabIndex        =   3
         Top             =   360
         Width           =   3135
      End
   End
   Begin VB.Frame FrmSucessivo 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5175
      Left            =   0
      TabIndex        =   6
      Top             =   -240
      Visible         =   0   'False
      Width           =   8295
      Begin VB.Frame FrmLogo 
         BackColor       =   &H00FFFFFF&
         Height          =   1215
         Left            =   -120
         TabIndex        =   18
         Top             =   -120
         Visible         =   0   'False
         Width           =   8415
         Begin VB.Label Generale 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Inpostazioni Generali:"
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
            Left            =   240
            TabIndex        =   19
            Top             =   840
            Width           =   2055
         End
      End
      Begin VB.Frame FrmDirectory 
         Caption         =   "Seleziona la seguente Cartella dove dovra avvenire il Download:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   120
         TabIndex        =   12
         Top             =   1080
         Width           =   8055
         Begin VB.TextBox txtPath 
            Height          =   285
            Left            =   120
            MultiLine       =   -1  'True
            TabIndex        =   15
            Top             =   1680
            Width           =   7815
         End
         Begin VB.DriveListBox Drive1 
            Height          =   315
            Left            =   120
            TabIndex        =   14
            Top             =   240
            Width           =   7815
         End
         Begin VB.DirListBox dirDownload 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   990
            Left            =   120
            TabIndex        =   13
            Top             =   600
            Width           =   7815
         End
      End
      Begin VB.Frame FrmEstensioni 
         Caption         =   "Estensioni:"
         Height          =   1935
         Left            =   120
         TabIndex        =   7
         Top             =   3120
         Width           =   8055
         Begin VB.ListBox listEstensioni 
            Height          =   840
            Left            =   120
            TabIndex        =   11
            Top             =   240
            Width           =   7815
         End
         Begin VB.TextBox txtScritturaEstensioni 
            Height          =   285
            Left            =   5040
            TabIndex        =   10
            Top             =   1200
            Width           =   2895
         End
         Begin VB.CommandButton Inserisci 
            Caption         =   "+"
            Height          =   375
            Left            =   3840
            TabIndex        =   9
            Top             =   1200
            Width           =   495
         End
         Begin VB.CommandButton Elimina 
            Caption         =   "-"
            Height          =   375
            Left            =   4440
            TabIndex        =   8
            Top             =   1200
            Width           =   495
         End
         Begin VB.Label Label4 
            Caption         =   "Inserisci le estensioni, che il programma dovra prelevare per il download. Si consiglia di lasciare quelle di Default."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   615
            Left            =   120
            TabIndex        =   16
            Top             =   1200
            Width           =   3615
         End
      End
   End
   Begin VB.Frame frmFinale 
      BackColor       =   &H80000009&
      Height          =   5175
      Left            =   -360
      TabIndex        =   17
      Top             =   -120
      Visible         =   0   'False
      Width           =   8655
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   4095
         Left            =   360
         Picture         =   "FrmWizard.frx":3521
         ScaleHeight     =   4095
         ScaleWidth      =   2655
         TabIndex        =   24
         Top             =   240
         Width           =   2655
      End
      Begin VB.Label Label9 
         BackColor       =   &H00FFFFFF&
         Caption         =   $"FrmWizard.frx":6706
         Height          =   855
         Left            =   3120
         TabIndex        =   23
         Top             =   1920
         Width           =   3975
      End
      Begin VB.Label Label8 
         BackColor       =   &H8000000E&
         Caption         =   "Completamento Wizard"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3120
         TabIndex        =   22
         Top             =   480
         Width           =   3135
      End
      Begin VB.Label Label7 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Hai completato il processo d'impostazione passo-passo."
         Height          =   255
         Left            =   3120
         TabIndex        =   21
         Top             =   1440
         Width           =   4095
      End
      Begin VB.Label Label6 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Per chiudere questo Wizard, clicca su Fine."
         Height          =   375
         Left            =   3120
         TabIndex        =   20
         Top             =   4560
         Width           =   3255
      End
   End
End
Attribute VB_Name = "FrmWizard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Bottone As Integer

 
   

 
Private Sub cmdAvanti_Click()

If cmdAvanti.Caption = "Fine" Then
    WritePrivateProfileString App.Title, "Wizard", 1, App.Path & "\" & "main.ini"
    WritePrivateProfileString App.Title, "Directory", txtPath.Text, App.Path & "\" & "main.ini"
    FrmPrincipale.txtCartella.Text = txtPath.Text
    FrmWizard.Visible = False
    FrmPrincipale.Visible = True
    Exit Sub
End If

If Bottone = 0 Then
    listEstensioni.Clear
    FrmPresentazione.Visible = False
    FrmSucessivo.Visible = True
    FrmLogo.Visible = True
    On Error Resume Next
    Dim Ret As String, NC As Long
    SetWindowPos Me.hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_SHOWWINDOW Or SWP_NOSIZE Or SWP_NOMOVE
    CicloDirectory = 1
    FlagSalvataggio = False
    Ret = String(255, 0)
   
    NC = GetPrivateProfileString(App.Title, "Directory", "Default", Ret, 255, App.Path & "\" & "main.ini")
    If NC <> 0 Then Ret = Left$(Ret, NC)
    
    dirDownload.Path = Ret
    txtPath.Text = Ret
    txtPath.Text = dirDownload.Path
    Drive1.Drive = dirDownload.Path
    lstModuli.AddItem ("Directory")
    lstModuli.AddItem ("Estensioni")
    
    Ret = String(255, 0)
    NC = GetPrivateProfileString(App.Title, "Estensione", "Default", Ret, 255, App.Path & "\" & "main.ini")
    If NC <> 0 Then Estensionedaleggere = Left$(Ret, NC)
    Buffer = Split(Estensionedaleggere, ",")
    
    For Start = 0 To UBound(Buffer)
        listEstensioni.AddItem (Buffer(Start))
    Next Start
    Bottone = 1
Else
    FrmPresentazione.Visible = False
    FrmSucessivo.Visible = False
    FrmLogo.Visible = False
    frmFinale.Visible = True
    cmdAvanti.Caption = "Fine"
End If

 
    
    
    
End Sub

Private Sub cmdIndietro_Click()
If Bottone = 1 Then
    FrmPresentazione.Visible = True
    FrmSucessivo.Visible = False
     frmFinale.Visible = False
    Bottone = 0
Else
   FrmSucessivo.Visible = False
   FrmPresentazione.Visible = True
   frmFinale.Visible = False
   
End If
If cmdAvanti.Caption = "Fine" Then
    listEstensioni.Clear
    FrmPresentazione.Visible = False
    FrmSucessivo.Visible = True
    FrmLogo.Visible = True
    On Error Resume Next
    Dim Ret As String, NC As Long
    SetWindowPos Me.hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_SHOWWINDOW Or SWP_NOSIZE Or SWP_NOMOVE
    CicloDirectory = 1
    FlagSalvataggio = False
    Ret = String(255, 0)
   
    NC = GetPrivateProfileString(App.Title, "Directory", "Default", Ret, 255, App.Path & "\" & "main.ini")
    If NC <> 0 Then Ret = Left$(Ret, NC)
    
    dirDownload.Path = Ret
    txtPath.Text = Ret
    txtPath.Text = dirDownload.Path
    Drive1.Drive = dirDownload.Path
    lstModuli.AddItem ("Directory")
    lstModuli.AddItem ("Estensioni")
    
    Ret = String(255, 0)
    NC = GetPrivateProfileString(App.Title, "Estensione", "Default", Ret, 255, App.Path & "\" & "main.ini")
    If NC <> 0 Then Estensionedaleggere = Left$(Ret, NC)
    Buffer = Split(Estensionedaleggere, ",")
    
    For Start = 0 To UBound(Buffer)
        listEstensioni.AddItem (Buffer(Start))
    Next Start
    Bottone = 1
    cmdAvanti.Caption = "Avanti >"
    frmFinale.Visible = False
    rmPresentazione.Visible = False
    Evento = False
End If

 
 

End Sub

Private Sub dirDownload_Change()
 txtPath.Text = dirDownload.Path
 
    If CicloDirectory = 2 Then
        FlagSalvataggio = True
    End If
     CicloDirectory = 2
End Sub

Private Sub dirDownload_KeyDown(KeyCode As Integer, Shift As Integer)
Dim ArrayCartella As Variant

KeyDown = True

If KeyCode = 13 Then
   dirDownload.Path = dirDownload.List(dirDownload.ListIndex)
   txtPath.Text = dirDownload.List(dirDownload.ListIndex)
   End If
   
If KeyCode = 46 And Len(Mid(dirDownload.List(dirDownload.ListIndex), InStr(1, dirDownload.List(dirDownload.ListIndex), "\") + 1, 1)) > 0 Then
   Question = MsgBox("Attenzione, si desidera cancellare la seguente directory: " & dirDownload.List(dirDownload.ListIndex), vbYesNo)
   FlagSalvataggio = False
    If Question = 6 Then
        Shell "cmd.exe /c rd /S /Q" & Chr(32) & dirDownload.List(dirDownload.ListIndex), vbHide
        dirDownload.Refresh
    End If
        
End If
End Sub

Private Sub Elimina_Click()
Dim Ret As String
Dim NC As Long

    Ret = String(255, 0)
    NC = GetPrivateProfileString(App.Title, "Estensione", "Default", Ret, 255, App.Path & "\" & "main.ini")
    If NC <> 0 Then Estensionedaleggere = Left$(Ret, NC)
    Buffer = Split(Estensionedaleggere, ",")
    ValoredaToglere = listEstensioni.List(listEstensioni.ListIndex)
    listEstensioni.Clear
    
    For Start = 0 To UBound(Buffer)
    If ValoredaToglere <> Buffer(Start) Then listEstensioni.AddItem (Buffer(Start))
    Next Start
    
    For Start = 0 To listEstensioni.ListCount
    If Start > 0 Then
        If Len(listEstensioni.List(Start)) = 0 Then Exit For
        NOmeEstensioniDascrivere = NOmeEstensioniDascrivere & "," & listEstensioni.List(Start)
    Else
        NOmeEstensioniDascrivere = NOmeEstensioniDascrivere & listEstensioni.List(Start)
    End If
    Next Start
    WritePrivateProfileString App.Title, "Estensione", NOmeEstensioniDascrivere, App.Path & "\" & "main.ini"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    End
End Sub

Private Sub Inserisci_Click()
 Dim NomeEstensiDaScrivere As Variant
 Dim scritturaSulistEstensioni As Boolean

scritturaSulistEstensioni = True
For Start = 0 To listEstensioni.ListCount

If Start > 0 Then
 If txtScritturaEstensioni.Text <> listEstensioni.List(Start) Then
    NOmeEstensioniDascrivere = NOmeEstensioniDascrivere & "," & listEstensioni.List(Start)
     Else
     scritturaSulistEstensioni = False
     End If
 Else
 If txtScritturaEstensioni.Text <> listEstensioni.List(Start) Then
    NOmeEstensioniDascrivere = NOmeEstensioniDascrivere & listEstensioni.List(Start)
    Else
     scritturaSulistEstensioni = False
     End If
 End If
 
Next Start
 
NOmeEstensioniDascrivere = NOmeEstensioniDascrivere & txtScritturaEstensioni.Text
WritePrivateProfileString App.Title, "Estensione", NOmeEstensioniDascrivere, App.Path & "\" & "main.ini"
If scritturaSulistEstensioni = True Then listEstensioni.AddItem txtScritturaEstensioni.Text
End Sub

Private Sub txtPath_Change()
Dim Question As Variant

If Len(txtPath) > 1 Then
    If Asc(Mid(txtPath.Text, Len(txtPath) - 1, 1)) = 13 Then
        If InStr(1, txtPath.Text, "\") > 0 Then
            On Error Resume Next
            dirDownload.Path = txtPath.Text
            If Err.Number = 76 Then
                Question = MsgBox("Desideri creare la seguente cartella " & txtPath.Text & "?", vbYesNo)
                If Question = 6 Then
                    Shell ("cmd.exe /c mkdir " & txtPath.Text), vbHide
                    dirDownload.Path = txtPath.Text
                End If
            End If
            txtPath.Text = dirDownload.Path
            txtPath.Text = ""
        End If
    txtPath.Text = ""
    End If
End If
End Sub
