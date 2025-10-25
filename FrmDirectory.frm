VERSION 5.00
Begin VB.Form FrmDirectory 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SpiderZone SETUP "
   ClientHeight    =   5625
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8625
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "FrmDirectory"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5625
   ScaleWidth      =   8625
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame FrmModuli 
      Caption         =   "SETUP:"
      Height          =   4935
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   2055
      Begin VB.ListBox lstModuli 
         Appearance      =   0  'Flat
         Height          =   4515
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   1815
      End
   End
   Begin VB.CommandButton cmdAnulla 
      Caption         =   "Annulla"
      Height          =   375
      Left            =   7080
      TabIndex        =   3
      Top             =   5160
      Width           =   1455
   End
   Begin VB.CommandButton cmdSalva 
      Caption         =   "Salva"
      Height          =   375
      Left            =   5400
      TabIndex        =   2
      Top             =   5160
      Width           =   1455
   End
   Begin VB.Frame FrmEstensioni 
      Caption         =   "Estensioni:"
      Height          =   4935
      Left            =   2280
      TabIndex        =   8
      Top             =   120
      Visible         =   0   'False
      Width           =   6255
      Begin VB.ListBox listEstensioni 
         Appearance      =   0  'Flat
         Height          =   3735
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   6015
      End
      Begin VB.TextBox txtScritturaEstensioni 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   120
         TabIndex        =   11
         Top             =   3960
         Width           =   6015
      End
      Begin VB.CommandButton Inserisci 
         Caption         =   "Inserisci"
         Height          =   375
         Left            =   3960
         TabIndex        =   10
         Top             =   4440
         Width           =   975
      End
      Begin VB.CommandButton Elimina 
         Caption         =   "Elimina"
         Height          =   375
         Left            =   5160
         TabIndex        =   9
         Top             =   4440
         Width           =   975
      End
   End
   Begin VB.Frame FrmDirectory 
      Caption         =   "Directory:"
      BeginProperty Font 
         Name            =   "Terminal"
         Size            =   6
         Charset         =   255
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4935
      Left            =   2280
      TabIndex        =   0
      Top             =   120
      Visible         =   0   'False
      Width           =   6255
      Begin VB.TextBox txtPath 
         Height          =   285
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   4
         Top             =   4560
         Width           =   6015
      End
      Begin VB.DriveListBox Drive1 
         Height          =   315
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   6015
      End
      Begin VB.DirListBox dirDownload 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   3915
         Left            =   120
         TabIndex        =   1
         Top             =   600
         Width           =   6015
      End
   End
End
Attribute VB_Name = "FrmDirectory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 
 
Dim FlagSalvataggio As Boolean
Dim CicloDirectory As Long




Private Sub cmdAnulla_Click()
Dim Question As Long
 
If FlagSalvataggio = True Then
        Question = MsgBox("Attenzione, la directory corrente è stata modificata si desidera salvarla ?", vbYesNo)
        If Question = 6 Then
            WritePrivateProfileString App.Title, "Directory", dirDownload.Path, App.Path & "\" & "main.ini"
        End If
        
 End If
  Unload Me
  
  
End Sub

Private Sub cmdSalva_Click()

    FlagSalvataggio = False
    WritePrivateProfileString App.Title, "Directory", dirDownload.Path, App.Path & "\" & "main.ini"
    FrmPrincipale.txtCartella = dirDownload.Path
    FrmPrincipale.FileList.ColumnHeaders.Clear
    FrmPrincipale.FileList.ListItems.Clear
    FrmPrincipale.GetColumns FrmPrincipale.FileList
    FrmPrincipale.GetFiles dirDownload.Path, FrmPrincipale.FileList, FrmPrincipale.FileScaricati
    Unload Me
  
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

Private Sub Drive1_Change()
On Error Resume Next
dirDownload.Path = Drive1.Drive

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

Private Sub Form_Load()
 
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

End Sub

  
Private Sub Form_Unload(Cancel As Integer)
Dim Question As Long
 
If FlagSalvataggio = True Then
        Question = MsgBox("Attenzione, la directory corrente è stata modificata si desidera salvarla ?", vbYesNo)
        If Question = 6 Then
            WritePrivateProfileString App.Title, "Directory", dirDownload.Path, App.Path & "\" & "main.ini"
        End If
 End If
  Unload Me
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

Private Sub lstModuli_Click()
If lstModuli.Selected(0) = True Then
    FrmDirectory.Visible = True
    FrmEstensioni.Visible = False
    End If
If lstModuli.Selected(1) = True Then
    FrmDirectory.Visible = False
    FrmEstensioni.Visible = True
    End If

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

