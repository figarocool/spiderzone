VERSION 5.00
Begin VB.Form FrmLogo 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "FrmLogo"
   ClientHeight    =   2850
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5400
   LinkTopic       =   "Form1"
   ScaleHeight     =   2850
   ScaleWidth      =   5400
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      ForeColor       =   &H80000008&
      Height          =   2655
      Left            =   120
      Picture         =   "FrmLogo.frx":0000
      ScaleHeight     =   2625
      ScaleWidth      =   5265
      TabIndex        =   0
      Top             =   120
      Width           =   5295
      Begin VB.Timer FrmLogoTimer 
         Interval        =   1000
         Left            =   4560
         Top             =   2040
      End
   End
End
Attribute VB_Name = "FrmLogo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
FrmLogo.Show 1
End Sub

Private Sub FrmLogoTimer_Timer()
FrmLogo.Visible = False
End Sub
