VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{48E59290-9880-11CF-9754-00AA00C00908}#1.0#0"; "MSINET.OCX"
Begin VB.Form FrmSplash 
   BackColor       =   &H8000000E&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   3150
   ClientLeft      =   4065
   ClientTop       =   2655
   ClientWidth     =   6480
   Icon            =   "FrmSplash.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3150
   ScaleWidth      =   6480
   ShowInTaskbar   =   0   'False
   Begin InetCtlsObjects.Inet update 
      Left            =   960
      Top             =   3240
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin VB.Timer timerSplash 
      Interval        =   1
      Left            =   360
      Top             =   3240
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   3135
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   6255
      Begin MSComctlLib.ProgressBar pgBar 
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   2640
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   1
         Appearance      =   0
         Min             =   1e-4
         Scrolling       =   1
      End
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   2295
         Left            =   120
         Picture         =   "FrmSplash.frx":000C
         ScaleHeight     =   2295
         ScaleWidth      =   6015
         TabIndex        =   1
         Top             =   240
         Width           =   6015
      End
   End
End
Attribute VB_Name = "FrmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
pgBar.Min = 0
pgBar.Max = 100
End Sub

Private Sub timerSplash_Timer()
'If App.PrevInstance Then End
If pgBar.Value <= 99 Then
   pgBar.Value = pgBar.Value + 1
   FrmSplash.Show
Else
    'Call AntiDebugMode
   ' GlobalSize = 82030
   ' Open App.Path & "\" & App.EXEName & ".exe" For Input As #1
    'If LOF(1) <> GlobalSize Then End
    'Close #1
    FrmSplash.Visible = False
    timerSplash.Enabled = False
    Dim T As Long
    Dim N As String
    Dim SerialeMacchina, SerialeGenerator As String
    Dim Ret As String, NC As Long
    T = 42641234#
    N = CreaCodicePersonale(Val(T))
    Ret = String(255, 0)
    NC = GetPrivateProfileString("twitter", "idmacchina", "Default", Ret, 255, App.Path & "\config.ini")
    If NC <> 0 Then Ret = Left$(Ret, NC)
    SerialeMacchina = Ret
    Ret = String(255, 0)
    NC = GetPrivateProfileString("twitter", "seriale", "Default", Ret, 255, App.Path & "\config.ini")
    If NC <> 0 Then Ret = Left$(Ret, NC)
    SerialeGenerato = Ret
    If Not SerialeMacchina <> N Then
        If SerialeGenerato <> CodicePrivato(N) Then
            FrmMain.Visible = False
            FrmSeriale.txtMacchina.Text = N
            FrmSeriale.Show
            FrmMain.Visible = False
        Else
            FrmMain.Show
            'Call Software_update(Me, update, "twitterbot-update.txt", Mid(App.Comments, InStr(1, App.Comments, " ") + 1, Len(App.Comments)))
        End If
    Else
        WritePrivateProfileString "twitter", "idmacchina", N, App.Path & "\config.ini"
        FrmMain.Visible = False
        FrmSeriale.txtMacchina.Text = N
        FrmSeriale.Show
        FrmMain.Visible = False
        
    End If
End If
End Sub
