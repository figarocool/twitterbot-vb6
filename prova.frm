VERSION 5.00
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.Form FrmMain 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "twitter Bot v1.0 - by Arkosoft - www.Arkosoft.it"
   ClientHeight    =   5745
   ClientLeft      =   3885
   ClientTop       =   2655
   ClientWidth     =   7980
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "prova.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   Picture         =   "prova.frx":08CA
   ScaleHeight     =   5745
   ScaleWidth      =   7980
   Visible         =   0   'False
   Begin VB.Timer FrmTimerDemo 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   1440
      Top             =   6000
   End
   Begin VB.PictureBox IconInTray 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   480
      Left            =   840
      Picture         =   "prova.frx":182D
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   23
      Top             =   6000
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Timer TimerScrivi 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   6360
      Top             =   4680
   End
   Begin MSWinsockLib.Winsock objregistrati 
      Left            =   6840
      Top             =   4680
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin MSWinsockLib.Winsock ObjContenuti 
      Left            =   7320
      Top             =   4680
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
      RemotePort      =   80
   End
   Begin VB.CommandButton CmdStop 
      Caption         =   ".:: Stop to bot.."
      Height          =   495
      Left            =   5640
      TabIndex        =   6
      Top             =   960
      Width           =   2295
   End
   Begin MSWinsockLib.Winsock ObjAmici 
      Left            =   3840
      Top             =   2760
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin VB.Timer TimerAmici 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   3360
      Top             =   2760
   End
   Begin MSWinsockLib.Winsock ObjLogin 
      Left            =   240
      Top             =   1560
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin VB.CommandButton cmdStart 
      Caption         =   ".:: Start to bot.."
      Height          =   495
      Left            =   3120
      TabIndex        =   5
      Top             =   960
      Width           =   2295
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cerca e pubblica per il seguente argomento:"
      ForeColor       =   &H00808080&
      Height          =   735
      Left            =   3000
      TabIndex        =   13
      Top             =   120
      Width           =   4935
      Begin VB.TextBox txtCerca 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   285
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   4695
      End
   End
   Begin VB.Frame FrmOperazione 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Statistiche:"
      ForeColor       =   &H00808080&
      Height          =   3135
      Left            =   120
      TabIndex        =   12
      Top             =   2160
      Width           =   2775
      Begin VB.Label labelFrasi 
         BackColor       =   &H00FFFFFF&
         Caption         =   "0 Frasi"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   2640
         Width           =   1455
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Frasi Inviate:"
         ForeColor       =   &H00808080&
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   2280
         Width           =   975
      End
      Begin VB.Label labelAmici 
         BackColor       =   &H00FFFFFF&
         Caption         =   "0 Amici"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   1920
         Width           =   1455
      End
      Begin VB.Label Label12 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Totale Amici:"
         ForeColor       =   &H00808080&
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   1560
         Width           =   975
      End
      Begin VB.Label Label11 
         BackColor       =   &H00FFFFFF&
         Caption         =   "0 Giorni"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label10 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Giorni:"
         ForeColor       =   &H00808080&
         Height          =   255
         Left            =   120
         TabIndex        =   16
         Top             =   890
         Width           =   615
      End
      Begin VB.Label lbTimer 
         BackColor       =   &H00FFFFFF&
         Caption         =   "00:00:0"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   480
         Width           =   975
      End
      Begin VB.Label Label8 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Ore - Min - Millisecondi:"
         ForeColor       =   &H00808080&
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.CommandButton cmdConnetti 
      Caption         =   "Connetti"
      Height          =   495
      Left            =   240
      TabIndex        =   3
      Top             =   1560
      Width           =   2535
   End
   Begin VB.TextBox txtPassword 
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
      ForeColor       =   &H8000000D&
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   240
      PasswordChar    =   "*"
      TabIndex        =   2
      Text            =   "qazEDC741963"
      Top             =   1200
      Width           =   2535
   End
   Begin VB.Frame FrmLogin 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Login:"
      ForeColor       =   &H00808080&
      Height          =   2055
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   2775
      Begin VB.TextBox txtUsername 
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
         ForeColor       =   &H8000000D&
         Height          =   285
         Left            =   120
         TabIndex        =   1
         Text            =   "sanpancrazio"
         Top             =   480
         Width           =   2535
      End
      Begin VB.Label Label4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "password:"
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
         Left            =   120
         TabIndex        =   9
         Top             =   840
         Width           =   975
      End
      Begin VB.Label Label3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "username:"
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
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.Frame FrmAmici 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Lista Amici:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   3735
      Left            =   3000
      TabIndex        =   0
      Top             =   1560
      Width           =   4935
      Begin MSWinsockLib.Winsock InserAmico 
         Left            =   360
         Top             =   2160
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
      End
      Begin MSWinsockLib.Winsock AddAmici 
         Left            =   840
         Top             =   1680
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
      End
      Begin MSWinsockLib.Winsock ObjListaHome 
         Left            =   360
         Top             =   1680
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
      End
      Begin VB.ListBox lstAmici 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   3150
         Left            =   120
         TabIndex        =   10
         Top             =   480
         Width           =   4695
      End
      Begin VB.Label lbDemo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "TIMER DEMO IN MINUTI:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   2520
         TabIndex        =   25
         Top             =   0
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.Label Label5 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Presenti:"
         ForeColor       =   &H00808080&
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.Label Label6 
      BackColor       =   &H00FF8080&
      Caption         =   " www.arkosoft.it"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   6240
      TabIndex        =   24
      Top             =   5400
      Width           =   1695
   End
   Begin VB.Image icnRef 
      Height          =   480
      Index           =   0
      Left            =   120
      Picture         =   "prova.frx":20F7
      Top             =   6000
      Width           =   480
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FF8080&
      Caption         =   "Ideato da Emanuele Rosato - Realizzazione a cura di Arkosoft - www.arkosoft.it"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   120
      TabIndex        =   22
      Top             =   5400
      Width           =   7815
   End
End
Attribute VB_Name = "FrmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 
 Dim Caricamento  As Boolean
 Dim CicloTry As Integer
 Dim BufferSitoRegistrati As String
 Dim BufferSitoWiki As Variant
 Dim Scrittura As String
 '###############################################
 ' inizio dichiarazione variabili ottimizzate
 ' per add degli amici
 '###############################################
 Dim BufferSitoLogin As String
 Dim BufferSitoAmici As String
 Dim BufferSitoHome As String
 Dim BufferSitoAddamico As String
 Dim BufferSitoInsert As String

 
 Dim LinkAmico As String
 Dim IdInsert As String
 Dim SessionKey As String
 
 
 
 
 '######################
 '# Timer
 '######################
Dim Secondi As Integer
Dim Minuti As Integer
Dim Ora As Integer
Dim Giorni As Integer

'##################################
' variabili per wikipedia
'#################################
Dim GlobalLinkWiki As String
Dim PrimaVoltaWiki As Boolean
Dim LinkWiki As Variant
Dim TestoGlobaleWiki As String
Dim CountFrasi As Long
Dim TotaleFrase As String
Dim countlink As Long

'###############
'# TIMER
'###############
Dim MillisecondiScrivi As Long
Dim INtervalTime As Long
 
Dim GlobalDemo As Long
Dim GlobalMin As Long
Dim CalcGlobalMin As Long

 
Private Sub cmConetti_Click()

End Sub

Private Sub AddAmici_Connect()
On Error Resume Next
If AddAmici.RemoteHost = "twitter.com" Then
With AddAmici
    .SendData "GET " & LinkAmico & " HTTP/1.0" & vbCrLf
    .SendData "Accept: */*" & vbCrLf
    .SendData "Content-Type: application/x-www-form-urlencoded" & vbCrLf
    .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
    .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
    .SendData "Cookie:" & SessionKey & vbCrLf
    .SendData "Host: " & "twitter.com" & vbCrLf
    .SendData "Content-Length: " & Len(Modulo) & vbCrLf & vbCrLf
    .SendData Modulo & vbCrLf
    .SendData Chr(32) & vbCrLf
    .SendData vbCrLf
End With
End If

End Sub

 

Private Sub AddAmici_DataArrival(ByVal bytesTotal As Long)
 On Error Resume Next
 Dim bufferpachettoAddamico As String
 
    With AddAmici
     .GetData bufferpachettoAddamico, vbSring
     If InStr(1, bufferpachettoAddamico, "BIG-IP") > 0 Then
        .Close
        Exit Sub
    End If
    
    BufferSitoAddamico = BufferSitoAddamico & bufferpachettoAddamico
    X = Val(InStr(1, BufferSitoAddamico, "Content-Length:"))
    Y = Val(InStr(X, BufferSitoAddamico, Chr(10)))
    If Len(BufferSitoAddamico) >= Val(Mid(BufferSitoAddamico, X + 16, Y - X)) Then
              
                If InserAmico.State = 0 Then
                    IdInsert = AddPage(BufferSitoAddamico)
                    InserAmico.Connect "twitter.com", 80
                End If
               BufferSitoAddamico = ""
               LinkAmico = ""
               .Close
      End If
   End With

 

End Sub

Private Sub cmdBotton_Click()
Scrittura = txtScrittura.Text
objregistrati.Close
objregistrati.Connect "twitter.com", 80

End Sub

 
Private Sub cmdConnetti_Click()

If cmdConnetti.Caption = "Disconetti" Then
    ObjLogin.Close
    SessionKey = ""
    cmdConnetti.Caption = "Connetti"
    txtUsername.Enabled = True
    txtPassword.Enabled = True
    TimerAmici.Enabled = False
    Secondi = 0
    Minuti = 0
    Ora = 0
    cmdStart.Enabled = True
Else
    ObjLogin.Close
    ObjLogin.Connect "twitter.com", 80
 End If
End Sub

Private Sub cmdStart_Click()
If cmdConnetti.Caption = "Connetti" Then
    MsgBox "Attenzione prima di avviare il Robot bisogna connettersi !!"
Else
    If Len(txtCerca.Text) > 0 Then
        BufferSitoWiki = ""
        txtCerca.Enabled = False
        TimerAmici.Enabled = True
        TimerScrivi.Enabled = True
        PrimaVoltaWiki = True
        primavolta = True
        cmdStart.Enabled = False
        Else
        MsgBox "Attenzione prima di effettuare una ricerca, scrivere un argomento!"
    End If
End If

End Sub

Private Sub CmdStop_Click()
    TimerAmici.Enabled = False
    TimerScrivi.Enabled = False
    Secondi = 0
    Minuti = 0
    Ora = 0
    cmdStart.Enabled = True
    ObjContenuti.Close
    objregistrati.Close
    MillisecondiScrivi = 0
    BufferSitoWiki = ""
    TestoGlobaleWiki = ""
    Scrittura = ""
    ObjAmici.Close
    ObjListaHome.Close
    AddAmici.Close
    InserAmico.Close
    INtervalTime = 0
    BufferSitoLogin = ""
    BufferSitoAmici = ""
    BufferSitoHome = ""
    BufferSitoAddamico = ""
    BufferSitoInsert = ""
    txtCerca.Enabled = True
    lbTimer.Caption = "00:00:0"
    CountFrasi = 0
    Label11.Caption = "0 Giorni"
    labelAmici.Caption = "0 Amici"
    labelFrasi.Caption = "0 Frasi"
    lstAmici.Clear
  
End Sub







 

 
 





 



Private Sub Command4_Click()

End Sub

 





 

 









Private Sub Command1_Click()
MsgBox lstAmici.Text
End Sub

Private Sub Form_Load()
Dim VirtualB As String


'Open App.Path & "\" & App.EXEName & ".exe" For Binary Access Read As #1
'    VirtualB = Space(1000)
'    Get #1, 1, VirtualB
'Close #1

'If InStr(1, VirtualB, ".001") = 0 Then End
'If InStr(1, VirtualB, ".002") = 0 Then End
'If InStr(1, VirtualB, ".003") = 0 Then End
'If InStr(1, VirtualB, ".004") = 0 Then End
VirtualB = ""
FrmSplash.Show
Caricamento = True
IconInTray.Picture = icnRef(nIco).Picture
Iconizza IconInTray, "Twitter Bot v1.0"

End Sub

 

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Label6.BackColor = &HFF8080
End Sub

Private Sub Form_Resize()

 

If Caricamento = False Then
    If FrmMain.Visible = True And CicloTry = 2 Then
        FrmMain.Visible = False
        CicloTry = 0
    Else
        CicloTry = CicloTry + 1
    End If
Else
    Caricamento = False
    CicloTry = 2
End If


End Sub

Private Sub Form_Unload(Cancel As Integer)
End
End Sub

Private Sub FrmTimerDemo_Timer()

 

If GlobalDemo = "10000" Then
    End
Else
    GlobalDemo = GlobalDemo + 1
End If

If CalcGlobalMin = "1000" Then
    GlobalMin = GlobalMin + 1
    CalcGlobalMin = 0
Else
    CalcGlobalMin = CalcGlobalMin + 1
End If


FrmMain.lbDemo.Caption = "TIMER DEMO IN MINUTI: " & GlobalMin
 
End Sub

Private Sub IconInTray_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim Msg As Long
    Msg = (X And &HFF) * &H100

    Select Case Msg

    Case 0 'mouse moves
    Case &HC00 'left mouse button down
        'in alcuni sistemi mi da &HF00, non ho mai capito perché...
        ' ma per il click sx o dx si usa un altro metodo...
    Case &H1E00 'left mouse button up
    Case &H2D00 'left mouse button double click
    
    If FrmSeriale.Visible = False Then FrmMain.Show
    Const SW_SHOWNORMAL = 1
    ShowWindow Me.hwnd, SW_SHOWNORMAL
    Case &H3C00 'right mouse button down
         'show the popoup menu
         
    Case &H4B00 'right mouse button up
    Case &H5A00 'right mouse button double click
         
    Case Else
    End Select

End Sub

 


 

Private Sub InserAmico_Connect()
If InserAmico.RemoteHost = "twitter.com" Then
With InserAmico

    .SendData "GET " & IdInsert & " HTTP/1.1" & vbCrLf
    .SendData "Accept: */*" & vbCrLf
    .SendData "Content-Type: application/x-www-form-urlencoded" & vbCrLf
    .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
    .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
    .SendData "Referer: http://twitter.com/newnick " & vbCrLf
    .SendData "Cookie:" & SessionKey & vbCrLf
    .SendData "Host: " & "twitter.com" & vbCrLf
    .SendData "Content-Length: " & Len(Modulo) & vbCrLf & vbCrLf
    .SendData Modulo & vbCrLf
    .SendData Chr(32) & vbCrLf
    .SendData vbCrLf
End With
End If
End Sub

 

Private Sub InserAmico_DataArrival(ByVal bytesTotal As Long)
On Error Resume Next
Dim bufferpachettoInsert As String
 
    With InserAmico
     .GetData bufferpachettoInsert, vbSring
     If InStr(1, bufferpachettoInsert, "BIG-IP") > 0 Then
        .Close
        Exit Sub
    End If
    
    
    BufferSitoInsert = BufferSitoInsert & bufferpachettoInsert
    X = Val(InStr(1, BufferSitoInsert, "Content-Length:"))
    Y = Val(InStr(X, BufferSitoInsert, Chr(10)))
    If Len(BufferSitoInsert) >= Val(Mid(BufferSitoInsert, X + 16, Y - X)) Then
                IdInsert = ""
                BufferSitoInsert = ""
                .Close
      End If
   End With

End Sub

 

 

 

Private Sub Label6_Click()
ShellExecute Me.hwnd, vbNullString, "http://www.arkosoft.it", vbNullString, "C:\", SW_SHOWNORMAL
End Sub

Private Sub Label6_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Label6.BackColor = &HFF&

 

End Sub

Private Sub lstAmici_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Label6.BackColor = &HFF8080
End Sub

Private Sub ObjAmici_Connect()
On Error Resume Next
If ObjAmici.RemoteHost = "twitter.com" Then
With ObjAmici
    .SendData "POST /home HTTP/1.1" & vbCrLf
    .SendData "Accept: */*" & vbCrLf
    .SendData "Content-Type: application/x-www-form-urlencoded" & vbCrLf
    .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
    .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
    .SendData "Cookie:" & SessionKey & vbCrLf
    .SendData "Host: " & "twitter.com" & vbCrLf
    .SendData "Content-Length: " & Len(Modulo) & vbCrLf & vbCrLf
    .SendData Modulo & vbCrLf
    .SendData Chr(32) & vbCrLf
    .SendData vbCrLf
End With
End If
End Sub

 

Private Sub ObjAmici_DataArrival(ByVal bytesTotal As Long)
On Error Resume Next
Dim bufferpachettoAmici As String
 
    With ObjAmici
    .GetData bufferpachettoAmici, vbSring
    If InStr(1, bufferpachettoAmici, "BIG-IP") > 0 Then
        .Close
        Exit Sub
    End If
    
    BufferSitoAmici = BufferSitoAmici & bufferpachettoAmici
    X = Val(InStr(1, BufferSitoAmici, "Content-Length:"))
    Y = Val(InStr(X, BufferSitoAmici, Chr(10)))
     
      If Len(BufferSitoAmici) >= Val(Mid(BufferSitoAmici, X + 16, Y - X)) Then
               If ObjListaHome.State = 0 Then
                    Call ListaAmici(BufferSitoAmici, lstAmici, labelAmici)
                    BufferSitoAmici = ""
                    ObjListaHome.Connect "twitter.com", 80
                End If
               .Close
      End If
   End With
   
   
End Sub

Private Sub ObjContenuti_Connect()
On Error Resume Next
With ObjContenuti
          
         If PrimaVoltaWiki = True Then
            RicercaTesto = CharOne(Replace(txtCerca.Text, Chr(32), "_"))
            PrimaVoltaWiki = False
            .SendData "GET /wiki/" & RicercaTesto & " HTTP/1.0" & vbCrLf
        
        Else
           
              countlink = countlink + 1

            NewLink = Split(LinkWiki, "[generationLinkbot]")
            If countlink > UBound(NewLink) Then
                countlink = 0
            End If
            RicercaTesto = NewLink(countlink)
            .SendData "GET " & RicercaTesto & " HTTP/1.0" & vbCrLf
      
         End If
        .SendData "Accept: */*" & vbCrLf
        .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
        .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
        .SendData "Host: " & "it.wikipedia.org" & vbCrLf
        .SendData vbCrLf
End With

End Sub

 



Private Sub ObjContenuti_DataArrival(ByVal bytesTotal As Long)
On Error Resume Next
Dim bufferpachettoWiki As String
Dim BufferDinamico As String
Dim X As Integer
Dim Y As Integer


With ObjContenuti
        .GetData bufferpachettoWiki, vbSring
        If InStr(1, bufferpachettoWiki, "Bad Request") Then
            .Close
            Exit Sub
        End If
        
        BufferSitoWiki = BufferSitoWiki & bufferpachettoWiki
        X = Val(InStr(1, BufferSitoWiki, "Content-Length:"))
        Y = Val(InStr(X, BufferSitoWiki, "Content-Type:"))
        
        If Len(BufferSitoWiki) >= Val(Mid(BufferSitoWiki, X + 16, Y - X)) Then
            BufferDinamico = Mid(BufferSitoWiki, InStr(1, BufferSitoWiki, "Connection: keep-alive") + 22, Len(BufferSitoWiki))
            If Len(LinkWiki) = 0 Then
                LinkWiki = EstraiLinkWiki(BufferSitoWiki)
            Else
                LinkWiki = LinkWiki & "[generationLinkbot]" & EstraiLinkWiki(BufferSitoWiki)
            End If
            
            If Len(TestoGlobaleWiki) < "100000" Then
               
                TestoGlobaleWiki = TestoGlobaleWiki & BufferDinamico
                BufferDinamico = ""
            Else
            
                TestoGlobaleWiki = ""
                TestoGlobaleWiki = BufferDinamico
                T = ""
            End If
            
            Dim Count As Long
            Count = 0
            Do
            Count = Count + 1
            Randomize
            rd = Int(Len(TestoGlobaleWiki) * Rnd())
            If rd = 0 Then rd = 1
            BufferDinamico = Mid(removetag(TestoGlobaleWiki), rd, Len(TestoGlobaleWiki))
            TotaleFrase = Replace(NoLanguage(EstraiFrase(BufferDinamico), "italia"), "http:", "")
            TotaleFrase = Replace(TotaleFrase, "wikipedia", "")
            TotaleFrase = Replace(TotaleFrase, "wiki", "")
            TotaleFrase = Replace(TotaleFrase, "wikipediano", "")
            TotaleFrase = Replace(TotaleFrase, "[modifica]", "")
            If Count = 200 Then
                Exit Do
                TotaleFrase = Int(Len(TestoGlobaleWiki) * Rnd()) & Int(Len(TestoGlobaleWiki) * Rnd()) & Int(Len(TestoGlobaleWiki) * Rnd())
            End If
            Loop Until Len(TotaleFrase) > 0
            BufferSitoWiki = ""
            If objregistrati.State = 0 Then
                objregistrati.Connect "twitter.com", 80
            End If
            If objregistrati.State = 8 Or objregistrati.State = 9 Then
                objregistrati.Close
            End If
            .Close
            BufferDinamico = ""
      End If
      
End With
   
End Sub

Private Sub ObjListaHome_Connect()
On Error Resume Next
If ObjListaHome.RemoteHost = "twitter.com" Then
With ObjListaHome
    .SendData "POST /public_timeline HTTP/1.1" & vbCrLf
    .SendData "Accept: */*" & vbCrLf
    .SendData "Content-Type: application/x-www-form-urlencoded" & vbCrLf
    .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
    .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
    .SendData "Cookie:" & SessionKey & vbCrLf
    .SendData "Host: " & "twitter.com" & vbCrLf
    .SendData "Content-Length: " & Len(Modulo) & vbCrLf & vbCrLf
    .SendData Modulo & vbCrLf
    .SendData Chr(32) & vbCrLf
    .SendData vbCrLf
End With
End If
End Sub

 

 

Private Sub ObjListaHome_DataArrival(ByVal bytesTotal As Long)
On Error Resume Next
Dim bufferpachettoHome As String
    
    With ObjListaHome
    .GetData bufferpachettoHome, vbSring
     If InStr(1, bufferpachettoHome, "BIG-IP") > 0 Then
        .Close
        Exit Sub
    End If
    BufferSitoHome = BufferSitoHome & bufferpachettoHome
    X = Val(InStr(1, BufferSitoHome, "Content-Length:"))
    Y = Val(InStr(X, BufferSitoHome, Chr(10)))
    
    If Len(BufferSitoHome) >= Val(Mid(BufferSitoHome, X + 16, Y - X)) Then
               
                If AddAmici.State = 0 Then
                    LinkNewAdd = HomeAmici(BufferSitoHome, lstAmici)
                    RealLink = Split(Replace(LinkNewAdd, "http://", ""), "/")
                    LinkAmico = "/" & RealLink(UBound(RealLink))
                    AddAmici.Connect "twitter.com", 80
                End If
               BufferSitoHome = ""
               .Close
      End If
   End With
End Sub

Private Sub ObjLogin_Connect()

If ObjLogin.RemoteHost = "twitter.com" Then

With ObjLogin
     Modulo = "username_or_email=" & txtUsername.Text & "&password=" & txtPassword.Text
    .SendData "POST /sessions HTTP/1.1" & vbCrLf
    .SendData "Accept: */*" & vbCrLf
    .SendData "Content-Type: application/x-www-form-urlencoded" & vbCrLf
    .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
    .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
    .SendData "Host: " & "twitter.com" & vbCrLf
    .SendData "Content-Length: " & Len(Modulo) & vbCrLf & vbCrLf
    .SendData Modulo & vbCrLf
    .SendData Chr(32) & vbCrLf
    .SendData vbCrLf
End With


End If

End Sub


Private Sub ObjLogin_DataArrival(ByVal bytesTotal As Long)
 Dim bufferpachettologin As String
 
    With ObjLogin
    .GetData bufferpachettologin, vbSring
    BufferSitoLogin = BufferSitoLogin & bufferpachettologin
    X = Val(InStr(1, BufferSitoLogin, "Content-Length:"))
    Y = Val(InStr(X, BufferSitoLogin, Chr(10)))
   
      If Len(BufferSitoLogin) >= Val(Mid(BufferSitoLogin, X + 16, Y - X)) Then
      
                If InStr(1, BufferSitoLogin, "Wrong Username/Email") > 0 Then
                    MsgBox "Attenzione Username e/o Password Errata!"
                        
                Else
                    FindCookie = InStr(1, BufferSitoLogin, "Set-Cookie:") + 11
                    FindFine = InStr(FindCookie, BufferSitoLogin, "domain=")
                    SessionKey = Mid(BufferSitoLogin, FindCookie, FindFine - FindCookie - 2) & " "
                    
                    txtUsername.Enabled = False
                    txtPassword.Enabled = False
                     
                    cmdConnetti.Caption = "Disconetti"
                End If
                
                .Close
                 BufferSitoLogin = ""
      End If
   End With
End Sub

Private Sub ObjRegistrati_Connect()
On Error Resume Next
If objregistrati.RemoteHost = "twitter.com" Then
Dim Scrittura As String
With objregistrati
     
     
     Modulo = "status=" & TotaleFrase & "&commit=Update"
    .SendData "POST /status/update HTTP/1.1" & vbCrLf
    .SendData "Accept: */*" & vbCrLf
    .SendData "Content-Type: application/x-www-form-urlencoded" & vbCrLf
    .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
    .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
    .SendData "Cookie:" & SessionKey & vbCrLf
    .SendData "Host: " & "twitter.com" & vbCrLf
    .SendData "Content-Length: " & Len(Modulo) & vbCrLf & vbCrLf
    .SendData Modulo & vbCrLf
    .SendData Chr(32) & vbCrLf
    .SendData vbCrLf
End With
End If

End Sub

 

Private Sub ObjRegistrati_DataArrival(ByVal bytesTotal As Long)
On Error Resume Next
Dim bufferpachettoRG As String

With objregistrati
        .GetData bufferpachettoRG, vbSring
End With
CountFrasi = CountFrasi + 1
 labelFrasi = CountFrasi & " Frasi"
 objregistrati.Close
End Sub


 

Private Sub TimerAmici_Timer()


Dim StpMinuti As String
Secondi = Secondi + 1

INtervalTime = INtervalTime + 1

If INtervalTime >= 2000 Then
    INtervalTime = 0
    ObjAmici.Close
    ObjListaHome.Close
    AddAmici.Close
    InserAmico.Close
    BufferSitoLogin = ""
    BufferSitoAmici = ""
    BufferSitoAddamico = ""
    BufferSitoInsert = ""
End If
    
    
If Secondi = 1000 Then
    Minuti = Minuti + 1
    Secondi = 0
End If



If Minuti >= 60 Then
    Minuti = 0
    Secondi = 0
    Ora = Ora + 1
End If

If Ore >= 24 Then
    Giorni = Giorni + 1
    Giorni = Giorni & " Giorni"
End If


If Minuti < 10 Then
    StpMinuti = "0" & Minuti
Else
    StpMinuti = Minuti
End If

If Ora < 10 Then
    StpOra = "0" & Ora
Else
    StpOra = Ora
End If

 

lbTimer = StpOra & ":" & StpMinuti & ":" & Right(Secondi, 1)

If Len(SessionKey) > 0 Then
    If ObjAmici.State = 0 Then
        ObjAmici.Close
        ObjAmici.Connect "twitter.com", 80
    End If
    If ObjAmici.State = 8 Or ObjAmici.State = 9 Then
        ObjAmici.Close
    End If
    If ObjListaHome.State = 8 Or ObjListaHome.State = 9 Then
        ObjListaHome.Close
    End If
    If InserAmico.State = 8 Or InserAmico.State = 9 Then
        InserAmico.Close
    End If
End If


End Sub

Private Sub TimerScrivi_Timer()
MillisecondiScrivi = MillisecondiScrivi + 1

If Len(SessionKey) > 0 Then
    If ObjContenuti.State = 0 Then
        ObjContenuti.Connect "it.wikipedia.org", 80
    End If
      If ObjContenuti.State = 8 Or ObjContenuti.State = 9 Then
        ObjContenuti.Close
    End If
End If
                        
If MillisecondiScrivi = 2000 Then
    MillisecondiScrivi = 0
    ObjContenuti.Close
    objregistrati.Close
    GlobalLinkWiki = ""
    TestoGlobaleWiki = ""
    TotaleFrase = ""
    BufferSitoWiki = ""
End If

End Sub

