VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form FrmSeriale 
   BackColor       =   &H8000000E&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Twitter Bot v1.0 - Modulo di Registrazione "
   ClientHeight    =   5625
   ClientLeft      =   5460
   ClientTop       =   2430
   ClientWidth     =   5715
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmSeriale.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5625
   ScaleWidth      =   5715
   Begin VB.CommandButton cmdDemo 
      Caption         =   "Versione DEMO per 10 MIN"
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
      TabIndex        =   10
      Top             =   4920
      Width           =   1695
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Prima di usufruire del seguente programma accetto la licenza di acquisto."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   3240
      Width           =   5535
   End
   Begin VB.CommandButton cmdWebOpen 
      Caption         =   "Acquista online il Seriale"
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
      Left            =   3960
      TabIndex        =   5
      Top             =   4920
      Width           =   1695
   End
   Begin VB.CommandButton cmdRegistra 
      Caption         =   "Registra il Prodotto "
      Enabled         =   0   'False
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
      Left            =   2040
      TabIndex        =   4
      Top             =   4920
      Width           =   1695
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000A&
      Height          =   1215
      Left            =   120
      TabIndex        =   6
      Top             =   3600
      Width           =   5535
      Begin VB.TextBox txtSeriale 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2160
         TabIndex        =   2
         Top             =   720
         Width           =   3255
      End
      Begin VB.TextBox txtMacchina 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   360
         Width           =   3255
      End
      Begin VB.Label Label2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "SERIALE:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1400
         TabIndex        =   8
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ID MACCHINA:"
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
         Height          =   255
         Left            =   960
         TabIndex        =   7
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Licenza di acquisto:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3015
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5535
      Begin RichTextLib.RichTextBox txtLicenza 
         Height          =   2655
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Width           =   5295
         _ExtentX        =   9340
         _ExtentY        =   4683
         _Version        =   393217
         Enabled         =   -1  'True
         ReadOnly        =   -1  'True
         ScrollBars      =   2
         Appearance      =   0
         TextRTF         =   $"FrmSeriale.frx":08CA
      End
   End
End
Attribute VB_Name = "FrmSeriale"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 
Private Sub cmdDemo_Click()
If Check1.Value = 0 Then
    MsgBox "Attenzione, prima di poter effetuare la corretta registrazione confermare la licenza di acquisto."
    Exit Sub
End If
FrmSeriale.Visible = False
FrmMain.FrmTimerDemo.Enabled = True
FrmMain.Show
FrmMain.lbDemo.Visible = True
End Sub

Private Sub cmdRegistra_Click()
If Check1.Value = 0 Then
    MsgBox "Attenzione, prima di poter effetuare la corretta registrazione confermare la licenza di acquisto."
    Exit Sub
End If
WritePrivateProfileString "twitter", "seriale", txtSeriale.Text, App.Path & "\config.ini"
FrmSeriale.Visible = False
FrmMain.Show
End Sub

Private Sub cmdWebOpen_Click()
ShellExecute Me.hwnd, vbNullString, "http://www.arkosoft.it", vbNullString, "C:\", SW_SHOWNORMAL
End Sub

Private Sub Form_Load()
txtLicenza.LoadFile App.Path & "\licenza.rtf"
End Sub

Private Sub Form_Unload(Cancel As Integer)
End
End Sub

Private Sub txtMacchina_Change()
Dim T As Long
T = 42641234#
txtMacchina = CreaCodicePersonale(Val(T))
End Sub

Private Sub txtSeriale_Change()
If CodicePrivato(txtMacchina.Text) = txtSeriale.Text Then
    cmdRegistra.Enabled = True
End If
End Sub
