VERSION 5.00
Begin VB.Form KeyGen 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Twitter Bot - Keygen"
   ClientHeight    =   3150
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   3600
   DrawMode        =   1  'Blackness
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3150
   ScaleWidth      =   3600
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Genera"
      Height          =   495
      Left            =   120
      TabIndex        =   4
      Top             =   2520
      Width           =   3375
   End
   Begin VB.TextBox txtGen 
      Appearance      =   0  'Flat
      Height          =   1125
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   2
      Top             =   1080
      Width           =   3375
   End
   Begin VB.TextBox txtmac 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   3375
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   3480
      Y1              =   2400
      Y2              =   2400
   End
   Begin VB.Label Label2 
      Caption         =   ".:Generato:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   840
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   ".:Seriale Macchina:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1695
   End
End
Attribute VB_Name = "KeyGen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
txtGen.Text = CodicePrivato(txtmac.Text)

End Sub
