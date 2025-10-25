Attribute VB_Name = "Ico"
Option Explicit

Private Type NOTIFYICONDATA
    cbSize As Long
    hwnd As Long
    uID As Long
    uFlags As Long
    uCallbackMessage As Long
    hIcon As Long
    szTip As String * 64
End Type

Private Const NIM_ADD = &H0
Private Const NIM_MODIFY = &H1
Private Const NIM_DELETE = &H2
Private Const NIF_MESSAGE = &H1
Private Const NIF_ICON = &H2
Private Const NIF_TIP = &H4
Private Const WM_MOUSEMOVE = &H200

Private Const WM_LBUTTONDBLCLK = &H203
Private Const WM_LBUTTONDOWN = &H201
Private Const WM_RBUTTONUP = &H205
Private Const WM_MBUTTONDBLCLK = &H209

Private Declare Function Shell_NotifyIcon Lib "shell32" Alias "Shell_NotifyIconA" (ByVal dwMessage As Long, pnid As NOTIFYICONDATA) As Boolean
Dim NI As NOTIFYICONDATA

Private FromIcon As Boolean

Private nIco As Integer


Sub Iconizza(A As PictureBox, Ms As String)

    'imposta la lunghezza per questa struttura di dati
    NI.cbSize = Len(NI)
    
    'imposta l'handle del controllo che dovrà
    '  ricevere i messagggi (la picture con l'icona)
    NI.hwnd = A.hwnd
    
    'imposta l'ID per la struttura dei dati
    '  il +1 serve a far si che l'ID sia univoco
    NI.uID = 0
    NI.uID = NI.uID + 1
    
    'flags per la struttura
    NI.uFlags = NIF_MESSAGE Or NIF_ICON Or NIF_TIP
    
    'tipo di messaggio che la struttura deve ricevere
    'M_MOUSEMOVE
    NI.uCallbackMessage = WM_MOUSEMOVE

    
    'icona da visualizzare
    NI.hIcon = A.Picture
    
    'tooltip dell'icona nel tray
    NI.szTip = Ms + Chr(0)
    
    'ok, visualizza nell'icontray
    '  nonmcontrollo il risultato tanto non serve...
    Call Shell_NotifyIcon(NIM_ADD, NI)

End Sub

