Attribute VB_Name = "altro"
Public Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As Any, ByVal lpFileName As String) As Long
Public Declare Function GetVolumeInformation Lib "kernel32" Alias "GetVolumeInformationA" (ByVal lpRootPathName As String, ByVal lpVolumeNameBuffer As String, ByVal nVolumeNameSize As Long, lpVolumeSerialNumber As Long, lpMaximumComponentLength As Long, lpFileSystemFlags As Long, ByVal lpFileSystemNameBuffer As String, ByVal nFileSystemNameSize As Long) As Long
'****************************************************************
'* LA SEGUENTE FUNZIONE "TRACKMID" VIENE UTILIZZATA PER TROVARE *
'* IN STINGA DENTRO UN DETERMINATO BUFFER                       *
'****************************************************************

Public Type t_RestoElaborazione
    ValoreTrovato As String
    ParteRimanenteStringa As String
    StringaTrovata As Boolean
    PosizioneTrovataIniziale As Long
    PosizioneTrovataFinale As Long
    PosizioneDiPartenzaSuccessiva As Long
    LunghezzaParteRimanente As Long

    ProssimoPezzo As String
    LunghezzaProssimoPezzo As Long
    PosizioneFinaleProssimoPezzo As Long
    ParteRimanenteDopoProssimoPezzo As String

    PartePrecedente As String
    LunghezzaPartePrecedente As Long

    ParolaPrecedente As String
    LunghezzaParolaPrecedente As Long

End Type

Public Function TrackMid(TestoTotale As Variant, ParteDaCercareIniziale As String, ParteDaCercareFinale As String, Optional ProssimoPezzoDaCercare As String = "", Optional SeparatoreParolaPrecedente As String = "", Optional PezzoAggiuntivoIniziale As String = "") As t_RestoElaborazione

Dim Pos1 As Long: Pos1 = InStr(TestoTotale, ParteDaCercareIniziale)
If Pos1 <= 0 Then
   TrackMid.ValoreTrovato = ""
   TrackMid.ParteRimanenteStringa = TestoTotale
   TrackMid.StringaTrovata = False
   TrackMid.PosizioneTrovataIniziale = 0
   TrackMid.PosizioneTrovataFinale = 0
   Exit Function
End If
TrackMid.PosizioneTrovataIniziale = Pos1: Pos1 = Pos1 + Len(ParteDaCercareIniziale)

TrackMid.PartePrecedente = Left(TestoTotale, TrackMid.PosizioneTrovataIniziale - 1)
TrackMid.LunghezzaPartePrecedente = Len(TrackMid.PartePrecedente)

TrackMid.LunghezzaParolaPrecedente = 0: TrackMid.ParolaPrecedente = ""

If SeparatoreParolaPrecedente <> "" Then
   Dim PosParolaPrecedente As Long: Dim tmpRevTesto As String
   tmpRevTesto = StrReverse(Left(PezzoAggiuntivoIniziale & TestoTotale, TrackMid.PosizioneTrovataIniziale - 1 + Len(PezzoAggiuntivoIniziale)))
   PosParolaPrecedente = InStr(tmpRevTesto, SeparatoreParolaPrecedente)
   If PosParolaPrecedente > 0 Then
      TrackMid.LunghezzaParolaPrecedente = PosParolaPrecedente - 1
      TrackMid.ParolaPrecedente = StrReverse(Left(tmpRevTesto, TrackMid.LunghezzaParolaPrecedente))
   End If
End If

Dim Pos2 As Long: Pos2 = InStr(Pos1, TestoTotale, ParteDaCercareFinale)

If Pos2 <= 0 Then
   TrackMid.ValoreTrovato = ""
   TrackMid.ParteRimanenteStringa = TestoTotale
   TrackMid.StringaTrovata = False
   TrackMid.PosizioneTrovataIniziale = 0
   TrackMid.PosizioneTrovataFinale = 0
   Exit Function
End If

TrackMid.PosizioneTrovataFinale = Pos2: TrackMid.ValoreTrovato = Mid(TestoTotale, Pos1, Pos2 - Pos1)

Dim LenParteRimanente As Long: LenParteRimanente = Len(TestoTotale) - Pos2 - Len(ParteDaCercareFinale) + 1

If LenParteRimanente > 0 Then
    TrackMid.ParteRimanenteStringa = Right(TestoTotale, LenParteRimanente)
    Else
    TrackMid.ParteRimanenteStringa = ""
End If
TrackMid.StringaTrovata = True: TrackMid.PosizioneDiPartenzaSuccessiva = Pos2 + Len(ParteDaCercareFinale)
TrackMid.LunghezzaParteRimanente = Len(TrackMid.ParteRimanenteStringa)
TrackMid.ParteRimanenteDopoProssimoPezzo = Right(TestoTotale, Len(TestoTotale) - TrackMid.PosizioneDiPartenzaSuccessiva + 1)

If ((Len(ProssimoPezzoDaCercare) > 0) And (TrackMid.ParteRimanenteStringa <> "")) Then
    Dim PosCercaProssimo As Long:    PosCercaProssimo = InStr(TrackMid.ParteRimanenteStringa, ProssimoPezzoDaCercare)
    If PosCercaProssimo > 0 Then
        TrackMid.ProssimoPezzo = Left(TrackMid.ParteRimanenteStringa, PosCercaProssimo - 1)
        TrackMid.LunghezzaProssimoPezzo = Len(TrackMid.ProssimoPezzo)
        TrackMid.PosizioneFinaleProssimoPezzo = TrackMid.PosizioneDiPartenzaSuccessiva + TrackMid.LunghezzaProssimoPezzo
        TrackMid.ParteRimanenteDopoProssimoPezzo = Right(TrackMid.ParteRimanenteStringa, Len(TestoTotale) - TrackMid.PosizioneFinaleProssimoPezzo - Len(ProssimoPezzoDaCercare) + 1)
        Else
        TrackMid.ProssimoPezzo = "": TrackMid.LunghezzaProssimoPezzo = 0: TrackMid.PosizioneFinaleProssimoPezzo = 0
    End If
    Else
        TrackMid.ProssimoPezzo = "": TrackMid.LunghezzaProssimoPezzo = 0: TrackMid.PosizioneFinaleProssimoPezzo = 0
End If
End Function
'******************************************************************************


 Function CharOne(Read As String)
'##########################################
'# FUNZIONE DI conversione Del 1 carattere
'#########################################
Dim Frase, NEwFrase As String
CharOne = UCase(Left(Read, 1)) & Mid(Read, 2, Len(Read))
If InStr(1, CharOne, "+") > 0 Then
    Frase = Mid(CharOne, 1, InStr(1, CharOne, "+") - 1)
    NEwFrase = Mid(CharOne, InStr(1, CharOne, "+") + 1, Len(CharOne))
    NEwFrase = UCase(Left(NEwFrase, 1)) & Mid(NEwFrase, 2, Len(NEwFrase))
    CharOne = Frase & "_" & NEwFrase
End If

End Function

Function EstraiFrase(Read As String)
Dim Salvataggio As Boolean
Dim Tfrase As String


Alfabeto = "abcdefghijklmnopqrstuvwxyz<>"
For start = 1 To Len(Alfabeto)
Inizio = InStr(1, Read, Mid(UCase(Alfabeto), start, 1))
If Inizio > 0 Then Exit For
Next start
If Inizio = 0 Then Exit Function
Fine = InStr(Inizio, Read, ".") + 1

If Inizio > 0 And Fine > 1 Then
    EstraiFrase = Mid(Read, Inizio, Fine - Inizio)
Else
    EstraiFrase = ""
End If

 

End Function


 


Public Function CreaCodicePersonale(SerialeDiBase As String) As String
    
GetVolumeInformation "C:\", VName, 255, Serial, 0, 0, FSName, 255
GeneraSeriale = Trim(Str$(Serial))
For start = 1 To Len(GeneraSeriale)
    If Mid(GeneraSeriale, start, 1) > 2 Then
       NumeroChar = Val(Mid(GeneraSeriale, start, 1)) * 2
    Else
       NumeroChar = Int(Val(Mid(GeneraSeriale, start, 1)) * 4 + Len(SerialeDiBase) / 2.5)
    End If
    TotaleSeriale = TotaleSeriale & NumeroChar
Next start
CreaCodicePersonale = Replace(Replace(Int(TotaleSeriale + SerialeDiBase), ",", Len(SerialeDiBase)), "+", Len(SerialeDiBase))

End Function


Function Solo140(Read)


For start = 1 To Len(Read)
If start <= 140 And Mid(Read, start, 1) <> "<" And Mid(Read, start, 1) <> ">" And Mid(Read, start, 1) <> Chr(10) Then
    T = T & Mid(Read, start, 1)
End If
If start >= 140 Then
    Exit For
End If
DoEvents
Next start

Solo140 = T
T = ""
End Function
