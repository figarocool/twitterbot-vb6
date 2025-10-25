Attribute VB_Name = "twitter"
'#########################################
'# FUNZIONE PER ESTRARRE LA LISTA        #
'# DEGLI AMICI GIA' ADDATI               #
'#########################################


Function ListaAmici(Read As String, lstAmici As ListBox, Lb As Label)

Dim ViewAmici As t_RestoElaborazione
Dim RealName As t_RestoElaborazione
Dim CountExit As Integer
Dim CountName As Integer

ViewAmici = TrackMid(Read, "<span class=""vcard"">", "</span>")
Do

RealName = TrackMid(ViewAmici.ValoreTrovato, "title=""", """>")

    For start = 0 To lstAmici.ListCount
        DoEvents
        If lstAmici.List(start) <> RealName.ValoreTrovato Then
            AddAmico = True
        Else
            AddAmico = False
            Exit For
        End If
    Next start

 
If AddAmico = True Then
    lstAmici.AddItem RealName.ValoreTrovato
    Lb.Caption = lstAmici.ListCount & " Amici"
 End If
 
If RealName.ValoreTrovato = "" Then
    CountExit = CountExit + 1
End If


If AddAmico = True Then
    If CountName <> 10 Then
        CountName = CountName + 1
    Else
        CountName = 0
        Exit Do
    End If
End If

ViewAmici = TrackMid(ViewAmici.ParteRimanenteStringa, "<span class=""vcard"">", "</span>")

Loop Until Len(ViewAmici.ParteRimanenteStringa) = 0 Or CountExit = 10


End Function

'###########################################
'# FUNZIONE PER ESTARRE IL NOME
'# DELLE PERSONE CONESSE ALLA HOME
'# PER I FUTURI ADD
'# LA FUNZIONE RITORNA DIRETTAMENTE QUELLi
'# DA INSERIRE
'###########################################


Function HomeAmici(Read As String, ListNewAmici As ListBox)

Dim ViewAmici As t_RestoElaborazione
Dim LinkAmico As t_RestoElaborazione
 

ViewAmici = TrackMid(Read, "<td class=""thumb vcard author"">", "</td>")
LinkAmico = TrackMid(ViewAmici.ValoreTrovato, "<a href=""", """")
NomeNuovoAmico = Split(Replace(LinkAmico.ValoreTrovato, "http://", ""), "/")
NoLink = False

 For LstCount = 0 To ListNewAmici.ListCount
        If ListNewAmici.List(LstCount) = NomeNuovoAmico(1) Then
            NoLink = True
            Exit For
        End If
Next LstCount

If NoLink = False Then
    HomeAmici = LinkAmico.ValoreTrovato
    Exit Function
End If
    

    
 
Do

ViewAmici = TrackMid(ViewAmici.ParteRimanenteStringa, "<td class=""thumb vcard author"">", "</td>")
LinkAmico = TrackMid(ViewAmici.ValoreTrovato, "<a href=""", """")
NomeNuovoAmico = Split(Replace(LinkAmico.ValoreTrovato, "http://", ""), "/")
NoLink = False

    For LstCount = 0 To ListNewAmici.ListCount
        If ListNewAmici.List(LstCount) = NomeNuovoAmico(1) Then
            NoLink = True
            Exit For
        End If
    Next LstCount
    If NoLink = False Then
        HomeAmici = LinkAmico.ValoreTrovato
        Exit Do
    End If


Loop Until Len(ViewAmici.ValoreTrovato) = 0

 
 

End Function

Function AddPage(Read As String)
Dim AddNew As t_RestoElaborazione

AddNew = TrackMid(Read, "<div id=""follow-link"" class=""short-btn"" onclick=""onFollow(", ")")
userId = Split(AddNew.ValoreTrovato, ",")
userid2 = Split(userId(1), "'")
Old = ""
If userid2(1) = "false" Then
    Old = "?dont_email=true"
End If
AddPage = "/friendships/create/" & userId(0) & Old

End Function

Public Function CodicePrivato(SerialeCalcolato As String)

For start = 1 To Len(SerialeCalcolato)
    NumeroChar = Val(Mid(SerialeCalcolato, start, 1))
    If Mid(SerialeCalcolato, start, 1) = 1 Then NumeroChar = Int(Val(Mid(SerialeCalcolato, start, 1)) * 2 + 44 - 2 * 3 * Len(SerialeCalcolato))
    If Mid(SerialeCalcolato, start, 1) = 2 Then NumeroChar = Int((Val(Mid(SerialeCalcolato, start, 1)) * 7 / 4 + 15) / Len(SerialeCalcolato))
    If Mid(SerialeCalcolato, start, 1) = 3 Then NumeroChar = Int((Val(Mid(SerialeCalcolato, start, 1)) * 15 / 3 + 6) + Len(SerialeCalcolato))
    If Mid(SerialeCalcolato, start, 1) = 4 Then NumeroChar = Int((Val(Mid(SerialeCalcolato, start, 1)) * 8 + 4 * 2) - Len(SerialeCalcolato))
    If Mid(SerialeCalcolato, start, 1) = 5 Then NumeroChar = Int((Val(Mid(SerialeCalcolato, start, 1)) * 5 / 1.5 - 2) - Len(SerialeCalcolato))
    If Mid(SerialeCalcolato, start, 1) = 6 Then NumeroChar = Int((Val(Mid(SerialeCalcolato, start, 1)) * 3 / 9 + 9) * Len(SerialeCalcolato))
    TotaleSeriale = TotaleSeriale & NumeroChar
Next start
CodicePrivato = TotaleSeriale
End Function


Function Software_update(Finestra, ObjUpdate As Inet, FileUpdate As String, VersionMe As String)
Dim BufferDownload As String
Dim Version As Variant
BufferDownload = ObjUpdate.OpenURL("http://www.arkosoft.it/downloads/" & FileUpdate)
Controllo = InStr(1, BufferDownload, "DOCTYPE", vbTextCompare)
If Controllo = 0 Then
    Version = Split(BufferDownload, "=")

    If Version(1) <> VersionMe Then
        Risposta = MsgBox("Attenzione, Rilevata una nuova versione di " & App.EXEName & " version " & Version(1) & " si prega di scaricarla dal seguente indirizzo http://ww.arkosoft.it, si desidera scaricare adesso la nuova release  ??", vbYesNo, "UPDATE: " & App.EXEName & " VERSION " & Version(1))
        If Risposta = 6 Then
                ShellExecute Finestra.hwnd, vbNullString, "http://www.arkosoft.it", vbNullString, "C:\", SW_SHOWNORMAL
                End
        Else
            End
        End If
   
    End If
End If
End Function

