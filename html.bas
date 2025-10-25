Attribute VB_Name = "html"
Function removetag(ReadCode As Variant)
Dim Totale As String
 
For start = 1 To Len(ReadCode)

DoEvents
Entrata = True

If start = 1 And Mid(ReadCode, start, 1) = "<" Then
        Blocco = True
        Entrata = False
End If


If Mid(ReadCode, start, 1) = "<" And start > 1 Then
   Blocco = True
   Entrata = False
End If

If Mid(ReadCode, start, 1) = ">" Then
   Blocco = False
   Entrata = False
End If



If Blocco = False And Entrata = True Then
    Totale = Totale & Mid(ReadCode, start, 1)
End If


Next start
 
'#########################################
' TOGLERE GLI @IMPORT  per i .css        #
'#########################################

Dim Import As t_RestoElaborazione
Import = TrackMid(Totale, "@import", ";")

Do
Import = TrackMid(Import.ParteRimanenteStringa, "@import", ";")

Loop Until Len(Import.ValoreTrovato) = 0
Totale = Import.ParteRimanenteStringa
removetag = Replace(Replace(Totale, Chr(9), " "), Chr(10), " ")

 
End Function




Function NoLanguage(Read As Variant, Language As String)

If Language = "italia" Then
     Language = "<>abcdefghijklmnopqrstuvwxyz "
End If


For start = 1 To Len(Read)
DoEvents
    If InStr(1, UCase(Language), Mid(Read, start, 1)) > 0 Or InStr(1, Language, Mid(Read, start, 1)) > 0 Then
         Totale = Totale & Mid(Read, start, 1)
    End If
Next start

NoLanguage = Totale
Totale = ""

End Function
