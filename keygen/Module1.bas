Attribute VB_Name = "Module1"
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
