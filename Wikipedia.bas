Attribute VB_Name = "Wikipedia"
Function EstraiLinkWiki(Buffer As Variant)

Dim ViewLink As t_RestoElaborazione
Dim myLinkWiki  As String
Dim RealLink   As t_RestoElaborazione


ViewLink = TrackMid(Buffer, "<a href=", ">")

Dim PrivaVolta As Boolean
primavolta = True


Do

    
    ViewLink = TrackMid(ViewLink.ParteRimanenteStringa, "<a href=", ">")
    RealLink = TrackMid(ViewLink.ValoreTrovato, """", """")
    T = RealLink.ValoreTrovato
    
    If InStr(1, T, "searchInput") = 0 Then
        If InStr(1, T, "/w/index.php?") = 0 And InStr(1, T, "/wiki/Aiuto") = 0 And InStr(1, T, "/wiki/Pagina_principale") = 0 And InStr(1, T, "Template:") = 0 And InStr(1, T, "Categoria:") = 0 And InStr(1, T, "Discussione:") = 0 And InStr(1, T, "Speciale:") = 0 And InStr(1, T, "Wikipedia:") = 0 And InStr(1, T, "http://") = 0 And InStr(1, T, "Immagine:") = 0 And InStr(1, T, "wiki") > 0 Or InStr(1, T, "#") > 0 Then
          
                If primavolta = True Then
                     primavolta = False
                     myLinkWiki = T
                Else
                      myLinkWiki = myLinkWiki & "[generationLinkbot]" & T
                End If
            
        End If
  End If
   
Loop Until Len(T) = 0 Or Len(ViewLink.ParteRimanenteStringa) = 0

EstraiLinkWiki = myLinkWiki

End Function
 
