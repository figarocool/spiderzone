Attribute VB_Name = "scrSoftPedia"
Global ObjSoftPEdiaPagina  As Integer
Global BufferSitoSoftPEdia As String
Global BufferSitoObjPEdiaID As String
Global FINESTING As String



Public Function WebSoftPEdia(Sito As String, BufferTotale As String, Mirror As String)
 
Dim Solonumero  As t_RestoElaborazione
Dim StingaCompleta As t_RestoElaborazione
Dim NomeProgramma As t_RestoElaborazione
 
Dim DescrizioneProgramma As t_RestoElaborazione
Dim LinkProgramma As t_RestoElaborazione
Dim BufferID As t_RestoElaborazione
Dim urlFinale As t_RestoElaborazione
Dim SitoWEbFinale As String



Dim Ciclo As Integer
 


If Mirror = "Ricerca" Then
' PRENDE LA STINGA CHE CONTIENE IL NUMERO DELLE PAGINE
' E LA FORMATTA
    Solonumero = TrackMid(BufferTotale, "<b>Results on page:</b>", "<br/>")
    'ESEGUI IL CICLO PER IL NUMERO DI PROGRAMMI CHE TROVA
    If Len(Solonumero.ValoreTrovato) = 0 Then Exit Function
    For Ciclo = FrmPrincipale.ListFile.ListItems.Count + 1 To FrmPrincipale.ListFile.ListItems.Count + Solonumero.ValoreTrovato
   
    'PRELEVO IL VERO NOME DEL PROGRAMMA
    
       StingaCompleta = TrackMid(BufferTotale, "<td valign=""top"" width=""170"" class=""celltext_title"" ", "</b>")
       LinkProgramma = TrackMid(StingaCompleta.ValoreTrovato, "href=", " ")
       If Len(LinkProgramma.ValoreTrovato) = 0 Then Exit For
       DownloadList = DownloadList & "###" & Right(Left(LinkProgramma.ValoreTrovato, Len(LinkProgramma.ValoreTrovato) - 1), Len(LinkProgramma.ValoreTrovato) - 2)
       NomeProgramma = TrackMid(StingaCompleta.ValoreTrovato & "</b>", "<b>", "</b>")
       DescrizioneProgramma = TrackMid(StingaCompleta.ParteRimanenteStringa, "<td valign=""top"" class=""celltext""", "[")
       FrmPrincipale.ListFile.ListItems.Add Ciclo, , FormattazioneInTabella(NomeProgramma.ValoreTrovato)
       FrmPrincipale.ListFile.ListItems.Item(Ciclo).ListSubItems.Add = FormattazioneInTabella(Mid(DescrizioneProgramma.ValoreTrovato, InStr(1, DescrizioneProgramma.ValoreTrovato, ">") + 1))
       If Ciclo <> 0 Then BufferTotale = StingaCompleta.ParteRimanenteStringa
       Next Ciclo
            If Solonumero.ValoreTrovato >= ObjSoftPEdiaPagina And FrmPrincipale.CheckMaxServer.Value = 0 Then
               ObjSoftPEdiaPagina = ObjSoftPEdiaPagina + 1
               FrmPrincipale.ObjSoftPedia.Connect "www.softpedia.com", 80
            End If
  Else
 
    BufferID = TrackMid(BufferTotale, "<td width=""220"" style=""padding-bottom:5px; padding-top:2px"">", """>")
    If BufferID.ValoreTrovato <> "" Then
        urlFinale = TrackMid(BufferID.ValoreTrovato & "#", "href=", "#")
        If urlFinale.ValoreTrovato = "" Then Exit Function
        StingaUnica = Left(urlFinale.ValoreTrovato, Len(urlFinale.ValoreTrovato))
        controlloWebStinga "http://www.softpedia.com" & StingaUnica
    Else
        BufferID = TrackMid(BufferTotale, "onmouseout=", ">")
        urlFinale = TrackMid(BufferID.ValoreTrovato, "href=", "id")
        controlloWebStinga urlFinale.ValoreTrovato
    End If
        
End If

End Function

