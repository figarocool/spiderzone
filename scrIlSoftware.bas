Attribute VB_Name = "scrIlSoftware"
Global BufferSitoIlsoftware As String
Global ObjilsoftwarePagineSucessive As Boolean
Global NumeroPagineSucessive As Integer

'**********************************************************'
' FUNZIONE PER FORMATTARE IL SITO DI ILSOFTWARE.IT         '
' QUESTA FUNZIONE FORMATTA & SCARICA LE PAGINE SUCESSIVE & '
' TROVA I LINK PER IL DOWNLOAD -----------> :-)            '
'**********************************************************'
 

Public Function WebIlSoftware(Sito As String, BufferTotale As String, Mirror As String)
Dim stinganumero As t_RestoElaborazione
Dim Solonumero As t_RestoElaborazione
Dim StingaProgramma As t_RestoElaborazione
Dim NomeProgramma As t_RestoElaborazione
Dim DescrizioneElemento As t_RestoElaborazione
Dim IdProgramma As t_RestoElaborazione
 

Dim Ciclo As Integer
Dim urlFinale As t_RestoElaborazione
 

Dim StingaUnica As String
If Mirror = "Ricerca" Then
    ' PRENDE LA STINGA CHE CONTIENE IL NUMERO DELLE PAGINE
    ' E LA FORMATTA
    stinganumero = TrackMid(BufferTotale, "<center>", "programmi")
    Solonumero = TrackMid(stinganumero.ValoreTrovato, "<p>", " ")
    If Val(Solonumero.ValoreTrovato) > 0 Then
        'ESEGUI IL CICLO PER IL NUMERO DI PROGRAMMI CHE TROVA
        
        For Ciclo = FrmPrincipale.ListFile.ListItems.Count + 1 To Solonumero.ValoreTrovato
        'PRELEVO IL VERO NOME DEL PROGRAMMA
        StingaProgramma = TrackMid(BufferTotale, "class=titsfbianco href=" & """" & "querydl.asp?ID=", "</a>")
        IdProgramma = TrackMid(StingaProgramma.ValoreTrovato, "", ">")
        'SE IL PROGRAMMA RESTITUISCE UN VALORE DI ID NULL ESCE DAL FOR
        If Len(IdProgramma.ValoreTrovato) = 0 Then Exit For
        'INSERISCO IL LINK DI OGNI PROGRAMMA
        'ASSOCIANDO ID AL ALLA SEGUENTE PAGINA
        DownloadList = DownloadList & "###" & "http://www.ilsoftware.it/dl.asp?ID=" & Left(IdProgramma.ValoreTrovato, Len(IdProgramma.ValoreTrovato) - 1)
        NomeProgramma = TrackMid(StingaProgramma.ValoreTrovato & "#", ">", "#")
        'SCRIVO NELLA BOX
        FrmPrincipale.ListFile.ListItems.Add Ciclo, , FormattazioneInTabella(NomeProgramma.ValoreTrovato)
        'GENERA LA DESCRIZIONE
        DescrizioneElemento = TrackMid(StingaProgramma.ParteRimanenteStringa, ";", "<BR>")
        FrmPrincipale.ListFile.ListItems.Item(Ciclo).ListSubItems.Add = FormattazioneInTabella(DescrizioneElemento.ValoreTrovato)
        If Ciclo <> 0 Then BufferTotale = DescrizioneElemento.ParteRimanenteStringa
        Next Ciclo
        
         If Left(Val(NumeroPagineSucessive), 1) < Left(Val(Solonumero.ValoreTrovato), 1) And FrmPrincipale.CheckMaxServer.Value = 0 Then
            NumeroPagineSucessive = Val(NumeroPagineSucessive) + 10
            FrmPrincipale.ObjIlSoftware.Connect Sito, 80
            FrmPrincipale.FIndBar.Max = CicloControllo + 100
        Else
            FrmPrincipale.FIndBar.Value = FrmPrincipale.FIndBar.Max
        End If
        
    End If
Else
     
    urlFinale = TrackMid(BufferTotale, "<a href='", "'>")
    If urlFinale.ValoreTrovato = "" Then Exit Function
    StingaUnica = Left(urlFinale.ValoreTrovato, Len(urlFinale.ValoreTrovato))
    controlloWebStinga StingaUnica
    
End If
End Function
