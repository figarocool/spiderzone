Attribute VB_Name = "scrDownload"
'**********************************************************'
' FUNZIONE PER GENERARE IL NUMERO DI PAGINE DA DOWNLOAD.COM'
'**********************************************************'
Public Function GeneraNUmero(Read As Variant, Valore)

Dim Start, Totale As Variant
Dim PAgine As Variant

If Right$(Read, Len(Read) - 1) <> 0 Then
    Totale = Right$(Read, Len(Read) - 1) & "0"
    ValoreCiclo = Totale + 10
    For Start = 1 To Left$(ValoreCiclo, Len(ValoreCiclo) - 1)
        PAgine = PAgine & Start
        GeneraNUmero = Mid(Mid(PAgine, Valore + 1, Len(PAgine)), 1, 1)
    Next
Else
    GeneraNUmero = Mid(Read, 1, 1)
    For Start = 1 To GeneraNUmero
        PAgine = PAgine & Start
           GeneraNUmero = Mid(Mid(PAgine, Valore + 1, Len(PAgine)), 1, 1)
      Next
End If


End Function


'**********************************************************'
' FUNZIONE PER FORMATTARE IL SITO DI DOWNLOAD.COM          '
' QUESTA FUNZIONE FORMATTA & SCARICA LE PAGINE SUCESSIVE & '
' TROVA I LINK PER IL DOWNLOAD -----------> :-)            '
'**********************************************************'
 
Public Function WebDownload(Sito As String, BufferTotale As String)
Dim DopoSponsor As t_RestoElaborazione
Dim DatiElaborati As t_RestoElaborazione
Dim EstraiNomeReale As t_RestoElaborazione
Dim ValoreTotaleTabelle As t_RestoElaborazione
Dim ValoreTotalePagine As t_RestoElaborazione
Dim EstraiDescrizionePRogramma As t_RestoElaborazione
Dim NomeProgrammaSponsorizzato As t_RestoElaborazione
Dim LinkSponsorizzati As t_RestoElaborazione
Dim EstraiLink As t_RestoElaborazione
Dim ValoreTotaleCiclo As Variant
Dim PrimoValore As Boolean
Dim CicloIniziale As Boolean



PrimoValore = False
CicloIniziale = True

'Calcola il valore Totale Delle pagine

        ValoreTotaleTabelle = TrackMid(BufferTotale, "Showing:", "</strong>")
        ValoreTotaleCiclo = Split(ValoreTotaleTabelle.ValoreTrovato, "-")
        
        '*************************************************************************
        ' Questo IF controlla se nella pagina web esiste un valore maggiore di 0 *
        '*************************************************************************
  
If Len(ValoreTotaleTabelle.ValoreTrovato) > 0 Then
      For Ciclo = FrmPrincipale.ListFile.ListItems.Count + 1 To ValoreTotaleCiclo(1)
      '***********************************************************
      ' LA PRIMA VOLTA CHE ESEGUE IL CICLO                       *
      ' CONTROLLA SE CI SONO LINK SPONSORIZZATI !                *
      '***********************************************************
      If CicloIniziale = True Then
            CicloIniziale = False
            CicloControllo = CicloControllo + Ciclo
            '**************************************************************
            '* LA VARIABILE DOPOSPONSOR SERVE PER TOGLERE I PRIMI SPONSOR *
            '**************************************************************
            DopoSponsor = TrackMid(BufferTotale, "<!-- end vertical launchpad --", ">")
            DatiElaborati = TrackMid(DopoSponsor.ParteRimanenteStringa, "<h2>", "</h2>")
            '****************************************************************
            'CONTROLLA SE NELLA VARIABILE DATIELABORATI.VALORETROVATO       *
            'ESISTE LA PAROLA SPONSORED                                     *
            'SE MAGGIORE DI 0 PRENDE IL NOME                                *
            '****************************************************************
            LinkSponsorizzati = TrackMid(DatiElaborati.ValoreTrovato, "sponsored", ">")
            If Len(LinkSponsorizzati.ValoreTrovato) > 0 Then
                EstraiNomeReale = TrackMid(LinkSponsorizzati.ParteRimanenteStringa, """>", "</a>")
            Else
                EstraiNomeReale = TrackMid(DatiElaborati.ValoreTrovato, ">", "</a>")
            End If
            
        End If
        
            If Len(EstraiNomeReale.ValoreTrovato) > 0 And PrimoValore = False Then
                PrimoValore = True
                FrmPrincipale.ListFile.ListItems.Add Ciclo, , EstraiNomeReale.ValoreTrovato
 
                EstraiDescrizionePRogramma = TrackMid(DatiElaborati.ParteRimanenteStringa, "<p>", ".")
                EstraiLink = TrackMid(DatiElaborati.ParteRimanenteStringa, "downloadNow('", "'")
                DownloadList = DownloadList & "###" & EstraiLink.ValoreTrovato
                FrmPrincipale.ListFile.ListItems.Item(Ciclo).ListSubItems.Add = EstraiDescrizionePRogramma.ValoreTrovato
              Else
                DatiElaborati = TrackMid(DatiElaborati.ParteRimanenteStringa, "<h2>", "</h2>")
                EstraiDescrizionePRogramma = TrackMid(DatiElaborati.ParteRimanenteStringa, "<p>", ".")
                EstraiLink = TrackMid(DatiElaborati.ParteRimanenteStringa, "downloadNow('", "'")
                DownloadList = DownloadList & "###" & EstraiLink.ValoreTrovato
                NomeProgrammaSponsorizzato = TrackMid(DatiElaborati.ValoreTrovato, "sponsored", "<a")
                ' SE IL NOME DEL PROGRAMMA RISULTA SPONSORIZzATO CAMBIA
                ' LA FORMATtAZIONE
                If Len(NomeProgrammaSponsorizzato.ValoreTrovato) > 0 Then
                   EstraiNomeReale = TrackMid(NomeProgrammaSponsorizzato.ParteRimanenteStringa, ">", "</a>")
                Else
                    EstraiNomeReale = TrackMid(DatiElaborati.ValoreTrovato, ">", "</a>")
                End If
                
                FrmPrincipale.ListFile.ListItems.Add Ciclo, , EstraiNomeReale.ValoreTrovato
                FrmPrincipale.ListFile.ListItems.Item(Ciclo).ListSubItems.Add = EstraiDescrizionePRogramma.ValoreTrovato

            End If
            
            
    Next Ciclo
    '***********************************************************
    '  QUESTA FUNZIONE CONTROLLA SE ESISTONO ALTRE PAGINE WEB  *
    '   SE NON ESISTONO ESCE DALLA FUNZIONE                    *
    '***********************************************************
   
            ValoreTotalePagine = TrackMid(BufferTotale, "</strong> of", "<")
              If Val(Left(ValoreTotalePagine.ValoreTrovato, Len(ValoreTotalePagine.ValoreTrovato) - 2)) < 9 And Val(ValoreTotalePagine.ValoreTrovato) <= 9 Then
                  FrmPrincipale.FIndBar.Value = FrmPrincipale.FIndBar.Max
                Exit Function
            End If
            
            '***********************************************************'
            ' DA QUI PARTE LA PROCEDURA CHE SCARICA LE ALTRE PAGINE WEB '
                    ' SE IL VALORE DELLA FORM PRINCIPALE E' SELEZIONATO '
                    '***************************************************'
                    If FrmPrincipale.CheckMaxServer.Value = 0 Then
                        NuovoTotale = NuovoTotale + 1
                        PaginaSucessiva = GeneraNUmero(Val(ValoreTotalePagine.ValoreTrovato), NuovoTotale)
                                If Len(PaginaSucessiva) > 0 Then
                                    '*************************************************************
                                    '* DA QUI RIPARTE LA CONESSIONE SE TROVA PAGINE SUCESSIVE !! *
                                    '*************************************************************
                                    FrmPrincipale.FIndBar.Max = CicloControllo + 100
                                    FrmPrincipale.ObjDownload.Connect Sito, 80
                                Else:
                                    FrmPrincipale.FIndBar.Value = FrmPrincipale.FIndBar.Max
                                End If
                    Else
                        FrmPrincipale.FIndBar.Max = FrmPrincipale.FIndBar.Value
                        Exit Function
                    End If
                    '****************************************************
                    ' FINE PROCEDURA MULTI PAGINA                       *
                    '****************************************************
        End If
        If Len(ValoreTotaleTabelle.ValoreTrovato) = 0 Then
                FrmPrincipale.FIndBar.Value = FrmPrincipale.FIndBar.Max
        End If
 End Function
 
 

