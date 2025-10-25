Attribute VB_Name = "MotoreDiRicercaStinghe"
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

Public Function TrackMid(TestoTotale As String, ParteDaCercareIniziale As String, ParteDaCercareFinale As String, Optional ProssimoPezzoDaCercare As String = "", Optional SeparatoreParolaPrecedente As String = "", Optional PezzoAggiuntivoIniziale As String = "") As t_RestoElaborazione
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

