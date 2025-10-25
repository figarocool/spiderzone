Attribute VB_Name = "DownloadWebFile"
'*******************************************************************
' QUESTA FUNZIONE SERVER PER ScARICARE DA UNA PAGINA WEB DANDO URL *
' E IL NOME DEL FILE                                               *
'*******************************************************************
Public Function DownloadUrl(Url As String, urlFinale As String, FileWrite As String)

Dim PrelevaUrl As Variant
 
Dim Start As Variant

    ' Questo Server Per Creare Ogni Volta un Oggetto Socks
    ' tramite width richiamiamo oggetto in modo da utilizzarlo solo 1
    ' volta .. :)
    Load FrmPrincipale.OBjScaricametoFile(DownloadSocketClick)
    With FrmPrincipale.OBjScaricametoFile(DownloadSocketClick)
    
    ' Se il Winsock Risulta conesso invia la Stinga
    ' Dopo Essersi Conessi bisogna prelevare url del File
    ' E' Creare un Array con lo Split per poi Preformattarcelo
 
    .Connect Url, 80

    ' Adesso possiamo inviare le stinghe sulla porta 80
    ' Prima di Inviare la Stinga Controlla lo Stato di Essa Tramite
    ' StateCostant Se è uguale ha 7 la Invia
    
    ' Inizializa il Ciclo Intanto nn si apre la conessione
    ' Se la conessione Avviene avvia la stinga è Chiudi con il
    ' GoTo Finish la Funzione
    
        Do
        Start = Start + 1
        
        If .State = 7 Then
            .SendData "GET " & Replace(urlFinale, """", " ") & " HTTP/1.0" & vbCrLf
            .SendData "Accept: */*" & vbCrLf
            .SendData "Proxy-Connection: Keep-Alive" & vbCrLf
            .SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf
            .SendData "Host: " & Url & vbCrLf
            .SendData vbCrLf
            PrimoAcesso = False
            ControlloTestata(DownloadSocketClick) = 1
            Open FileWrite For Binary As DownloadSocketClick
            Exit Do
        End If
        
        DoEvents
            ' Se Restituisce 9 nello Stato si è
            ' Verificato un Errore di Scoket OBjScaricametoFile
        If .State = 9 Then
            MsgBox "La Procedura di Conessione ha Restituito un errore!", vbCritical
            Exit Do
        End If
    
         Loop Until Start > Start + 1
    End With
End Function

