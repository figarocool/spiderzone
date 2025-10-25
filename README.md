# SpiderZone

**SpiderZone** è un'applicazione desktop sviluppata in Visual Basic 6.0 che funge da "ragno" (spider) per la ricerca e il download automatico di software da vari portali web. L'applicazione è stata sviluppata da Stefano Basile nel 2005-2006.

## 🎯 Scopo del Progetto

SpiderZone è progettato per automatizzare la ricerca e il download di software da tre principali portali:

- **Download.com** - Portale europeo con software stranieri
- **IlSoftware.it** - Portale dedicato al software italiano con recensioni
- **Softpedia.com** - Portale inglese con software mondiale

## 🚀 Caratteristiche Principali

### Funzionalità di Ricerca
- **Ricerca Multi-Server**: Possibilità di cercare contemporaneamente su più portali
- **Filtri Avanzati**: Opzione per visualizzare solo i primi 10 risultati per server
- **Parsing Intelligente**: Estrazione automatica di nomi, descrizioni e link di download

### Sistema di Download
- **Download Multi-Thread**: Supporto per download simultanei
- **Gestione Progress**: Barra di avanzamento per ogni download
- **Controllo Estensioni**: Filtraggio automatico per tipi di file specifici
- **Gestione Errori**: Sistema di retry e gestione link non validi

### Interfaccia Utente
- **Wizard di Configurazione**: Setup guidato per la prima configurazione
- **Gestione Directory**: Selezione e gestione cartelle di download
- **Browser Integrato**: Visualizzazione di pagine web per download manuali
- **Gestione File**: Esplorazione dei file scaricati

## 🛠️ Architettura Tecnica

### Tecnologie Utilizzate
- **Visual Basic 6.0** - Linguaggio di programmazione principale
- **MSWinsock Control** - Per connessioni TCP/IP
- **WebBrowser Control** - Per navigazione web integrata
- **Common Controls** - Per interfaccia utente avanzata

### Componenti Principali

#### Form (Interfacce)
- `frmSpiderZone.frm` - Form principale con toolbar e gestione sezioni
- `FrmAbout.frm` - Finestra informazioni sull'applicazione
- `FrmBrowser.frm` - Browser web integrato
- `FrmDirectory.frm` - Gestione directory e configurazioni
- `FrmWizard.frm` - Wizard di configurazione iniziale
- `FrmLogo.frm` - Schermata di avvio

#### Moduli (Logica)
- `FunzioniGlobali.bas` - Funzioni globali e variabili condivise
- `DownloadWebFile.bas` - Gestione download HTTP
- `scrDownload.bas` - Parser per Download.com
- `scrIlSoftware.bas` - Parser per IlSoftware.it
- `scrSoftPedia.bas` - Parser per Softpedia.com
- `MotoreDiRicercaStinghe.bas` - Motore di parsing HTML

## 📁 Struttura del Progetto

```
spiderzone/
├── frmSpiderZone.frm          # Form principale
├── FrmAbout.frm               # Finestra About
├── FrmBrowser.frm             # Browser integrato
├── FrmDirectory.frm           # Gestione directory
├── FrmWizard.frm              # Wizard configurazione
├── FrmLogo.frm                # Schermata splash
├── FunzioniGlobali.bas        # Funzioni globali
├── DownloadWebFile.bas        # Gestione download
├── scrDownload.bas            # Parser Download.com
├── scrIlSoftware.bas         # Parser IlSoftware.it
├── scrSoftPedia.bas           # Parser Softpedia.com
├── MotoreDiRicercaStinghe.bas # Motore parsing
├── main.ini                   # File configurazione
├── siti.txt                   # Lista siti supportati
└── SpiderZone.vbp            # Progetto VB6
```

## ⚙️ Configurazione

### File di Configurazione
- **main.ini**: Contiene le impostazioni principali
  - Directory di download
  - Estensioni file supportate
  - Stato wizard di configurazione

### Estensioni Supportate
Per default: `*.exe, *.zip, *.rar, *.tar.gz, *.rpm, *.lzh, *.arx`

## 🔧 Funzionamento

### 1. Configurazione Iniziale
- All'avvio, se è la prima esecuzione, viene mostrato il wizard
- L'utente seleziona la directory di download
- Configura le estensioni file da scaricare

### 2. Ricerca Software
- L'utente inserisce il termine di ricerca
- Seleziona i server da interrogare
- L'applicazione effettua richieste HTTP simultanee

### 3. Parsing Risultati
- Ogni server ha un parser dedicato
- Estrazione di nome, descrizione e link
- Formattazione HTML per visualizzazione

### 4. Download
- Click su un risultato avvia il download
- Controllo automatico del tipo di file
- Gestione progress e errori

## 🎨 Interfaccia Utente

### Toolbar Principale
- **WebServer**: Gestione server di ricerca
- **Cerca**: Avvio ricerca software
- **In Download**: Monitoraggio download attivi
- **Scaricati**: Gestione file scaricati
- **Staff**: Informazioni sviluppatori

### Sezioni Principali
1. **Selezione Server**: Checkbox per attivare/disattivare server
2. **Campo Ricerca**: Input per termine di ricerca
3. **Risultati**: Lista software trovati con descrizioni
4. **Download**: Monitoraggio download in corso
5. **File Scaricati**: Gestione file locali

## 🔍 Algoritmi di Parsing

### Download.com
- Parsing HTML per estrarre risultati
- Gestione pagine multiple
- Filtro contenuti sponsorizzati

### IlSoftware.it
- Estrazione ID programmi
- Parsing descrizioni
- Gestione paginazione

### Softpedia.com
- Parsing tabelle risultati
- Estrazione link download
- Gestione metadati

## 📊 Gestione Download

### Controlli Avanzati
- **Percentuale completamento**: Calcolo basato su Content-Length
- **Gestione errori**: Retry automatico per link non validi
- **Controllo duplicati**: Prevenzione download multipli
- **Terminazione**: Possibilità di interrompere download

### Tipi di Link Supportati
- **HTTP Direct**: Download diretto via HTTP
- **Redirect**: Gestione redirect HTTP
- **FTP**: Apertura browser per download FTP
- **Pagina Web**: Apertura browser per download manuale

## 🛡️ Sicurezza e Robustezza

### Gestione Errori
- Controllo stato connessioni Winsock
- Gestione timeout e riconnessioni
- Validazione URL e estensioni file

### Prevenzione Problemi
- Controllo duplicati download
- Validazione percorsi file
- Gestione memoria per buffer grandi

## 📈 Performance

### Ottimizzazioni
- **Connessioni multiple**: Download simultanei
- **Buffer management**: Gestione efficiente memoria
- **Parsing incrementale**: Elaborazione dati progressiva

### Limitazioni
- Dipendenza da struttura HTML dei siti
- Limitazioni Winsock per connessioni simultanee
- Parsing basato su pattern HTML specifici

## 🔧 Manutenzione

### Aggiornamenti Necessari
- **Parser HTML**: Aggiornamento per cambiamenti struttura siti
- **User-Agent**: Aggiornamento per compatibilità browser
- **Estensioni**: Aggiunta nuovi tipi file supportati

### Debugging
- Log file per tracciamento errori
- Controlli stato connessioni
- Validazione dati parsati

## 📝 Note di Sviluppo

### Dipendenze
- **MSWinsock.OCX**: Controllo Winsock per networking
- **MSCOMCTL.OCX**: Common Controls per UI
- **SHDOCVW.dll**: WebBrowser control

### Compatibilità
- **Sistema**: Windows 95/98/ME/2000/XP
- **Runtime**: Visual Basic 6.0 Runtime
- **Browser**: Internet Explorer per WebBrowser control

## 🎯 Conclusioni

SpiderZone rappresenta un esempio interessante di applicazione desktop per l'automazione di task web, dimostrando come sia possibile:

- Integrare parsing HTML complesso
- Gestire download multi-thread
- Creare interfacce utente intuitive
- Automatizzare processi di ricerca e download

L'architettura modulare permette facile estensione per nuovi siti web e funzionalità aggiuntive.

---

**Sviluppatore**: Stefano Basile (A-TEAM)  
**Versione**: 1.0  
**Anno**: 2005-2006  
**Licenza**: Copyright All Rights Reserved
