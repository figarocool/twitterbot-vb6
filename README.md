# Twitter Bot VB6

Un bot automatico per Twitter sviluppato in Visual Basic 6.0 che automatizza la pubblicazione di contenuti estratti da Wikipedia e la gestione degli amici su Twitter.

## ⚠️ Disclaimer

**ATTENZIONE**: Questo software è stato sviluppato per scopi educativi e di ricerca. L'uso di bot automatici su Twitter può violare i Termini di Servizio di Twitter e può comportare la sospensione dell'account. L'utilizzo è a proprio rischio e pericolo.

## 📋 Panoramica del Progetto

Twitter Bot VB6 è un'applicazione desktop sviluppata in Visual Basic 6.0 che automatizza:

- **Pubblicazione automatica di tweet**: Estrae contenuti da Wikipedia italiana e li pubblica come tweet
- **Gestione automatica degli amici**: Aggiunge automaticamente nuovi follower
- **Sistema di licenze**: Include un sistema di protezione con keygen
- **Interfaccia grafica**: GUI completa per il controllo del bot

## 🏗️ Architettura del Sistema

### Componenti Principali

1. **FrmMain (prova.frm)** - Interfaccia principale del bot
2. **FrmSeriale.frm** - Sistema di registrazione e licenze
3. **FrmSplash.frm** - Schermata di avvio
4. **Moduli di supporto**:
   - `twitter.bas` - Funzioni per gestione Twitter
   - `Wikipedia.bas` - Estrazione contenuti da Wikipedia
   - `html.bas` - Parsing HTML
   - `altro.bas` - Funzioni di utilità
   - `protect.bas` - Protezione anti-debug
   - `Window.bas` - API Windows
   - `Iconizza.bas` - Gestione icona system tray

### Sistema di Licenze

Il software include un sistema di protezione basato su:
- **ID Macchina**: Generato dal volume seriale del disco C:
- **Seriale**: Algoritmo di generazione chiavi personalizzato
- **Keygen**: Tool per generare seriali validi
- **Protezione anti-debug**: Rilevamento debugger e processi sospetti

## 🚀 Funzionalità

### 1. Autenticazione Twitter
- Login automatico con username/password
- Gestione sessioni e cookie
- Rilevamento errori di autenticazione

### 2. Pubblicazione Automatica
- Estrazione contenuti da Wikipedia italiana
- Parsing HTML e pulizia testo
- Limitazione a 140 caratteri per tweet
- Pubblicazione automatica con intervalli temporali

### 3. Gestione Amici
- Estrazione lista amici esistenti
- Ricerca nuovi utenti dalla timeline pubblica
- Aggiunta automatica di nuovi follower
- Prevenzione duplicati

### 4. Statistiche
- Contatore amici totali
- Contatore tweet pubblicati
- Timer di funzionamento
- Statistiche giornaliere

## 📁 Struttura File

```
twitterbot-vb6/
├── Progetto1.vbp          # File progetto VB6
├── Progetto1.vbw          # Workspace VB6
├── prova.frm              # Form principale
├── FrmSeriale.frm         # Form registrazione
├── FrmSplash.frm          # Form splash screen
├── twitter.bas            # Modulo Twitter
├── Wikipedia.bas          # Modulo Wikipedia
├── html.bas               # Modulo parsing HTML
├── altro.bas              # Funzioni di utilità
├── protect.bas            # Protezione anti-debug
├── Window.bas             # API Windows
├── Iconizza.bas           # System tray
├── config.ini             # Configurazione
├── licenza.rtf            # Licenza d'uso
├── keygen/                # Sistema keygen
│   ├── keygen.exe
│   ├── keygen.vbp
│   └── Module1.bas
└── setup/                 # Installer
    └── setup.iss
```

## 🔧 Requisiti di Sistema

- **Sistema Operativo**: Windows 98/ME/2000/XP
- **Runtime**: Visual Basic 6.0 Runtime
- **Connessione**: Internet per accesso Twitter e Wikipedia
- **Account Twitter**: Valido per l'autenticazione

## 🛠️ Installazione

1. **Scaricare il progetto**:
   ```bash
   git clone https://github.com/figarocool/twitterbot-vb6.git
   cd twitterbot-vb6
   ```

2. **Compilazione** (richiede Visual Basic 6.0):
   - Aprire `Progetto1.vbp` in Visual Basic 6.0
   - Compilare il progetto
   - Eseguire `Twitter.exe`

3. **Registrazione**:
   - Eseguire il keygen per ottenere un seriale valido
   - Inserire l'ID macchina e il seriale nel form di registrazione

## 📖 Utilizzo

### Avvio del Bot

1. **Avvio applicazione**: Eseguire `Twitter.exe`
2. **Registrazione**: Inserire credenziali Twitter
3. **Configurazione**: Impostare argomento di ricerca
4. **Avvio**: Cliccare "Start to bot"

### Configurazione

- **Username/Password**: Credenziali Twitter
- **Argomento ricerca**: Tema per estrazione contenuti Wikipedia
- **Intervalli**: Timer per pubblicazione e gestione amici

## 🔒 Sicurezza e Protezione

### Sistema Anti-Debug
- Rilevamento debugger (OllyDbg, W32Dasm)
- Terminazione automatica processi sospetti
- Protezione memoria

### Sistema Licenze
- Binding hardware (ID macchina)
- Algoritmo di generazione chiavi
- Validazione seriali

## ⚖️ Considerazioni Legali

- **Termini Twitter**: L'uso di bot può violare i ToS di Twitter
- **Copyright**: Rispetto dei diritti d'autore dei contenuti
- **Privacy**: Gestione responsabile dei dati utenti
- **Responsabilità**: L'utente è responsabile dell'uso del software

## 🐛 Limitazioni Note

- **Compatibilità**: Solo Windows legacy (VB6)
- **API Twitter**: Utilizza API non ufficiali (deprecate)
- **Wikipedia**: Dipende dalla struttura HTML di Wikipedia
- **Sicurezza**: Sistema di protezione obsoleto

## 📚 Documentazione Tecnica

Per dettagli tecnici approfonditi, consultare la [Documentazione Tecnica](docs/TECHNICAL_DOCS.md).

## 👥 Sviluppatori

- **Ideatore**: Emanuele Rosato
- **Sviluppo**: Arkosoft SNC
- **Anno**: 2007
- **Versione**: 1.0

## 📞 Contatti

- **Sito Web**: [www.arkosoft.it](http://www.arkosoft.it)
- **Email**: info@arkosoft.it
- **Telefono**: 348.9149753

## 📄 Licenza

Questo software è protetto da copyright e soggetto ai termini della licenza d'uso inclusa nel file `licenza.rtf`.

---

**⚠️ AVVISO IMPORTANTE**: Questo software è fornito "così com'è" senza garanzie. L'uso di bot automatici su piattaforme social può comportare la sospensione dell'account. Utilizzare a proprio rischio e pericolo.
