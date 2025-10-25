# Documentazione Tecnica - Twitter Bot VB6

## Indice
1. [Architettura del Sistema](#architettura-del-sistema)
2. [Moduli e Componenti](#moduli-e-componenti)
3. [Flusso di Esecuzione](#flusso-di-esecuzione)
4. [Sistema di Autenticazione](#sistema-di-autenticazione)
5. [Gestione Contenuti](#gestione-contenuti)
6. [Sistema di Protezione](#sistema-di-protezione)
7. [API e Protocolli](#api-e-protocolli)
8. [Algoritmi di Sicurezza](#algoritmi-di-sicurezza)

## Architettura del Sistema

### Diagramma Architetturale

```
┌─────────────────┐    ┌─────────────────┐    ┌─────────────────┐
│   FrmMain       │    │   FrmSeriale    │    │   FrmSplash     │
│   (Interfaccia) │    │   (Licenze)     │    │   (Avvio)       │
└─────────────────┘    └─────────────────┘    └─────────────────┘
         │                       │                       │
         └───────────────────────┼───────────────────────┘
                                 │
         ┌───────────────────────┼───────────────────────┐
         │                       │                       │
┌────────▼────────┐    ┌────────▼────────┐    ┌────────▼────────┐
│   twitter.bas   │    │  Wikipedia.bas  │    │    html.bas     │
│   (Twitter API) │    │  (Contenuti)   │    │   (Parsing)     │
└─────────────────┘    └─────────────────┘    └─────────────────┘
         │                       │                       │
         └───────────────────────┼───────────────────────┘
                                 │
         ┌───────────────────────┼───────────────────────┐
         │                       │                       │
┌────────▼────────┐    ┌────────▼────────┐    ┌────────▼────────┐
│   protect.bas   │    │   altro.bas    │    │   Window.bas   │
│   (Sicurezza)   │    │   (Utilità)    │    │   (API Win)    │
└─────────────────┘    └─────────────────┘    └─────────────────┘
```

### Componenti Principali

#### 1. Interfaccia Utente
- **FrmMain (prova.frm)**: Form principale con controlli per login, avvio bot, statistiche
- **FrmSeriale.frm**: Sistema di registrazione e validazione licenze
- **FrmSplash.frm**: Schermata di avvio con caricamento

#### 2. Moduli di Business Logic
- **twitter.bas**: Gestione API Twitter, autenticazione, pubblicazione
- **Wikipedia.bas**: Estrazione contenuti da Wikipedia italiana
- **html.bas**: Parsing e pulizia HTML
- **altro.bas**: Funzioni di utilità e string manipulation

#### 3. Moduli di Sistema
- **protect.bas**: Protezione anti-debug e sicurezza
- **Window.bas**: API Windows per funzionalità sistema
- **Iconizza.bas**: Gestione system tray

## Moduli e Componenti

### twitter.bas - Gestione Twitter

#### Funzioni Principali

```vb
' Estrazione lista amici esistenti
Function ListaAmici(Read As String, lstAmici As ListBox, Lb As Label)

' Ricerca nuovi amici dalla home
Function HomeAmici(Read As String, ListNewAmici As ListBox)

' Generazione URL per aggiunta amici
Function AddPage(Read As String)

' Algoritmo di generazione seriale
Public Function CodicePrivato(SerialeCalcolato As String)

' Sistema di aggiornamento software
Function Software_update(Finestra, ObjUpdate As Inet, FileUpdate As String, VersionMe As String)
```

#### Protocollo di Comunicazione

Il bot utilizza connessioni HTTP dirette a Twitter.com:

```vb
' Login POST request
.SendData "POST /sessions HTTP/1.1" & vbCrLf
.SendData "Content-Type: application/x-www-form-urlencoded" & vbCrLf
.SendData "User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)" & vbCrLf

' Pubblicazione tweet
.SendData "POST /status/update HTTP/1.1" & vbCrLf
.SendData "status=" & TotaleFrase & "&commit=Update"
```

### Wikipedia.bas - Estrazione Contenuti

#### Algoritmo di Estrazione Link

```vb
Function EstraiLinkWiki(Buffer As Variant)
    ' Parsing HTML per estrarre link Wikipedia
    ' Filtraggio link non validi (Template:, Categoria:, etc.)
    ' Generazione lista link per navigazione
End Function
```

#### Filtri di Contenuto

Il sistema filtra automaticamente:
- Link di navigazione Wikipedia
- Template e categorie
- Pagine di aiuto e speciali
- Link esterni

### html.bas - Parsing HTML

#### Rimozione Tag HTML

```vb
Function removetag(ReadCode As Variant)
    ' Rimozione completa tag HTML
    ' Pulizia caratteri speciali
    ' Gestione @import CSS
End Function
```

#### Filtro Lingua

```vb
Function NoLanguage(Read As Variant, Language As String)
    ' Filtro caratteri per lingua italiana
    ' Rimozione caratteri non supportati
End Function
```

## Flusso di Esecuzione

### 1. Avvio Applicazione

```
1. FrmSplash.Show (schermata caricamento)
2. Controllo protezione anti-debug
3. Caricamento interfaccia principale
4. Verifica licenza (FrmSeriale)
```

### 2. Autenticazione Twitter

```
1. Inserimento credenziali (username/password)
2. Connessione HTTP a twitter.com/sessions
3. Estrazione cookie di sessione
4. Validazione risposta server
```

### 3. Ciclo Operativo Bot

```
┌─────────────────┐
│   Timer Start   │
└─────────┬───────┘
          │
┌─────────▼───────┐
│ Estrazione      │
│ Amici Esistenti │
└─────────┬───────┘
          │
┌─────────▼───────┐
│ Ricerca Nuovi   │
│ Utenti Timeline │
└─────────┬───────┘
          │
┌─────────▼───────┐
│ Aggiunta        │
│ Nuovi Amici    │
└─────────┬───────┘
          │
┌─────────▼───────┐
│ Estrazione      │
│ Contenuti Wiki  │
└─────────┬───────┘
          │
┌─────────▼───────┐
│ Pubblicazione   │
│ Tweet           │
└─────────┬───────┘
          │
          └─────────┐
                    │
            ┌───────▼───────┐
            │   Timer End   │
            └───────────────┘
```

## Sistema di Autenticazione

### Protocollo HTTP

Il bot simula un browser web per l'autenticazione:

```http
POST /sessions HTTP/1.1
Host: twitter.com
Content-Type: application/x-www-form-urlencoded
User-Agent: Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1)
Content-Length: [lunghezza]

username_or_email=[username]&password=[password]
```

### Gestione Sessioni

```vb
' Estrazione cookie di sessione
FindCookie = InStr(1, BufferSitoLogin, "Set-Cookie:") + 11
FindFine = InStr(FindCookie, BufferSitoLogin, "domain=")
SessionKey = Mid(BufferSitoLogin, FindCookie, FindFine - FindCookie - 2)
```

## Gestione Contenuti

### Estrazione da Wikipedia

1. **Navigazione**: Accesso a `it.wikipedia.org/wiki/[argomento]`
2. **Parsing HTML**: Estrazione contenuto principale
3. **Pulizia**: Rimozione tag HTML e caratteri speciali
4. **Filtro**: Selezione frasi valide per tweet
5. **Limitazione**: Taglio a 140 caratteri

### Algoritmo di Selezione Contenuti

```vb
' Selezione casuale contenuto
Randomize
rd = Int(Len(TestoGlobaleWiki) * Rnd())
BufferDinamico = Mid(removetag(TestoGlobaleWiki), rd, Len(TestoGlobaleWiki))

' Estrazione frase valida
TotaleFrase = Replace(NoLanguage(EstraiFrase(BufferDinamico), "italia"), "http:", "")
```

## Sistema di Protezione

### Anti-Debug

```vb
Function AntiDebugMode()
    ' Rilevamento debugger
    If IsDebuggerPresent <> 0 Then End
    
    ' Lista processi sospetti
    AntiDebug = Split("OLLYDBG.EXE,W32DSM89.EXE,ollydbg.exe,w32dsm89.exe", ",")
    
    ' Terminazione automatica
    For start = 0 To UBound(AntiDebug)
        If AntiDebug(start) = Left$(uProcess.szExeFile, ...) Then
            Call KillProcess(uProcess.th32ProcessID, 0)
        End If
    Next start
End Function
```

### Sistema Licenze

#### Generazione ID Macchina

```vb
Function CreaCodicePersonale(SerialeDiBase As String) As String
    GetVolumeInformation "C:\", VName, 255, Serial, 0, 0, FSName, 255
    GeneraSeriale = Trim(Str$(Serial))
    
    ' Algoritmo di trasformazione
    For start = 1 To Len(GeneraSeriale)
        If Mid(GeneraSeriale, start, 1) > 2 Then
            NumeroChar = Val(Mid(GeneraSeriale, start, 1)) * 2
        Else
            NumeroChar = Int(Val(Mid(GeneraSeriale, start, 1)) * 4 + Len(SerialeDiBase) / 2.5)
        End If
        TotaleSeriale = TotaleSeriale & NumeroChar
    Next start
End Function
```

#### Validazione Seriale

```vb
Public Function CodicePrivato(SerialeCalcolato As String)
    For start = 1 To Len(SerialeCalcolato)
        NumeroChar = Val(Mid(SerialeCalcolato, start, 1))
        
        ' Algoritmo di trasformazione per ogni cifra
        If Mid(SerialeCalcolato, start, 1) = 1 Then 
            NumeroChar = Int(Val(Mid(SerialeCalcolato, start, 1)) * 2 + 44 - 2 * 3 * Len(SerialeCalcolato))
        ' ... altri casi per cifre 2-6
        End If
        
        TotaleSeriale = TotaleSeriale & NumeroChar
    Next start
End Function
```

## API e Protocolli

### Connessioni Winsock

Il bot utilizza multiple connessioni simultanee:

```vb
' Oggetti Winsock per diverse operazioni
Dim ObjLogin As Winsock      ' Autenticazione
Dim ObjAmici As Winsock      ' Gestione amici
Dim ObjContenuti As Winsock ' Contenuti Wikipedia
Dim objregistrati As Winsock ' Pubblicazione tweet
```

### Gestione Buffer

```vb
' Buffer per ogni tipo di operazione
Dim BufferSitoLogin As String
Dim BufferSitoAmici As String
Dim BufferSitoHome As String
Dim BufferSitoWiki As String
```

## Algoritmi di Sicurezza

### Protezione Memoria

- **Anti-Dump**: Protezione contro estrazione memoria
- **Obfuscation**: Offuscamento codice critico
- **Integrity Check**: Verifica integrità eseguibile

### Gestione Processi

```vb
Function KillProcess(ByVal hProcessID As Long, Optional ByVal ExitCode As Long) As Boolean
    ' Apertura processo con privilegi debug
    hProcess = OpenProcess(PROCESS_ALL_ACCESS, 0, hProcessID)
    
    ' Terminazione forzata
    KillProcess = (TerminateProcess(hProcess, ExitCode) <> 0)
End Function
```

## Considerazioni Tecniche

### Limitazioni Architetturali

1. **VB6 Legacy**: Tecnologia obsoleta, limitazioni moderne
2. **API Twitter**: Utilizzo API non ufficiali (deprecate)
3. **Sicurezza**: Sistema di protezione superato
4. **Compatibilità**: Solo Windows legacy

### Vulnerabilità Note

1. **HTTP Plain**: Comunicazione non crittografata
2. **Credenziali**: Password in chiaro
3. **Anti-Debug**: Bypassabile con tecniche moderne
4. **Serial**: Algoritmo di generazione debole

### Raccomandazioni

1. **Migrazione**: Porting a tecnologie moderne
2. **Sicurezza**: Implementazione HTTPS e crittografia
3. **API**: Utilizzo API Twitter ufficiali
4. **Architettura**: Ristrutturazione con pattern moderni

---

**Nota**: Questa documentazione è fornita per scopi educativi e di ricerca. Il software non dovrebbe essere utilizzato in produzione a causa delle limitazioni di sicurezza e compatibilità.
