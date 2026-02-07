# Changelog

## v1.0 - 07/02/2026

### Prima versione funzionante

- Conversione RTF -> DOCX tramite LibreOffice CLI
- Rimozione copertina Sismicad e inserimento prima pagina personalizzata (luogo, data, oggetto, committente)
- Modifica intestazioni (header) con testo personalizzato
- Sostituzione footer con solo numero di pagina centrato
- Filtraggio sommario a livelli 1 e 2
- Correzione font invisibili ("0" -> "Arial") e rimozione tag `webHidden` nel sommario
- Iniezione bookmark `_Toc*` per risolvere i numeri di pagina nel sommario (persi durante conversione RTF->DOCX)
- Generazione PDF con compressione immagini via LibreOffice UNO API (da ~50 MB a ~2 MB)
- Connessione UNO via named pipe con kill processi residui e pipe name univoco
- Scrittura PDF su file temporaneo per evitare errori su file bloccati
- Fallback a conversione PDF semplice in caso di errore UNO
- Menu interattivo per selezione file RTF e inserimento descrizione
- Configurazione dati fissi tramite `config.json`
- File `converti.bat` per avvio rapido

### Problemi risolti durante lo sviluppo

- python-docx non installabile (lxml non compila in MSYS2) -> manipolazione XML diretta con stdlib
- Font "0" rendeva il sommario invisibile nel PDF
- Tag `webHidden` nascondeva il testo del sommario
- PDF di ~50 MB dal default LibreOffice -> compressione UNO a ~2 MB
- Bookmark `_Toc*` persi nella conversione RTF->DOCX -> iniezione automatica
- Connessione UNO via socket instabile su Windows -> migrazione a named pipe
- `storeToURL` falliva su file esistenti -> scrittura su temp + rename
- Processi LibreOffice residui bloccavano nuove connessioni -> kill automatico
- `getDocumentIndexes()` restituiva 0 per TOC OOXML SDT -> approccio bookmark injection
