# Convertitore Relazioni RTF -> DOCX/PDF

Script per convertire automaticamente le relazioni di calcolo generate da Sismicad (formato RTF) in DOCX e PDF, con prima pagina, intestazioni e sommario personalizzati.

## Requisiti

- **Python 3** (nessuna libreria esterna necessaria)
- **LibreOffice** installato in `C:\Program Files\LibreOffice\`

## File

| File                    | Descrizione                                      |
| ----------------------- | ------------------------------------------------ |
| `converti.bat`          | Doppio click per avviare                         |
| `converti_relazione.py` | Script principale                                |
| `config.example.json`   | Template configurazione (copiare in config.json) |
| `output/`               | Cartella con i DOCX e PDF generati               |

## Uso rapido

1. Metti i file `.rtf` nella stessa cartella dello script
2. Doppio click su `converti.bat`
3. Scegli il numero del file RTF dalla lista
4. Inserisci la descrizione (es. `Relazione di calcolo parte 1: corpo centrale`)
5. Lo script genera DOCX e PDF nella cartella `output/`
6. Puoi processare altri file o premere 0 per uscire

## Cosa fa lo script

Per ogni file scelto:

1. Converte l'RTF in DOCX tramite LibreOffice CLI
2. Rimuove la copertina originale di Sismicad
3. Inserisce una nuova prima pagina con:
   - Luogo e data (allineati a destra)
   - Oggetto (con etichetta in grassetto)
   - Committente (con etichetta in grassetto)
4. Filtra il sommario mantenendo solo i livelli 1 e 2
5. Corregge la formattazione del sommario (font e visibilita)
6. Inietta i bookmark mancanti per i riferimenti alle pagine nel sommario
7. Aggiorna le intestazioni (header) di tutte le pagine
8. Sostituisce il footer con solo il numero di pagina centrato
9. Genera il PDF con compressione immagini via LibreOffice UNO API

## Dettagli tecnici

### Manipolazione DOCX

Il DOCX viene manipolato direttamente a livello XML (zipfile + ElementTree), senza librerie esterne. Lo script gestisce:

- Rimozione/inserimento paragrafi in `document.xml`
- Modifica di `header1.xml`, `header2.xml` (intestazioni)
- Modifica di `footer1.xml`, `footer2.xml` (pie' di pagina)
- Filtraggio voci del sommario nell'SDT (Structured Document Tag)
- Correzione font invisibili ("0" -> "Arial") e rimozione tag `webHidden`
- Iniezione bookmark `_Toc*` per risolvere i campi PAGEREF del sommario

### Generazione PDF

Il PDF viene generato tramite LibreOffice UNO API (connessione via named pipe):

- Compressione immagini JPEG al 70%
- Risoluzione massima 150 DPI
- Risultato tipico: da ~50 MB (default) a ~2 MB

### Problema bookmark sommario

La conversione RTF->DOCX di LibreOffice non preserva i bookmark `_Toc*` che il sommario usa per i numeri di pagina. Lo script li rigenera automaticamente analizzando le voci del sommario e trovando i paragrafi heading corrispondenti nel documento.

## Configurazione

Copia `config.example.json` in `config.json` e modifica con i tuoi dati:

```json
{
    "luogo": "Roma",
    "data": "01/01/2026",
    "committente": "Sig. Mario Rossi",
    "oggetto_fisso": "Ristrutturazione edificio residenziale in Via Roma 1, Comune (PR) -",
    "intestazione_prefisso": "Ristrutturazione fabbricato -",
    "output_dir": "output"
}
```

| Campo                    | Cosa fa                                                   |
| ------------------------ | --------------------------------------------------------- |
| `luogo`                  | Citta nella prima pagina                                  |
| `data`                   | Data nella prima pagina                                   |
| `committente`            | Nome del committente                                      |
| `oggetto_fisso`          | Parte iniziale dell'oggetto, comune a tutti i file        |
| `intestazione_prefisso`  | Parte iniziale dell'intestazione, comune a tutti i file   |
| `output_dir`             | Cartella di output                                        |

## Come vengono costruiti oggetto e intestazione

L'unico dato che inserisci per ogni file e' la **descrizione** (es. `Relazione di calcolo parte 1: corpo centrale`). Lo script compone automaticamente:

- **Oggetto** = `oggetto_fisso` + descrizione
- **Intestazione** = `intestazione_prefisso` + descrizione

## Output

I file vengono salvati in `output/` con lo stesso nome del RTF:

```text
Relazione Predefinita.rtf  ->  output/Relazione Predefinita.docx
                               output/Relazione Predefinita.pdf
```
