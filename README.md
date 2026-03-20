# xml2excel

Script Python che estrae fatture elettroniche italiane (formato FatturaPA v1.2) da un archivio ZIP e le esporta in un file Excel flat: **una riga per ogni linea di dettaglio**, con i dati di testata ripetuti.

## Cosa fa

- Legge tutti i file `.xml` contenuti in uno ZIP di fatture elettroniche
- Esegue il parsing del tracciato FatturaPA (namespace v1.2, con fallback senza namespace)
- Produce un unico file `.xlsx` con colonne per: dati documento, cedente, cliente, pagamento e dettaglio righe
- Applica formattazione automatica (header colorati, filtri, auto-width, formato numerico)

## Requisiti

- Python 3.7+
- [openpyxl](https://pypi.org/project/openpyxl/)

```bash
pip install openpyxl
```

## Utilizzo

1. Posiziona il file `fatture-xml.zip` nella stessa cartella dello script
2. Esegui:

```bash
python xml2excel_v1.py
```

Il file `FattureRicevute.xlsx` verrà generato nella stessa directory.

> Lo script funziona anche con doppio clic su Windows: cerca lo ZIP nella propria cartella e attende INVIO prima di chiudersi.
