"""
Estrae fatture elettroniche (FatturaElettronica v1.2) da uno ZIP
e le esporta in un XLSX flat: una riga per ogni DettaglioLinee,
con i dati di testata ripetuti su ogni riga.
"""

import zipfile
import xml.etree.ElementTree as ET
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import sys
import os
from datetime import datetime

NS = {"ns3": "http://ivaservizi.agenziaentrate.gov.it/docs/xsd/fatture/v1.2"}

COLONNE_NUMERICHE = {
    "ImportoTotale", "Quantita", "PrezzoUnitario", "PrezzoTotale",
    "AliquotaIVA", "Pagamento_Importo",
}

def to_num(s):
    """Converte stringa decimale in float; restituisce la stringa originale se non parsabile."""
    try:
        return float(s.replace(",", ".")) if s else ""
    except ValueError:
        return s

COLONNE = [
    # ── Documento ──────────────────────────────────────────────────────────────
    "TipoDocumento",
    "Numero",
    "Data",
    "Divisa",
    "ImportoTotale",
    # ── Cedente ────────────────────────────────────────────────────────────────
    "Cedente_PIVA",
    "Cedente_CF",
    "Cedente_Denominazione",
    "Cedente_Indirizzo",
    "Cedente_CAP",
    "Cedente_Comune",
    "Cedente_Provincia",
    "Cedente_Email",
    # ── Cliente ────────────────────────────────────────────────────────────────
    "Cliente_PIVA",
    "Cliente_CF",
    "Cliente_Denominazione",
    "Cliente_Indirizzo",
    "Cliente_CAP",
    "Cliente_Comune",
    "Cliente_Provincia",
    # ── Pagamento ──────────────────────────────────────────────────────────────
    "Pagamento_Modalita",
    "Pagamento_Scadenza",
    "Pagamento_Importo",
    "Pagamento_IBAN",
    "Pagamento_Istituto",
    # ── Riga ───────────────────────────────────────────────────────────────────
    "NumeroLinea",
    "CodiceArticolo",
    "Descrizione",
    "Quantita",
    "UnitaMisura",
    "PrezzoUnitario",
    "PrezzoTotale",
    "AliquotaIVA",
    "DataInizioPeriodo",
    "DataFinePeriodo",
    "RiferimentoAmministrazione",
    "RiferimentoTesto",
]


def tx(el, path):
    """Legge testo di un sotto-elemento provando con e senza namespace."""
    for pfx in ("", "ns3:"):
        p = "/".join(pfx + s for s in path.split("/"))
        node = el.find(p, NS)
        if node is None:
            node = el.find(path)          # fallback senza ns
        if node is not None and node.text:
            return node.text.strip()
    return ""


def find(el, path):
    node = el.find(path, NS)
    return node if node is not None else el.find(path)


def parse_fattura(root):
    hdr  = find(root, "FatturaElettronicaHeader")
    body = find(root, "FatturaElettronicaBody")

    ced = find(hdr,  "CedentePrestatore")
    cli = find(hdr,  "CessionarioCommittente")
    dg  = find(body, "DatiGenerali/DatiGeneraliDocumento")
    pag = find(body, "DatiPagamento/DettaglioPagamento")

    testata = {
        "TipoDocumento"        : tx(dg,  "TipoDocumento"),
        "Numero"               : tx(dg,  "Numero"),
        "Data"                 : tx(dg,  "Data"),
        "Divisa"               : tx(dg,  "Divisa"),
        "ImportoTotale"        : tx(dg,  "ImportoTotaleDocumento"),
        "Cedente_PIVA"         : tx(ced, "DatiAnagrafici/IdFiscaleIVA/IdCodice"),
        "Cedente_CF"           : tx(ced, "DatiAnagrafici/CodiceFiscale"),
        "Cedente_Denominazione": tx(ced, "DatiAnagrafici/Anagrafica/Denominazione"),
        "Cedente_Indirizzo"    : tx(ced, "Sede/Indirizzo"),
        "Cedente_CAP"          : tx(ced, "Sede/CAP"),
        "Cedente_Comune"       : tx(ced, "Sede/Comune"),
        "Cedente_Provincia"    : tx(ced, "Sede/Provincia"),
        "Cedente_Email"        : tx(ced, "Contatti/Email"),
        "Cliente_PIVA"         : tx(cli, "DatiAnagrafici/IdFiscaleIVA/IdCodice"),
        "Cliente_CF"           : tx(cli, "DatiAnagrafici/CodiceFiscale"),
        "Cliente_Denominazione": tx(cli, "DatiAnagrafici/Anagrafica/Denominazione"),
        "Cliente_Indirizzo"    : tx(cli, "Sede/Indirizzo"),
        "Cliente_CAP"          : tx(cli, "Sede/CAP"),
        "Cliente_Comune"       : tx(cli, "Sede/Comune"),
        "Cliente_Provincia"    : tx(cli, "Sede/Provincia"),
        "Pagamento_Modalita"   : tx(pag, "ModalitaPagamento")     if pag else "",
        "Pagamento_Scadenza"   : tx(pag, "DataScadenzaPagamento") if pag else "",
        "Pagamento_Importo"    : tx(pag, "ImportoPagamento")      if pag else "",
        "Pagamento_IBAN"       : tx(pag, "IBAN")                  if pag else "",
        "Pagamento_Istituto"   : tx(pag, "IstitutoFinanziario")   if pag else "",
    }

    righe = []
    linee = body.findall("DatiBeniServizi/DettaglioLinee", NS) or \
            body.findall("DatiBeniServizi/DettaglioLinee")

    for linea in linee:
        cod_el = find(linea, "CodiceArticolo")
        codice = tx(cod_el, "CodiceValore") if cod_el is not None else ""
        
        date_in = find(linea, "DataInizioPeriodo")
        date_fin = find(linea, "DataFinePeriodo")
        text_amm = find(linea, "RiferimentoAmministrazione")
        text_ref = find(linea, "AltriDatiGestionali/RiferimentoTesto")

        riga = {**testata,
            "NumeroLinea"  : tx(linea, "NumeroLinea"),
            "CodiceArticolo": codice,
            "Descrizione"  : tx(linea, "Descrizione"),
            "Quantita"     : to_num(tx(linea, "Quantita")),
            "UnitaMisura"  : tx(linea, "UnitaMisura"),
            "PrezzoUnitario": to_num(tx(linea, "PrezzoUnitario")),
            "PrezzoTotale" : to_num(tx(linea, "PrezzoTotale")),
            "AliquotaIVA"  : to_num(tx(linea, "AliquotaIVA")),
            "DataInizioPeriodo": datetime.strptime(tx(linea, "DataInizioPeriodo"), "%Y-%m-%d").date() if date_in is not None else "",
            "DataFinePeriodo":   datetime.strptime(tx(linea, "DataFinePeriodo"), "%Y-%m-%d").date() if date_fin is not None else "",
            "RiferimentoAmministrazione":   tx(linea, "RiferimentoAmministrazione") if text_amm is not None else "",
            "RiferimentoTesto":   tx(linea, "AltriDatiGestionali/RiferimentoTesto") if text_ref is not None else "",
            
        }
        # converti anche i campi numerici di testata
        for k in COLONNE_NUMERICHE:
            if k in riga and isinstance(riga[k], str):
                riga[k] = to_num(riga[k])
        righe.append([riga[c] for c in COLONNE])

    return righe


def stile_header(ws):
    fill = PatternFill("solid", fgColor="1F497D")
    font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def main(zip_path: str, output_xlsx: str = "fatture.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Fatture"
    ws.append(COLONNE)
    stile_header(ws)

    with zipfile.ZipFile(zip_path, "r") as z:
        xml_files = [n for n in z.namelist() if n.lower().endswith(".xml")]
        if not xml_files:
            print("⚠️  Nessun file XML trovato nello ZIP.")
            return

        print(f"📦 Trovati {len(xml_files)} file XML.")
        totale_righe = 0

        for nome in sorted(xml_files):
            try:
                with z.open(nome) as f:
                    root = ET.parse(f).getroot()
                righe = parse_fattura(root)
                for r in righe:
                    ws.append(r)
                totale_righe += len(righe)
                print(f"  ✅ {nome}  ({len(righe)} righe)")
            except Exception as e:
                print(f"  ❌ {nome}: {e}")

    # Formato numerico italiano (#.##0,00) sulle colonne numeriche
    FMT = '#.##0,00'
    num_idx = [i for i, c in enumerate(COLONNE) if c in COLONNE_NUMERICHE]
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for i in num_idx:
            cell = row[i]
            if isinstance(cell.value, float):
                cell.number_format = FMT

    # Auto-width
    for col in ws.columns:
        w = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(w + 2, 60)

    wb.save(output_xlsx)
    print(f"\n🎉 {totale_righe} righe totali → {output_xlsx}")


if __name__ == "__main__":
    # Percorsi relativi alla directory dello script (funziona con doppio clic)
    script_dir  = os.path.dirname(os.path.abspath(__file__))
    zip_input   = os.path.join(script_dir, "fatture-xml.zip")
    xlsx_output = os.path.join(script_dir, "FattureRicevute.xlsx")

    if not os.path.exists(zip_input):
        print(f"File non trovato: {zip_input}")
        input("\nPremi INVIO per chiudere...")
        sys.exit(1)

    main(zip_input, xlsx_output)
    input("\nPremi INVIO per chiudere...")