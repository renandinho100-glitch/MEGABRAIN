import re
import unicodedata
import xml.etree.ElementTree as ET
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple
import openpyxl
import pandas as pd


EXPECTED_SHEETS = [
    "Contratos",
    "Diarias e Taxas",
    "Gasoterapia",
    "Taxas e Serviços",
    "Taxas de Equipamentos",
    "H. Médico e demais Prof.",
    "Exames e Testes",
    "Materiais e Medicamentos",
    "AR",
    "Pacote de Parto",
    "ECOCARDIOGRAMA",
]


def norm_text(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip().upper()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"\s+", " ", s)
    return s


def parse_cell_value(val: Any) -> Dict[str, Any]:
    """Separa valores numéricos, unidades (ex.: D, H, U, S, M, UN) e regras/textos."""
    if val is None or str(val).strip() == "":
        return {"raw": None, "kind": "empty", "number": None, "unit": None, "text": ""}

    if isinstance(val, (int, float)):
        num = float(val)
        return {
            "raw": val,
            "kind": "zero" if num == 0 else "number",
            "number": num,
            "unit": None,
            "text": str(val),
        }

    s = str(val).strip()
    s_clean = s.replace("R$", "").strip()

    # Ex.: "285,00 (D)" ou "15,00 (S)" ou "151,97 (12H))"
    m = re.match(r"^([0-9]+(?:[.,][0-9]+)?)\s*\(([^)]*)\)?$", s_clean)
    if m:
        num_str = m.group(1).replace(",", ".")
        try:
            num = float(num_str)
            unit = m.group(2).strip().upper()
            return {
                "raw": s,
                "kind": "zero" if num == 0 else "number_unit",
                "number": num,
                "unit": unit,
                "text": s,
            }
        except ValueError:
            pass

    # Número simples com vírgula ou ponto
    m_num = re.match(r"^[+-]?[0-9]+(?:[.,][0-9]+)?$", s_clean)
    if m_num:
        # Se tiver ponto e vírgula, trata vírgula como decimal
        if "," in s_clean:
            num_str = s_clean.replace(".", "").replace(",", ".")
        else:
            num_str = s_clean
        try:
            num = float(num_str)
            return {
                "raw": s,
                "kind": "zero" if num == 0 else "number",
                "number": num,
                "unit": None,
                "text": s,
            }
        except ValueError:
            pass

    upper = norm_text(s)
    if "NAO PAGA" in upper:
        kind = "not_paid"
    elif "INCLUSO NO PACOTE" in upper:
        kind = "included_in_package"
    elif "CONTA ABERTA" in upper:
        kind = "open_account"
    elif upper == "MATERIAL":
        kind = "material_rule"
    elif "A NEGOCIAR" in upper:
        kind = "to_negotiate"
    else:
        kind = "rule_text"

    return {"raw": s, "kind": kind, "number": None, "unit": None, "text": s}


def parse_system_codes(val: Any) -> List[str]:
    """Extrai códigos individuais de campos como '9, 50 E 53' ou '43 E 44'."""
    if val is None:
        return []
    s = str(val).upper()
    s = re.sub(r"\bE\b", ",", s)
    parts = [p.strip() for p in re.split(r"[,;/]+", s) if p.strip()]
    return parts


class ContractBrain:
    """Cérebro normativo do MEGABRAIN carregado a partir da BaseContrato."""

    def __init__(self, source_label: str, raw_sheets: Dict[str, List[List[Any]]]):
        self.source_label = source_label
        self.raw_sheets = raw_sheets
        self.contracts: List[Dict[str, Any]] = []
        self.convenios: List[str] = []
        self._by_convenio: Dict[str, Dict[str, Any]] = {}
        self._build_index()

    @classmethod
    def from_xlsx_bytes(cls, file_bytes: bytes, label: str = "BaseContrato.xlsx") -> "ContractBrain":
        import io
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        sheets: Dict[str, List[List[Any]]] = {}
        for name in wb.sheetnames:
            ws = wb[name]
            rows = []
            for r in range(1, ws.max_row + 1):
                rows.append([ws.cell(r, c).value for c in range(1, ws.max_column + 1)])
            sheets[name] = rows
        return cls(label, sheets)

    @classmethod
    def from_gsheet_api(cls, spreadsheet_id: str, service_account_info: Dict[str, Any], label: str = "Google Sheets API") -> "ContractBrain":
        import gspread
        from google.oauth2.service_account import Credentials

        scopes = ["https://www.googleapis.com/auth/spreadsheets.readonly"]
        creds = Credentials.from_service_account_info(service_account_info, scopes=scopes)
        gc = gspread.authorize(creds)
        sh = gc.open_by_key(spreadsheet_id)
        sheets: Dict[str, List[List[Any]]] = {}
        for ws in sh.worksheets():
            sheets[ws.title] = ws.get_all_values()
        return cls(label, sheets)

    def _get_or_init_conv(self, nome: str) -> Dict[str, Any]:
        clean = re.sub(r"\s+", " ", str(nome).strip())
        key = norm_text(clean)
        if key not in self._by_convenio:
            self._by_convenio[key] = {
                "nome": clean,
                "key": key,
                "contrato": {},
                "itens": [],  # lista de dicts com aba, item, codigo_tuss, valor_info
            }
            self.convenios.append(clean)
        return self._by_convenio[key]

    def resolve_convenio(self, query: str) -> Optional[Dict[str, Any]]:
        q = norm_text(query)
        if not q:
            return None
        if q in self._by_convenio:
            return self._by_convenio[q]
        # Busca parcial (ex.: "BRADESCO" casa com "BRADESCO EMPRESARIAL" ou "BRADESCO")
        for k, entry in self._by_convenio.items():
            if q in k or k in q:
                return entry
        return None

    def _build_index(self) -> None:
        # 1. Aba Contratos (1 linha por convênio)
        c_rows = self.raw_sheets.get("Contratos", [])
        if len(c_rows) > 1:
            headers = [str(h or "").strip() for h in c_rows[0]]
            for r in c_rows[1:]:
                if not any(x is not None and str(x).strip() != "" for x in r):
                    continue
                row_map = {headers[i]: r[i] if i < len(r) else None for i in range(len(headers))}
                nome = str(row_map.get("DESCRIÇÃO") or "").strip()
                if not nome:
                    continue
                entry = self._get_or_init_conv(nome)
                entry["contrato"] = {
                    "codigos_sistema": parse_system_codes(row_map.get("CÓDIGO NO SISTEMA")),
                    "codigos_sistema_raw": row_map.get("CÓDIGO NO SISTEMA"),
                    "registro_ans": row_map.get("REGISTRO DA ANS"),
                    "contrato_inicial": row_map.get("CONTRATO INICIAL"),
                    "vigencia_contrato": row_map.get("VIGÊNCIA DO CONTRATO"),
                    "aditivo_contrato": row_map.get("ADITIVO DE CONTRATO"),
                    "renovacao_tabela": row_map.get("RENOVAÇÃO DE TABELA"),
                    "status": row_map.get("STATUS"),
                    "distrato": row_map.get("DISTRATO DE CONTRATO"),
                    "ref_distrato": row_map.get("REFERÊNCIA DE ATENDIMENTO NO CASO DE DISTRATO"),
                    "acomodacao": row_map.get("PADRÃO DE ACOMODAÇÃO"),
                    "obj_consultorio": row_map.get("OBJETO DO CONTRATO: CONSULTÓRIO"),
                    "obj_ambulatorial": row_map.get("OBJETO DO CONTRATO: AMBULATORIAL"),
                    "obj_internacao": row_map.get("OBJETO DO CONTRATO: INTERNAÇÃO"),
                    "transporte": row_map.get("TRANSPORTE"),
                    "urgencia_emergencia": row_map.get("URGÊNCIA/EMERGÊNCIA"),
                }
                self.contracts.append(entry["contrato"] | {"convenio": entry["nome"]})

        # 2. Abas onde cada linha é um convênio e cada coluna (a partir da C) é um item/regra
        row_oriented_sheets = [
            "Gasoterapia",
            "Taxas e Serviços",
            "Taxas de Equipamentos",
            "Exames e Testes",
            "Materiais e Medicamentos",
        ]
        for sname in row_oriented_sheets:
            rows = self.raw_sheets.get(sname, [])
            if len(rows) < 2:
                continue
            headers = [re.sub(r"\s+", " ", str(h or "").strip()) for h in rows[0]]
            for r in rows[1:]:
                if not any(x is not None and str(x).strip() != "" for x in r):
                    continue
                nome = str(r[1]).strip() if len(r) > 1 and r[1] is not None else ""
                if not nome:
                    continue
                entry = self._get_or_init_conv(nome)
                for col_idx in range(2, len(headers)):
                    col_name = headers[col_idx]
                    if not col_name:
                        continue
                    cell_val = r[col_idx] if col_idx < len(r) else None
                    if cell_val is None or str(cell_val).strip() == "":
                        continue
                    codes_in_header = re.findall(r"\b\d{6,8}\b", col_name)
                    entry["itens"].append({
                        "aba": sname,
                        "item": col_name,
                        "codigos_tuss": codes_in_header,
                        "info": parse_cell_value(cell_val),
                    })

        # 3. Abas matriciais: itens nas linhas, convênios nas colunas
        # 3a. Diarias e Taxas e H. Médico e demais Prof. (col A = DESCRIÇÃO, col B..AE = convênios)
        for sname in ["Diarias e Taxas", "H. Médico e demais Prof."]:
            rows = self.raw_sheets.get(sname, [])
            if len(rows) < 2:
                continue
            conv_cols = [re.sub(r"\s+", " ", str(h or "").strip()) for h in rows[0]]
            for r in rows[1:]:
                if not r or r[0] is None or str(r[0]).strip() == "":
                    continue
                item_desc = re.sub(r"\s+", " ", str(r[0]).strip())
                if norm_text(item_desc) == "TAXAS EM CENTRO CIRURGICO E DE SALA":
                    continue
                for col_idx in range(1, len(conv_cols)):
                    conv_name = conv_cols[col_idx]
                    if not conv_name:
                        continue
                    cell_val = r[col_idx] if col_idx < len(r) else None
                    if cell_val is None or str(cell_val).strip() == "":
                        continue
                    entry = self._get_or_init_conv(conv_name)
                    entry["itens"].append({
                        "aba": sname,
                        "item": item_desc,
                        "codigos_tuss": re.findall(r"\b\d{6,8}\b", item_desc),
                        "info": parse_cell_value(cell_val),
                    })

        # 3b. ECOCARDIOGRAMA (col A = código sistema, col B = descrição c/ TUSS, col C..AI = convênios)
        eco_rows = self.raw_sheets.get("ECOCARDIOGRAMA", [])
        if len(eco_rows) > 1:
            eco_cols = [re.sub(r"\s+", " ", str(h or "").strip()) for h in eco_rows[0]]
            for r in eco_rows[1:]:
                if not r:
                    continue
                cod_sys = str(r[0]).strip() if len(r) > 0 and r[0] is not None else ""
                desc = re.sub(r"\s+", " ", str(r[1]).strip()) if len(r) > 1 and r[1] is not None else ""
                if not desc and not cod_sys:
                    continue
                tuss_codes = re.findall(r"\b\d{8}\b", desc)
                if cod_sys and cod_sys not in tuss_codes:
                    tuss_codes.append(cod_sys)
                for col_idx in range(2, len(eco_cols)):
                    conv_name = eco_cols[col_idx]
                    if not conv_name:
                        continue
                    cell_val = r[col_idx] if col_idx < len(r) else None
                    if cell_val is None or str(cell_val).strip() == "":
                        continue
                    entry = self._get_or_init_conv(conv_name)
                    entry["itens"].append({
                        "aba": "ECOCARDIOGRAMA",
                        "item": f"{desc} [{cod_sys}]" if cod_sys else desc,
                        "codigos_tuss": tuss_codes,
                        "info": parse_cell_value(cell_val),
                    })

        # 4. Abas AR e Pacote de Parto (col A = CONVÊNIO, colunas seguintes = pacotes/regras)
        for sname in ["AR", "Pacote de Parto"]:
            rows = self.raw_sheets.get(sname, [])
            if len(rows) < 2:
                continue
            headers = [re.sub(r"\s+", " ", str(h or "").strip()) for h in rows[0]]
            for r in rows[1:]:
                if not r or r[0] is None or str(r[0]).strip() == "":
                    continue
                conv_name = re.sub(r"\s+", " ", str(r[0]).strip())
                entry = self._get_or_init_conv(conv_name)
                for col_idx in range(1, len(headers)):
                    col_name = headers[col_idx]
                    if not col_name:
                        continue
                    if norm_text(col_name) in {"CODIGOS", "CODIGO PARA AUTORIZACAO", "LANCAMENTO NO SISTEMA CONSULTA DE URGENCIA", "CODIGO DO PACOTE DE SISTEMA", "CODIGO PARA LANCAMENTO NO SISTEMA", "CODIGO"}:
                        continue
                    cell_val = r[col_idx] if col_idx < len(r) else None
                    if cell_val is None or str(cell_val).strip() == "":
                        continue
                    entry["itens"].append({
                        "aba": sname,
                        "item": col_name,
                        "codigos_tuss": [],
                        "info": parse_cell_value(cell_val),
                    })

    def get_summary_counts(self) -> Dict[str, int]:
        total_rules = sum(len(e["itens"]) for e in self._by_convenio.values())
        loaded_sheets = sum(1 for s in EXPECTED_SHEETS if s in self.raw_sheets)
        return {
            "convenios": len(self.convenios),
            "abas_carregadas": loaded_sheets,
            "abas_esperadas": len(EXPECTED_SHEETS),
            "regras_indexadas": total_rules,
        }

    def match_item(self, convenio_query: str, codigo: str = "", descricao: str = "", valor_cobrado: Optional[float] = None) -> Dict[str, Any]:
        entry = self.resolve_convenio(convenio_query)
        if not entry:
            return {
                "status": "SEM_CONVENIO",
                "risco": "ALTO",
                "motivo": f"Convênio '{convenio_query}' não localizado na BaseContrato.",
                "referencia": None,
                "impacto_estimado": valor_cobrado or 0.0,
            }

        q_cod = re.sub(r"\D", "", str(codigo or ""))
        q_desc = norm_text(descricao)

        best_match = None
        for it in entry["itens"]:
            if q_cod and any(q_cod == re.sub(r"\D", "", c) for c in it["codigos_tuss"]):
                best_match = it
                break
            item_norm = norm_text(it["item"])
            if q_desc and (q_desc in item_norm or item_norm in q_desc):
                best_match = it
                break

        if not best_match and q_desc:
            tokens = [t for t in q_desc.split() if len(t) >= 4]
            best_score = 0
            for it in entry["itens"]:
                item_norm = norm_text(it["item"])
                score = sum(1 for t in tokens if t in item_norm)
                if score > best_score:
                    best_score = score
                    best_match = it
            if best_score == 0:
                best_match = None

        if not best_match:
            return {
                "status": "NAO_MAPEADO",
                "risco": "MEDIO",
                "motivo": f"Item '{descricao or codigo}' sem correspondência direta na base de {entry['nome']}. Conferir contrato/aditivo/tabela externa.",
                "referencia": None,
                "impacto_estimado": valor_cobrado or 0.0,
            }

        info = best_match["info"]
        kind = info["kind"]
        ref_str = info["raw"]

        if kind == "not_paid":
            return {
                "status": "RISCO_NAO_PAGA",
                "risco": "ALTO",
                "motivo": f"Marcado como 'NÃO PAGA' em {best_match['aba']} ({best_match['item']}) para {entry['nome']}.",
                "referencia": ref_str,
                "impacto_estimado": valor_cobrado or 0.0,
            }

        if kind == "included_in_package":
            return {
                "status": "RISCO_PACOTE",
                "risco": "ALTO",
                "motivo": f"Marcado como 'INCLUSO NO PACOTE DE PARTO' em {best_match['aba']} para {entry['nome']}. Evitar cobrança avulsa se já houver pacote.",
                "referencia": ref_str,
                "impacto_estimado": valor_cobrado or 0.0,
            }

        if kind == "zero":
            return {
                "status": "RISCO_ZERADO",
                "risco": "MEDIO",
                "motivo": f"Valor registrado como 0 em {best_match['aba']} ({best_match['item']}) para {entry['nome']}.",
                "referencia": ref_str,
                "impacto_estimado": valor_cobrado or 0.0,
            }

        if kind in {"number", "number_unit"} and info["number"] is not None:
            ref_val = info["number"]
            unit_note = f" (Unidade na base: {info['unit']})" if info.get("unit") else ""
            if valor_cobrado is not None and abs(valor_cobrado - ref_val) > 0.01:
                diff = valor_cobrado - ref_val
                return {
                    "status": "DIVERGENCIA_VALOR",
                    "risco": "ALTO" if diff > 0 else "MEDIO",
                    "motivo": (
                        f"Cobrado R$ {valor_cobrado:,.2f} vs. referência R$ {ref_val:,.2f}{unit_note} "
                        f"em {best_match['aba']} ({best_match['item']}). Diferença: R$ {diff:+,.2f}."
                    ),
                    "referencia": ref_str,
                    "impacto_estimado": max(0.0, diff),
                }
            return {
                "status": "CONFORME",
                "risco": "BAIXO",
                "motivo": f"Alinhado à base ({best_match['aba']} — {best_match['item']}){unit_note}.",
                "referencia": ref_str,
                "impacto_estimado": 0.0,
            }

        # Regra textual (SIMPRO, BRASÍNDICE, NF + %, CBHPM, CONTA ABERTA, MATERIAL, etc.)
        return {
            "status": "CONFERIR_REGRA",
            "risco": "MEDIO",
            "motivo": f"Regra em {best_match['aba']} ({best_match['item']}): '{ref_str}'. Validar aplicação, tabela vigente ou NF.",
            "referencia": ref_str,
            "impacto_estimado": 0.0,
        }


def parse_xml_tiss_items(xml_bytes: bytes) -> List[Dict[str, Any]]:
    """Extrai itens básicos de um XML TISS para auditoria item por item."""
    root = ET.fromstring(xml_bytes)
    items: List[Dict[str, Any]] = []

    def local_name(tag: str) -> str:
        return tag.split("}")[-1].lower() if "}" in tag else tag.lower()

    for elem in root.iter():
        lname = local_name(elem.tag)
        if "procedimentoexecutado" in lname or "itemguia" in lname or "outrasdespesas" in lname:
            codigo = ""
            descricao = ""
            qtd = 1.0
            vl_total = None
            vl_unit = None

            for child in elem.iter():
                cl = local_name(child.tag)
                txt = (child.text or "").strip()
                if not txt:
                    continue
                if cl in {"codigoprocedimento", "codigoitem", "codigo"} and not codigo:
                    codigo = txt
                elif cl in {"descricaoprocedimento", "descricaoitem", "descricao"} and not descricao:
                    descricao = txt
                elif cl in {"quantidadeexecutada", "quantidade", "qtd"}:
                    try:
                        qtd = float(txt.replace(",", "."))
                    except ValueError:
                        pass
                elif cl in {"valortotal", "vlrtotal", "valoritem"}:
                    try:
                        vl_total = float(txt.replace(",", "."))
                    except ValueError:
                        pass
                elif cl in {"valorunitario", "vlrunitario"}:
                    try:
                        vl_unit = float(txt.replace(",", "."))
                    except ValueError:
                        pass

            if vl_unit is None and vl_total is not None and qtd > 0:
                vl_unit = vl_total / qtd

            if codigo or descricao or vl_unit is not None:
                items.append({
                    "codigo": codigo,
                    "descricao": descricao or f"Item {codigo}",
                    "quantidade": qtd,
                    "valor_unitario": vl_unit,
                    "valor_total": vl_total if vl_total is not None else (vl_unit * qtd if vl_unit is not None else None),
                })

    return items
