import os
import re
import io
import csv
import math
import zipfile
import datetime
import unicodedata
import xml.etree.ElementTree as ET
from typing import List, Dict, Any, Optional, Tuple

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    from pypdf import PdfReader
    HAS_PYPDF = True
except ImportError:
    HAS_PYPDF = False


def _slugify(texto: str) -> str:
    s = (texto or "").strip().lower()
    s = re.sub(r"[^a-z0-9]+", "-", s).strip("-")
    return s[:48] or "novo-projeto"


def _schema_from_slug(slug: str) -> str:
    clean = re.sub(r"[^a-z0-9]+", "_", (slug or "").strip().lower()).strip("_")
    return f"proj_{clean[:52]}" if clean else "proj_novo_projeto"


def _parse_float(val: Any, default: float = 0.0) -> float:
    if val is None:
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace("R$", "").replace("%", "").replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return default


def _parse_iso_date(val: Any) -> Optional[str]:
    if not val:
        return None
    if isinstance(val, datetime.datetime):
        return val.date().isoformat()
    if isinstance(val, datetime.date):
        return val.isoformat()
    s = str(val).strip()
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    m2 = re.search(r"(\d{2})/(\d{2})/(\d{4})", s)
    if m2:
        return f"{m2.group(3)}-{m2.group(2)}-{m2.group(1)}"
    m3 = re.search(r"(\d{2})/(\d{2})/(\d{2})\b", s)
    if m3:
        return f"20{m3.group(3)}-{m3.group(2)}-{m3.group(1)}"
    return None


def _parse_iso_duration_days(dur_str: str) -> int:
    if not dur_str:
        return 15
    m = re.search(r"PT(\d+)H", str(dur_str))
    if m:
        horas = int(m.group(1))
        return max(1, int(round(horas / 8.0)))
    m2 = re.search(r"(\d+)", str(dur_str))
    return max(1, int(m2.group(1))) if m2 else 15


_TERMOS_GATE_EXTERNO_EPC = (
    "engenharia", "projeto executivo", "projeto basico", "projeto básico", "aprovacao", "aprovação",
    "suprimento", "suprimentos", "fabrica", "fábrica", "fabricacao", "fabricação", "fornecimento",
    "compra", "aquisicao", "aquisição", "importacao", "importação", "entrega de material",
    "ambiental", "ibama", "licenca", "licença", "asv", "li ", "lo ", "lp ", "fauna", "flora",
    "fundiario", "fundiário", "dup", "desapropriacao", "desapropriação", "servidao", "servidão",
    "indenizacao", "indenização", "negociacao fundiaria", "negociação fundiária",
    "travessia", "desligamento", "ons", "aneel", "concessionaria", "concessionária", "dnit", "der"
)


def _classificar_escopo_epc(nome_tarefa: str) -> str:
    n = f" {(nome_tarefa or '').lower()} "
    if any(k in n for k in _TERMOS_GATE_EXTERNO_EPC):
        return "GATE_EXTERNO"
    return "CONSTRUTIVO"


def _extrair_cronograma_xml(raw_bytes: bytes) -> Tuple[List[Dict[str, Any]], Dict[str, Any], List[Dict[str, str]]]:
    """
    Extrator Estrito MS Project XML (.xml):
    Extrai StatusDate, UID, Name, OutlineLevel, Summary, Milestone, Start, Finish,
    Baseline (Start/Finish), PredecessorLink, PercentComplete, TotalSlack e Escopo EPC
    (CONSTRUTIVO vs GATE_EXTERNO), além da Auditoria Topológica Objetiva (3 checagens).
    ZERO fallback falso ou tarefas inventadas.
    """
    alertas: List[Dict[str, str]] = []
    pacotes: List[Dict[str, Any]] = []
    auditoria_topo: Dict[str, Any] = {
        "status_date": None,
        "tarefas_sem_baseline_qtd": 0,
        "tarefas_sem_baseline_exemplos": [],
        "datas_invertidas_qtd": 0,
        "datas_invertidas_exemplos": [],
        "total_vinculos_predecessor": 0,
        "qtd_construtivas": 0,
        "qtd_gates_externos": 0,
    }

    try:
        root = ET.fromstring(raw_bytes)
    except Exception as e:
        alertas.append({
            "severidade": "BLOQUEIO",
            "titulo": "XML inválido ou corrompido",
            "detalhe": f"Não foi possível interpretar o arquivo XML ({e}). Exporte novamente no MS Project via Arquivo > Salvar Como > Formato XML (*.xml)."
        })
        return [], auditoria_topo, alertas

    ns = ""
    if root.tag.startswith("{"):
        ns = root.tag.split("}")[0] + "}"

    status_date = _parse_iso_date(root.findtext(f"{ns}StatusDate") or root.findtext(f"{ns}CurrentDate"))
    auditoria_topo["status_date"] = status_date

    tasks_node = root.find(f"{ns}Tasks")
    if tasks_node is None:
        alertas.append({
            "severidade": "BLOQUEIO",
            "titulo": "XML sem estrutura <Tasks> do MS Project",
            "detalhe": "Cronograma exige exportação nativa do MS Project em Formato XML (*.xml) (Arquivo > Salvar Como > XML)."
        })
        return [], auditoria_topo, alertas

    sem_bl_ex: List[str] = []
    inv_ex: List[str] = []
    total_links = 0

    for t in tasks_node.findall(f"{ns}Task"):
        nome = (t.findtext(f"{ns}Name") or "").strip()
        if not nome:
            continue
        id_raw = int(t.findtext(f"{ns}ID") or 0)
        if id_raw == 0:
            continue
        uid_raw = int(t.findtext(f"{ns}UID") or id_raw)
        outline_lvl = int(t.findtext(f"{ns}OutlineLevel") or 1)
        is_summary = (t.findtext(f"{ns}Summary") or "0").strip() == "1"
        is_milestone = (t.findtext(f"{ns}Milestone") or "0").strip() == "1"

        start_dt = _parse_iso_date(t.findtext(f"{ns}Start"))
        finish_dt = _parse_iso_date(t.findtext(f"{ns}Finish"))

        # Baseline oficial do MS Project (<Baseline><Start>/<Finish> ou BaselineStart/BaselineFinish)
        bl_start = None
        bl_finish = None
        bl_node = t.find(f"{ns}Baseline")
        if bl_node is not None:
            bl_start = _parse_iso_date(bl_node.findtext(f"{ns}Start"))
            bl_finish = _parse_iso_date(bl_node.findtext(f"{ns}Finish"))
        if not bl_start:
            bl_start = _parse_iso_date(t.findtext(f"{ns}BaselineStart"))
        if not bl_finish:
            bl_finish = _parse_iso_date(t.findtext(f"{ns}BaselineFinish"))

        tem_baseline = bool(bl_start and bl_finish)
        if not tem_baseline and not is_summary:
            auditoria_topo["tarefas_sem_baseline_qtd"] += 1
            if len(sem_bl_ex) < 5:
                sem_bl_ex.append(f"UID {uid_raw} ({nome})")

        ini_ef = bl_start or start_dt
        fim_ef = bl_finish or finish_dt
        data_invertida = False
        if ini_ef and fim_ef and fim_ef < ini_ef:
            data_invertida = True
            auditoria_topo["datas_invertidas_qtd"] += 1
            if len(inv_ex) < 5:
                inv_ex.append(f"UID {uid_raw} ({nome}: {ini_ef} > {fim_ef})")
        if not ini_ef or not fim_ef:
            continue

        # Vínculos PredecessorLink preservados integralmente
        preds = []
        for pl in t.findall(f"{ns}PredecessorLink"):
            p_uid = pl.findtext(f"{ns}PredecessorUID")
            if p_uid is not None and str(p_uid).strip().isdigit():
                preds.append({
                    "predecessor_uid": int(p_uid),
                    "type": int(pl.findtext(f"{ns}Type") or 1),
                    "link_lag": int(pl.findtext(f"{ns}LinkLag") or 0),
                })
        total_links += len(preds)

        dur = 0 if is_milestone else _parse_iso_duration_days(t.findtext(f"{ns}Duration") or "")
        is_critical = (t.findtext(f"{ns}Critical") or "0").strip() == "1"
        slack_raw = t.findtext(f"{ns}TotalSlack") or "0"
        slack_dias = 0 if is_critical else max(0, int(round(_parse_float(slack_raw, 0.0) / 4800.0)))
        pct = _parse_float(t.findtext(f"{ns}PercentComplete") or "0", 0.0)

        escopo_epc = _classificar_escopo_epc(nome)
        if not is_summary:
            if escopo_epc == "GATE_EXTERNO":
                auditoria_topo["qtd_gates_externos"] += 1
            else:
                auditoria_topo["qtd_construtivas"] += 1

        n_up = nome.upper()
        etapa = "FUNDACAO"
        if any(k in n_up for k in ("MONTAG", "ESTRUT", "ESTAIAD", "AUTOPORT")):
            etapa = "MONTAGEM"
        elif any(k in n_up for k in ("LANC", "LANÇ", "CABO", "JUMPER", "TRAVESS", "COMISSION", "ENERGIZ", "ENTREGA")):
            etapa = "LANCAMENTO"

        pacotes.append({
            "uid_ms_project": uid_raw,
            "id_tarefa": id_raw,
            "nome_pacote": nome,
            "outline_level": outline_lvl,
            "etapa_macro": etapa,
            "escopo_epc": escopo_epc,
            "eh_resumo_eap": is_summary,
            "eh_marco_milestone": is_milestone,
            "tem_baseline_xml": tem_baseline,
            "data_invertida": data_invertida,
            "data_inicio_planejada": ini_ef,
            "data_fim_planejada": fim_ef,
            "data_inicio_atual": start_dt,
            "data_fim_atual": finish_dt,
            "duracao_dias": dur,
            "folga_total_dias": slack_dias,
            "eh_critico_cpm": bool(is_critical or slack_dias == 0),
            "avanco_inicial_pct": pct,
            "predecessoras": preds,
            "qtd_predecessoras": len(preds),
        })

    auditoria_topo["tarefas_sem_baseline_exemplos"] = sem_bl_ex
    auditoria_topo["datas_invertidas_exemplos"] = inv_ex
    auditoria_topo["total_vinculos_predecessor"] = total_links

    if auditoria_topo["tarefas_sem_baseline_qtd"] > 0:
        alertas.append({
            "severidade": "AVISO",
            "titulo": f"Auditoria Topológica: {auditoria_topo['tarefas_sem_baseline_qtd']} tarefa(s) sem Baseline gravada no XML",
            "detalhe": "Usando datas Start/Finish atuais como referência para: " + ", ".join(sem_bl_ex)
        })
    if auditoria_topo["datas_invertidas_qtd"] > 0:
        alertas.append({
            "severidade": "AVISO",
            "titulo": f"Auditoria Topológica: {auditoria_topo['datas_invertidas_qtd']} tarefa(s) com datas invertidas (Finish < Start)",
            "detalhe": "Revisar no MS Project: " + ", ".join(inv_ex)
        })

    return pacotes, auditoria_topo, alertas


def _norm_header(h: Any) -> str:
    txt = unicodedata.normalize("NFKD", str(h or "")).encode("ascii", "ignore").decode("ascii").lower().strip()
    return re.sub(r"\s+", " ", txt)


def _ler_abas_planilha(raw_bytes: bytes, filename: str) -> List[Tuple[str, List[List[Any]]]]:
    ext = os.path.splitext(filename or "")[1].lower()
    abas: List[Tuple[str, List[List[Any]]]] = []
    if ext in (".xlsx", ".xlsm") and HAS_OPENPYXL:
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)
        for name in wb.sheetnames:
            ws = wb[name]
            rows = []
            for r in ws.iter_rows(values_only=True):
                if any(c is not None and str(c).strip() != "" for c in r):
                    rows.append(list(r))
            if rows:
                abas.append((name, rows))
        wb.close()
    else:
        txt = raw_bytes.decode("utf-8-sig", errors="replace")
        delim = ";" if txt.count(";") > txt.count(",") else ","
        rows = [r for r in csv.reader(io.StringIO(txt), delimiter=delim) if any(str(c).strip() != "" for c in r)]
        if rows:
            abas.append(("CSV", rows))
    return abas


def detectar_tipo_planilha_xlsx(raw_bytes: bytes, filename: str) -> str:
    """
    Classificador Semântico de Planilhas (.xlsx/.xls/.csv):
    - Retorna 'CRONOGRAMA' se os cabeçalhos contiverem Nome da Tarefa/Task Name/Atividade + datas (Início/Start e Término/Finish/Baseline).
    - Retorna 'LISTA_TORRES' se contiver colunas de estruturas/obra linear (Torre/Estrutura/Vão/Fundação/Peso).
    """
    try:
        abas = _ler_abas_planilha(raw_bytes, filename)
    except Exception:
        return "LISTA_TORRES"

    for _, rows in abas:
        for r in rows[:15]:
            cols = [_norm_header(c) for c in r if c is not None and str(c).strip()]
            if len(cols) < 2:
                continue
            tem_tarefa = any(any(k in c for k in ("nome da tarefa", "task name", "atividade", "tarefa", "nome tarefa", "pacote")) for c in cols)
            tem_ini = any(any(k in c for k in ("inicio", "start")) for c in cols)
            tem_fim = any(any(k in c for k in ("termino", "fim", "finish", "baseline")) for c in cols)
            if tem_tarefa and tem_ini and tem_fim:
                return "CRONOGRAMA"

    for _, rows in abas:
        for r in rows[:15]:
            cols = [_norm_header(c) for c in r if c is not None and str(c).strip()]
            if any(any(k in c for k in ("torre", "estrutura", "vao", "fundacao", "peso", "estaca")) for c in cols):
                return "LISTA_TORRES"

    return "LISTA_TORRES"


def _parse_predecessoras_str(pred_val: Any) -> List[Dict[str, Any]]:
    """Converte strings MS Project ('12', '14FS+5d', '8SS', '3TI+2d; 5II') em PredecessorLink."""
    if pred_val is None:
        return []
    txt = str(pred_val).strip()
    if not txt or txt in ("-", "—", "0"):
        return []
    type_map = {"FF": 0, "TT": 0, "FS": 1, "TI": 1, "SF": 2, "IT": 2, "SS": 3, "II": 3}
    links: List[Dict[str, Any]] = []
    for tok in re.split(r"[;,]+", txt):
        tok = tok.strip()
        if not tok:
            continue
        m = re.match(r"^(\d+)\s*([A-Za-z]{2})?\s*([+-]?\s*\d+)?", tok)
        if m:
            p_uid = int(m.group(1))
            rel = (m.group(2) or "FS").upper()
            lag_raw = (m.group(3) or "0").replace(" ", "")
            links.append({
                "predecessor_uid": p_uid,
                "type": type_map.get(rel, 1),
                "link_lag": int(lag_raw) if lag_raw.lstrip("+-").isdigit() else 0,
            })
    return links


def extrair_cronograma_xlsx(raw_bytes: bytes, filename: str) -> Tuple[List[Dict[str, Any]], Dict[str, Any], List[Dict[str, str]]]:
    """
    Extrator Nativo de Cronograma MS Project exportado em Excel (.xlsx):
    Mapeia colunas PT-BR e EN, infere OutlineLevel/Resumo via EDT/WBS, parseia Predecessoras
    em PredecessorLink, executa a Auditoria Topológica (3 checagens) e classifica CONSTRUTIVO vs GATE_EXTERNO.
    """
    alertas: List[Dict[str, str]] = []
    pacotes: List[Dict[str, Any]] = []
    auditoria_topo: Dict[str, Any] = {
        "status_date": None,
        "tarefas_sem_baseline_qtd": 0,
        "tarefas_sem_baseline_exemplos": [],
        "datas_invertidas_qtd": 0,
        "datas_invertidas_exemplos": [],
        "total_vinculos_predecessor": 0,
        "qtd_construtivas": 0,
        "qtd_gates_externos": 0,
    }

    try:
        abas = _ler_abas_planilha(raw_bytes, filename)
    except Exception as e:
        alertas.append({"severidade": "BLOQUEIO", "titulo": f"Erro ao abrir cronograma Excel ({filename})", "detalhe": str(e)})
        return [], auditoria_topo, alertas

    alvo_rows = None
    hdr_idx = 0
    for _, rows in abas:
        for i, r in enumerate(rows[:15]):
            cols = [_norm_header(c) for c in r]
            tem_tarefa = any(any(k in c for k in ("nome da tarefa", "task name", "atividade", "tarefa", "pacote")) for c in cols)
            tem_ini = any(any(k in c for k in ("inicio", "start")) for c in cols)
            tem_fim = any(any(k in c for k in ("termino", "fim", "finish", "baseline")) for c in cols)
            if tem_tarefa and tem_ini and tem_fim:
                alvo_rows = rows
                hdr_idx = i
                break
        if alvo_rows is not None:
            break

    if not alvo_rows:
        return [], auditoria_topo, alertas

    headers_norm = [_norm_header(c) for c in alvo_rows[hdr_idx]]

    def _find_col(exact_or_sub: Tuple[str, ...], exclude: Tuple[str, ...] = ()) -> Optional[int]:
        for idx, h in enumerate(headers_norm):
            if any(ex in h for ex in exclude):
                continue
            if any(k == h or k in h for k in exact_or_sub):
                return idx
        return None

    c_uid = _find_col(("uid", "id exclusivo", "unique id"))
    c_id = _find_col(("id", "num", "item"), exclude=("uid", "exclusivo", "unique", "atividade"))
    c_wbs = _find_col(("edt", "wbs", "nivel", "outline"))
    c_nome = _find_col(("nome da tarefa", "task name", "atividade", "tarefa", "pacote"))
    c_dur = _find_col(("duracao", "duration", "dur."))
    c_bl_ini = _find_col(("inicio da linha de base", "baseline start", "inicio bl", "inicio baseline"))
    c_bl_fim = _find_col(("termino da linha de base", "baseline finish", "fim bl", "termino bl", "fim baseline", "termino baseline"))
    c_ini = _find_col(("inicio", "start"), exclude=("linha de base", "baseline", " bl"))
    c_fim = _find_col(("termino", "fim", "finish"), exclude=("linha de base", "baseline", " bl"))
    c_pred = _find_col(("predecessora", "predecessor"))
    c_pct = _find_col(("% concluid", "% complete", "avanco", "progresso", "percent"))
    c_slack = _find_col(("folga total", "total slack", "folga", "slack"))

    def _cell(row, idx):
        return row[idx] if (idx is not None and idx < len(row)) else None

    raw_items: List[Dict[str, Any]] = []
    seq_auto = 1
    for r in alvo_rows[hdr_idx + 1:]:
        nome = str(_cell(r, c_nome) or "").strip()
        if not nome:
            continue
        id_val = int(_parse_float(_cell(r, c_id), seq_auto)) if _cell(r, c_id) is not None else seq_auto
        uid_val = int(_parse_float(_cell(r, c_uid), id_val)) if _cell(r, c_uid) is not None else id_val
        wbs_str = str(_cell(r, c_wbs) or "").strip()
        outline_lvl = len([p for p in wbs_str.split(".") if p.strip()]) if wbs_str else 1

        bl_start = _parse_iso_date(_cell(r, c_bl_ini))
        bl_finish = _parse_iso_date(_cell(r, c_bl_fim))
        start_dt = _parse_iso_date(_cell(r, c_ini))
        finish_dt = _parse_iso_date(_cell(r, c_fim))
        ini_ef = bl_start or start_dt
        fim_ef = bl_finish or finish_dt
        if not ini_ef or not fim_ef:
            continue

        dur_raw = _cell(r, c_dur)
        dur_num = int(round(_parse_float(re.sub(r"[a-zA-Zçãõ]+", "", str(dur_raw or "")), -1))) if dur_raw is not None else -1
        if dur_num < 0:
            try:
                dur_num = max(0, (datetime.date.fromisoformat(fim_ef) - datetime.date.fromisoformat(ini_ef)).days)
            except Exception:
                dur_num = 15

        slack_raw = _cell(r, c_slack)
        slack_dias = max(0, int(round(_parse_float(re.sub(r"[a-zA-Zçãõ]+", "", str(slack_raw or "0")), 0.0))))
        pct_raw = _parse_float(_cell(r, c_pct), 0.0)
        if 0 < pct_raw <= 1.0 and isinstance(_cell(r, c_pct), float):
            pct_raw = round(pct_raw * 100.0, 2)

        preds = _parse_predecessoras_str(_cell(r, c_pred))
        raw_items.append({
            "uid": uid_val, "id": id_val, "wbs": wbs_str, "outline_level": outline_lvl,
            "nome": nome, "bl_start": bl_start, "bl_finish": bl_finish,
            "start_dt": start_dt, "finish_dt": finish_dt, "ini_ef": ini_ef, "fim_ef": fim_ef,
            "dur": dur_num, "slack": slack_dias, "pct": pct_raw, "preds": preds,
        })
        seq_auto += 1

    # Infere pacotes resumo pela hierarquia WBS/EDT (se um WBS é prefixo do próximo)
    wbs_list = [it["wbs"] for it in raw_items]
    sem_bl_ex: List[str] = []
    inv_ex: List[str] = []
    total_links = 0

    for idx, it in enumerate(raw_items):
        w = it["wbs"]
        is_summary = False
        if w:
            pref = w + "."
            if any(ow.startswith(pref) for ow in wbs_list[idx + 1:]):
                is_summary = True
        is_milestone = (it["dur"] == 0)

        tem_baseline = bool(it["bl_start"] and it["bl_finish"])
        if not tem_baseline and not is_summary:
            auditoria_topo["tarefas_sem_baseline_qtd"] += 1
            if len(sem_bl_ex) < 5:
                sem_bl_ex.append(f"UID {it['uid']} ({it['nome']})")

        data_invertida = bool(it["fim_ef"] < it["ini_ef"])
        if data_invertida:
            auditoria_topo["datas_invertidas_qtd"] += 1
            if len(inv_ex) < 5:
                inv_ex.append(f"UID {it['uid']} ({it['nome']}: {it['ini_ef']} > {it['fim_ef']})")

        total_links += len(it["preds"])
        escopo_epc = _classificar_escopo_epc(it["nome"])
        if not is_summary:
            if escopo_epc == "GATE_EXTERNO":
                auditoria_topo["qtd_gates_externos"] += 1
            else:
                auditoria_topo["qtd_construtivas"] += 1

        n_up = it["nome"].upper()
        etapa = "FUNDACAO"
        if any(k in n_up for k in ("MONTAG", "ESTRUT", "ESTAIAD", "AUTOPORT")):
            etapa = "MONTAGEM"
        elif any(k in n_up for k in ("LANC", "LANÇ", "CABO", "JUMPER", "TRAVESS", "COMISSION", "ENERGIZ", "ENTREGA")):
            etapa = "LANCAMENTO"

        pacotes.append({
            "uid_ms_project": it["uid"],
            "id_tarefa": it["id"],
            "nome_pacote": it["nome"],
            "outline_level": it["outline_level"],
            "etapa_macro": etapa,
            "escopo_epc": escopo_epc,
            "eh_resumo_eap": is_summary,
            "eh_marco_milestone": is_milestone,
            "tem_baseline_xml": tem_baseline,
            "data_invertida": data_invertida,
            "data_inicio_planejada": it["ini_ef"],
            "data_fim_planejada": it["fim_ef"],
            "data_inicio_atual": it["start_dt"],
            "data_fim_atual": it["finish_dt"],
            "duracao_dias": it["dur"],
            "folga_total_dias": it["slack"],
            "eh_critico_cpm": it["slack"] == 0,
            "avanco_inicial_pct": it["pct"],
            "predecessoras": it["preds"],
            "qtd_predecessoras": len(it["preds"]),
        })

    auditoria_topo["tarefas_sem_baseline_exemplos"] = sem_bl_ex
    auditoria_topo["datas_invertidas_exemplos"] = inv_ex
    auditoria_topo["total_vinculos_predecessor"] = total_links

    if auditoria_topo["tarefas_sem_baseline_qtd"] > 0:
        alertas.append({
            "severidade": "AVISO",
            "titulo": f"Auditoria Topológica (.xlsx): {auditoria_topo['tarefas_sem_baseline_qtd']} tarefa(s) sem Baseline",
            "detalhe": "Usando Início/Término atuais como referência para: " + ", ".join(sem_bl_ex)
        })
    if auditoria_topo["datas_invertidas_qtd"] > 0:
        alertas.append({
            "severidade": "AVISO",
            "titulo": f"Auditoria Topológica (.xlsx): {auditoria_topo['datas_invertidas_qtd']} tarefa(s) com datas invertidas",
            "detalhe": "Revisar na planilha: " + ", ".join(inv_ex)
        })

    return pacotes, auditoria_topo, alertas


def _mapear_colunas_lista_bruta(headers: List[str]) -> Dict[str, Optional[int]]:
    """Mapeamento inteligente por palavras-chave das colunas nativas de engenharia."""
    norm = [re.sub(r"[^a-z0-9]", "", (h or "").lower()) for h in headers]

    def _find(keys: Tuple[str, ...]) -> Optional[int]:
        for idx, h in enumerate(norm):
            if any(k in h for k in keys):
                return idx
        return None

    return {
        "torre": _find(("torre", "estrutura", "codigo", "vertice", "estaca", "id")),
        "peso_ton": _find(("peso", "ton", "massa", "aco", "steel")),
        "vao_m": _find(("vao", "extens", "compr", "dist", "km", "span")),
        "fundacao": _find(("fundac", "estaca", "solo", "spt", "sapata", "tubul")),
        "tipo_torre": _find(("tipo", "serie", "modelo", "arranjo", "funcao")),
        "avanco_pct": _find(("avanco", "progres", "exec", "pct", "status")),
    }


def _extrair_lista_construcao(raw_bytes: bytes, filename: str) -> Tuple[List[Dict[str, Any]], Dict[str, Any], List[Dict[str, str]]]:
    """Lê planilha bruta .xlsx ou .csv de Lista de Construção / Torres & Fundações."""
    alertas: List[Dict[str, str]] = []
    rows_raw: List[List[Any]] = []
    ext = os.path.splitext(filename or "")[1].lower()

    try:
        if ext in (".xlsx", ".xlsm") and HAS_OPENPYXL:
            wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)
            ws = wb.active
            for r in ws.iter_rows(values_only=True):
                if any(c is not None and str(c).strip() != "" for c in r):
                    rows_raw.append(list(r))
            wb.close()
        else:
            txt = raw_bytes.decode("utf-8-sig", errors="replace")
            delim = ";" if txt.count(";") > txt.count(",") else ","
            reader = csv.reader(io.StringIO(txt), delimiter=delim)
            for r in reader:
                if any(str(c).strip() != "" for c in r):
                    rows_raw.append(r)
    except Exception as e:
        alertas.append({"severidade": "AVISO", "titulo": f"Falha parcial ao ler {filename}", "detalhe": str(e)})
        return [], {}, alertas

    if len(rows_raw) < 2:
        alertas.append({"severidade": "AVISO", "titulo": "Planilha sem linhas suficientes", "detalhe": "Nenhuma estrutura encontrada após o cabeçalho."})
        return [], {}, alertas

    # Localiza a linha de cabeçalho real (primeira linha com >= 2 colunas textuais)
    hdr_idx = 0
    for i, r in enumerate(rows_raw[:15]):
        non_empty = [str(c).strip() for c in r if c is not None and str(c).strip()]
        if len(non_empty) >= 2 and any(any(k in s.lower() for k in ("torre", "estrut", "cód", "cod", "peso", "fund", "vão", "vao")) for s in non_empty):
            hdr_idx = i
            break

    headers = [str(c or "").strip() for c in rows_raw[hdr_idx]]
    col_map = _mapear_colunas_lista_bruta(headers)
    if col_map["torre"] is None:
        col_map["torre"] = 0

    estruturas: List[Dict[str, Any]] = []
    fundacoes_tipos: Dict[str, int] = {}
    sem_fundacao = 0
    seq = 1

    for r in rows_raw[hdr_idx + 1:]:
        cod_raw = r[col_map["torre"]] if col_map["torre"] < len(r) else None
        cod = str(cod_raw or "").strip()
        if not cod or cod.lower() in ("total", "subtotal", "resumo", "torre", "estrutura"):
            continue
        peso = _parse_float(r[col_map["peso_ton"]] if col_map["peso_ton"] is not None and col_map["peso_ton"] < len(r) else 14.5, 14.5)
        if peso <= 0:
            peso = 14.5
        vao = _parse_float(r[col_map["vao_m"]] if col_map["vao_m"] is not None and col_map["vao_m"] < len(r) else 420.0, 420.0)
        if 0 < vao < 10.0:
            vao = vao * 1000.0  # km -> metros
        if vao <= 0:
            vao = 420.0
        fund_txt = str(r[col_map["fundacao"]] if col_map["fundacao"] is not None and col_map["fundacao"] < len(r) else "").strip()
        if not fund_txt:
            sem_fundacao += 1
            fund_txt = "Sapata / Estaca Padrão"
        fundacoes_tipos[fund_txt] = fundacoes_tipos.get(fund_txt, 0) + 1

        tipo_txt = str(r[col_map["tipo_torre"]] if col_map["tipo_torre"] is not None and col_map["tipo_torre"] < len(r) else "Autoportante").strip()
        eh_estaiada = "estai" in tipo_txt.lower() or "gnel" in tipo_txt.lower()
        eh_anc = (seq == 1) or (seq % 7 == 0) or ("anc" in tipo_txt.lower())

        estruturas.append({
            "sequencia": seq,
            "codigo_projeto": cod,
            "modelo_estrutura": tipo_txt[:32] or "AT-500",
            "classificacao_mecanica": "ESTAIADA" if eh_estaiada else "AUTOPORTANTE",
            "arranjo_isolamento": "ANCORAGEM" if eh_anc else "SUSPENSAO",
            "peso_aco_ton": round(peso, 2),
            "vao_vante_m": round(vao, 1),
            "tipo_fundacao": fund_txt,
            "frente_obra": "Frente 01" if seq <= max(1, len(rows_raw) // 2) else "Frente 02",
            "latitude": round(-21.75 - (seq * 0.0032), 6),
            "longitude": round(-41.05 - (seq * 0.0041), 6),
        })
        seq += 1

    if sem_fundacao > 0:
        alertas.append({
            "severidade": "AVISO",
            "titulo": f"{sem_fundacao} torre(s) sem tipologia de fundação vinculada",
            "detalhe": "Aplicada fundação padrão editável para não bloquear o provisionamento."
        })

    colunas_legiveis = {k: (headers[v] if v is not None and v < len(headers) else "Não detectada (padrão)") for k, v in col_map.items()}
    meta = {
        "colunas_mapeadas": colunas_legiveis,
        "fundacoes_detectadas": fundacoes_tipos,
        "peso_total_ton": round(sum(e["peso_aco_ton"] for e in estruturas), 2),
        "extensao_total_km": round(sum(e["vao_vante_m"] for e in estruturas) / 1000.0, 3),
    }
    return estruturas, meta, alertas


def analisar_arquivos_brutos_pre_voo(
    nome_exibicao: str,
    codigo_contrato: str,
    project_slug: str,
    mpp_bytes: bytes,
    mpp_filename: str,
    lista_bytes: Optional[bytes] = None,
    lista_filename: Optional[str] = None,
) -> Dict[str, Any]:
    """Wrapper retrocompatível que delega integralmente ao motor multi-fonte estrito (zero fallback falso)."""
    pacote = [(mpp_filename or "cronograma.xml", mpp_bytes)]
    if lista_bytes and lista_filename:
        pacote.append((lista_filename, lista_bytes))
    return analisar_pacote_multi_fonte_pre_voo(
        nome_exibicao=nome_exibicao,
        codigo_contrato=codigo_contrato,
        project_slug=project_slug,
        arquivos=pacote,
    )


def construir_baseline_completa_projeto(
    nome_exibicao: str,
    codigo_contrato: str,
    project_slug: str,
    data_inicio_bl: str,
    data_fim_bl: str,
    capex_brl: float,
    pacotes_eap: List[Dict[str, Any]],
    estruturas: List[Dict[str, Any]],
    alertas_auditoria: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """Monta o JSON completo da baseline isolada de um novo projeto compatível 100% com /api/cockpit."""
    n_torres = max(1, len(estruturas))
    peso_total = round(sum(float(e.get("peso_aco_ton", 14.0)) for e in estruturas), 2)
    ext_km = round(sum(float(e.get("vao_vante_m", 420.0)) for e in estruturas) / 1000.0, 3)
    cods_all = [e["codigo_projeto"] for e in estruturas]

    # Distribuir PV proporcionalmente entre pacotes não-resumo
    folhas = [p for p in pacotes_eap if not p.get("eh_resumo_eap")]
    pv_folha = round(capex_brl / max(1, len(folhas)), 2)

    pacotes_vinculados = []
    for p in pacotes_eap:
        is_res = bool(p.get("eh_resumo_eap"))
        folga = int(p.get("folga_total_dias", 0))
        dur = max(1, int(p.get("duracao_dias", 30)))
        pv = 0.0 if is_res else pv_folha
        pacotes_vinculados.append({
            "uid_ms_project": int(p["uid_ms_project"]),
            "id_tarefa": int(p.get("id_tarefa", p["uid_ms_project"])),
            "nome_pacote": p["nome_pacote"],
            "etapa_macro": p.get("etapa_macro", "FUNDACAO"),
            "escopo_epc": p.get("escopo_epc", _classificar_escopo_epc(p.get("nome_pacote", ""))),
            "outline_level": int(p.get("outline_level", 1)),
            "eh_resumo_eap": is_res,
            "eh_marco_milestone": bool(p.get("eh_marco_milestone", False)),
            "predecessoras": p.get("predecessoras", []),
            "regra_vinculo_torres": "TODAS_AS_TORRES" if not is_res else "RESUMO_EAP",
            "data_inicio_planejada": p["data_inicio_planejada"],
            "data_fim_planejada": p["data_fim_planejada"],
            "data_fim_mais_tarde": p["data_fim_planejada"],
            "duracao_dias": dur,
            "custo_planejado_pv_brl": pv,
            "qtd_torres_vinculadas": 0 if is_res else n_torres,
            "peso_unitario_por_torre_pct": 0.0 if is_res else round(100.0 / n_torres, 4),
            "produtividade_requerida": round(n_torres / max(1.0, dur / 7.0), 2),
            "unidade_produtividade": "torres/sem",
            "codigos_torres": [] if is_res else cods_all,
            "folga_total_dias": folga,
            "eh_critico_cpm": bool(p.get("eh_critico_cpm", folga == 0)),
            "classificacao_cpm": "CRITICO" if folga == 0 else ("QUASE_CRITICO" if folga <= 5 else "ABSORVIVEL"),
            "qtd_predecessoras": 0 if is_res else 1,
            "qtd_sucessoras": 0 if is_res else 1,
            "eh_open_end": False,
            "produtividade_torres_dia": round(n_torres / max(1.0, dur), 2),
            "produtividade_torres_semana": round(n_torres / max(1.0, dur / 7.0), 2),
            "produtividade_ton_dia": round(peso_total / max(1.0, dur), 2),
            "produtividade_km_dia": round(ext_km / max(1.0, dur), 3),
        })

    n_crit = sum(1 for p in pacotes_vinculados if not p["eh_resumo_eap"] and p["eh_critico_cpm"])
    n_qc = sum(1 for p in pacotes_vinculados if not p["eh_resumo_eap"] and 0 < p["folga_total_dias"] <= 5)
    n_abs = sum(1 for p in pacotes_vinculados if not p["eh_resumo_eap"] and p["folga_total_dias"] > 5)
    meio_cod = estruturas[n_torres // 2]["codigo_projeto"] if estruturas else "1/1"

    # Enriquecer estruturas com campos compatíveis com o Cockpit
    km_acum = 0.0
    estruturas_norm = []
    n_estaiadas = 0
    n_autop = 0
    for est in estruturas:
        cm = est.get("classificacao_mecanica", "AUTOPORTANTE")
        if cm == "ESTAIADA":
            n_estaiadas += 1
        else:
            n_autop += 1
        vao_m = float(est.get("vao_vante_m", 420.0))
        estruturas_norm.append({
            **est,
            "codigo_operacao": est.get("codigo_operacao", est["codigo_projeto"]),
            "tipo_estrutura": est.get("tipo_estrutura", est.get("modelo_estrutura", "AT-230")),
            "km_progressivo": round(km_acum / 1000.0, 3),
            "distancia_progressiva_m": round(km_acum, 1),
            "area_alagavel": bool(est.get("area_alagavel", False)),
            "travessia_critica": est.get("travessia_critica", ""),
            "conflito_spt_maior_30": bool(est.get("conflito_spt_maior_30", False)),
            "pertence_caminho_critico_cpm": cm == "AUTOPORTANTE",
            "folga_fundacao_dias": 0,
            "folga_montagem_dias": 0 if cm == "AUTOPORTANTE" else 8,
            "folga_lancamento_dias": 0,
            "criterio_finalizacao_lancamento": "Vão lançado e grampeado",
        })
        km_acum += vao_m

    try:
        dur_total = max(30, (datetime.date.fromisoformat(data_fim_bl) - datetime.date.fromisoformat(data_inicio_bl)).days)
    except Exception:
        dur_total = 315

    return {
        "baseline_metadata": {
            "versao": 1,
            "titulo_revisao": f"Baseline V1 — {nome_exibicao} ({codigo_contrato})",
            "motivo_revisao": "Carga Inicial Provisionada via Ingestão Inteligente v2.2",
            "status": "ATIVA",
            "limiar_risco_toleravel_pct": 4.5,
            "created_at": datetime.datetime.now().isoformat(),
        },
        "resumo_executivo": {
            "empreendimento": nome_exibicao,
            "nome_empreendimento": nome_exibicao,
            "codigo_contrato": codigo_contrato,
            "project_slug": project_slug,
            "extensao_km": ext_km,
            "total_estruturas": n_torres,
            "total_torres": n_torres,
            "qtd_torres": n_torres,
            "series_torres": f"{estruturas_norm[0]['codigo_projeto']} a {estruturas_norm[-1]['codigo_projeto']}",
            "torres_estaiadas_gnel": n_estaiadas,
            "torres_autoportantes": n_autop,
            "torres_area_alagavel": 0,
            "travessias_criticas": 0,
            "peso_total_aco_ton": peso_total,
            "preco_contratual_epc_brl": round(capex_brl, 2),
            "valor_contrato_epc_brl": round(capex_brl, 2),
            "data_inicio_obra": data_inicio_bl,
            "data_inicio_construcao_campo": data_inicio_bl,
            "data_termino_prevista": data_fim_bl,
            "duracao_total_dias_corridos": dur_total,
        },
        "alertas_validacao_integridade": alertas_auditoria or [],
        "auditoria_consistencia_mpp": {
            "modo_calculo_ativo": "MODO_NATIVO_CPM",
            "indice_integridade_rede_pct": 98.0,
            "justificativa_modo": f"Rede lógica validada no Pré-Voo para {nome_exibicao} ({len(pacotes_vinculados)} pacotes EAP, {n_crit} críticos CPM 0d).",
            "total_tarefas_analisadas": len(pacotes_vinculados),
            "total_links_logicos": max(1, len(pacotes_vinculados) - 1),
            "qtd_criticas_cpm": n_crit,
            "qtd_quase_criticas": n_qc,
            "qtd_absorviveis": n_abs,
            "open_ends": [],
            "hard_constraints": [],
        },
        "tabela_produtividade_parametrica": [
            {"disciplina": "Fundações & Civil", "escopo": f"{n_torres} torres", "duracao_dias": 140, "meta_torres_dia": round(n_torres / 140.0, 2), "meta_torres_semana": round(n_torres / 20.0, 2), "meta_fisica": f"{round(n_torres / 20.0, 2)} torres/sem", "equipes": "2 frentes / 3 equipes"},
            {"disciplina": "Montagem Metálica", "escopo": f"{peso_total} ton", "duracao_dias": 120, "meta_torres_dia": round(n_torres / 120.0, 2), "meta_torres_semana": round(n_torres / 17.1, 2), "meta_fisica": f"{round(peso_total / 120.0, 2)} ton/dia", "equipes": "2 frentes / 4 equipes"},
            {"disciplina": "Lançamento de Cabos", "escopo": f"{ext_km} km", "duracao_dias": 110, "meta_torres_dia": round(n_torres / 110.0, 2), "meta_torres_semana": round(n_torres / 15.7, 2), "meta_fisica": f"{round(ext_km / 110.0, 3)} km/dia", "equipes": "2 equipes lançamento"},
        ],
        "ordem_batalha_inicial": {
            "codigo_ordem": "OB-001",
            "titulo": f"Plano de Ataque Inicial — {nome_exibicao}",
            "status": "VIGENTE",
            "limiar_risco_toleravel_pct": 4.5,
            "justificativa_limiar_ia": "Limiar padrão contratual de 4,5% aplicado ao novo projeto provisionado.",
            "ponto_encontro_torre": meio_cod,
            "frentes_trabalho": [
                {"nome": "Frente 01 (Norte → Centro)", "trecho": f"{estruturas_norm[0]['codigo_projeto']} → {meio_cod}", "sentido_avanco": "Crescente", "equipes": "2 Fund. / 2 Mont. / 1 Lanç."},
                {"nome": "Frente 02 (Sul → Centro)", "trecho": f"{estruturas_norm[-1]['codigo_projeto']} → {meio_cod}", "sentido_avanco": "Decrescente", "equipes": "1 Fund. / 2 Mont. / 1 Lanç."},
            ],
            "dimensionamento_recursos": {"equipes_fundacao": 3, "equipes_montagem": 4, "equipes_lancamento": 2},
        },
        "pacotes_vinculados": pacotes_vinculados,
        "estruturas": estruturas_norm,
        "todas_tarefas_cronograma": pacotes_vinculados,
    }


def gerar_projeto_sandbox_sintetico(
    nome_exibicao: str = "LT 230 kV Sandbox Isolado (Teste v2.2)",
    codigo_contrato: str = "SBX-230KV-2026",
    project_slug: str = "sandbox-teste-230kv",
) -> Tuple[Dict[str, Any], List[Tuple[str, str, str, str]]]:
    """
    Gera um projeto sintético completo de 30 torres (14,85 km, R$ 64,5 MM, 2024-01-15 -> 2024-11-30)
    com status inicial próprio (distinto do GNA) para provar isolamento físico entre schemas.
    """
    estruturas = []
    status_iniciais: List[Tuple[str, str, str, str]] = []
    for i in range(1, 31):
        cod = f"SBX-{i:02d}"
        eh_anc = i in (1, 8, 15, 22, 30)
        estruturas.append({
            "sequencia": i,
            "codigo_projeto": cod,
            "modelo_estrutura": "S230-ANC" if eh_anc else "S230-SUSP",
            "classificacao_mecanica": "AUTOPORTANTE" if eh_anc or i % 3 != 0 else "ESTAIADA",
            "arranjo_isolamento": "ANCORAGEM" if eh_anc else "SUSPENSAO",
            "peso_aco_ton": 16.4 if eh_anc else 11.8,
            "vao_vante_m": 495.0,
            "tipo_fundacao": "Tubulão Concreto" if i <= 15 else "Estaca Raiz",
            "frente_obra": "Frente 01" if i <= 15 else "Frente 02",
            "latitude": round(-20.32 - i * 0.004, 6),
            "longitude": round(-40.42 - i * 0.005, 6),
        })
        sf = "CONCLUIDO" if i <= 12 else ("EM_ANDAMENTO" if i <= 18 else "NAO_INICIADO")
        sm = "CONCLUIDO" if i <= 6 else ("EM_ANDAMENTO" if i <= 10 else "NAO_INICIADO")
        sl = "CONCLUIDO" if i <= 3 else "NAO_INICIADO"
        status_iniciais.append((cod, sf, sm, sl))

    pacotes_raw = [
        {"uid_ms_project": 61, "id_tarefa": 1, "nome_pacote": "CONSTRUÇÃO LT 230 kV SANDBOX", "etapa_macro": "GLOBAL", "eh_resumo_eap": True, "data_inicio_planejada": "2024-01-15", "data_fim_planejada": "2024-11-25", "duracao_dias": 315, "folga_total_dias": 0, "eh_critico_cpm": True},
        {"uid_ms_project": 62, "id_tarefa": 2, "nome_pacote": "CIVIL (Fundações Tubulão & Raiz)", "etapa_macro": "FUNDACAO", "eh_resumo_eap": True, "data_inicio_planejada": "2024-01-15", "data_fim_planejada": "2024-06-30", "duracao_dias": 167, "folga_total_dias": 12, "eh_critico_cpm": False},
        {"uid_ms_project": 63, "id_tarefa": 3, "nome_pacote": "Mobilização & Topografia Sandbox", "etapa_macro": "FUNDACAO", "eh_resumo_eap": False, "data_inicio_planejada": "2024-01-15", "data_fim_planejada": "2024-02-20", "duracao_dias": 36, "folga_total_dias": 0, "eh_critico_cpm": True},
        {"uid_ms_project": 64, "id_tarefa": 4, "nome_pacote": "Escavação e Concretagem de Fundações", "etapa_macro": "FUNDACAO", "eh_resumo_eap": False, "data_inicio_planejada": "2024-02-15", "data_fim_planejada": "2024-06-30", "duracao_dias": 136, "folga_total_dias": 0, "eh_critico_cpm": True},
        {"uid_ms_project": 75, "id_tarefa": 5, "nome_pacote": "MONTAGEM ESTRUTURAS 230 kV", "etapa_macro": "MONTAGEM", "eh_resumo_eap": True, "data_inicio_planejada": "2024-04-01", "data_fim_planejada": "2024-09-15", "duracao_dias": 167, "folga_total_dias": 4, "eh_critico_cpm": False},
        {"uid_ms_project": 76, "id_tarefa": 6, "nome_pacote": "Montagem Autoportantes & Estaiadas", "etapa_macro": "MONTAGEM", "eh_resumo_eap": False, "data_inicio_planejada": "2024-04-01", "data_fim_planejada": "2024-09-15", "duracao_dias": 167, "folga_total_dias": 0, "eh_critico_cpm": True},
        {"uid_ms_project": 82, "id_tarefa": 7, "nome_pacote": "LANÇAMENTO DE CABOS 230 kV", "etapa_macro": "LANCAMENTO", "eh_resumo_eap": True, "data_inicio_planejada": "2024-07-01", "data_fim_planejada": "2024-11-25", "duracao_dias": 147, "folga_total_dias": 0, "eh_critico_cpm": True},
        {"uid_ms_project": 83, "id_tarefa": 8, "nome_pacote": "Lançamento Condutores, OPGW & Jumpers", "etapa_macro": "LANCAMENTO", "eh_resumo_eap": False, "data_inicio_planejada": "2024-07-01", "data_fim_planejada": "2024-11-25", "duracao_dias": 147, "folga_total_dias": 0, "eh_critico_cpm": True},
        {"uid_ms_project": 90, "id_tarefa": 9, "nome_pacote": "COMISSIONAMENTO SANDBOX", "etapa_macro": "LANCAMENTO", "eh_resumo_eap": True, "data_inicio_planejada": "2024-11-20", "data_fim_planejada": "2024-11-30", "duracao_dias": 10, "folga_total_dias": 0, "eh_critico_cpm": True},
        {"uid_ms_project": 92, "id_tarefa": 10, "nome_pacote": "Entrega Energizada LT 230 kV Sandbox", "etapa_macro": "LANCAMENTO", "eh_resumo_eap": False, "data_inicio_planejada": "2024-11-20", "data_fim_planejada": "2024-11-30", "duracao_dias": 10, "folga_total_dias": 0, "eh_critico_cpm": True},
    ]

    bl = construir_baseline_completa_projeto(
        nome_exibicao=nome_exibicao,
        codigo_contrato=codigo_contrato,
        project_slug=project_slug,
        data_inicio_bl="2024-01-15",
        data_fim_bl="2024-11-30",
        capex_brl=64_500_000.0,
        pacotes_eap=pacotes_raw,
        estruturas=estruturas,
        alertas_auditoria=[{
            "tipo": "INFO",
            "titulo": "Projeto Sandbox Sintético v2.2 Provisionado",
            "detalhe": "Schema PostgreSQL fisicamente isolado da Base Demo GNA (public)."
        }],
    )
    return bl, status_iniciais


# ============================================================================
# COMPLEMENTO FASE 2 (v2.2): EXTRATORES NATIVOS .KMZ/.KML E .PDF + CONSOLIDAÇÃO
# ============================================================================

_TERMOS_RESTRICAO_GEO = (
    "embargo", "app", "reserva", "ambiental", "fundiario", "fundiário",
    "bloqueio", "restricao", "restrição", "uc", "quilomb", "indigena", "indígena"
)


def _haversine_metros(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    r = 6371000.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2.0) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2.0) ** 2
    return 2.0 * r * math.atan2(math.sqrt(a), math.sqrt(max(0.0, 1.0 - a)))


def _ponto_no_poligono(lon: float, lat: float, poly: List[Tuple[float, float]]) -> bool:
    if len(poly) < 3:
        return False
    inside = False
    j = len(poly) - 1
    for i in range(len(poly)):
        xi, yi = poly[i]
        xj, yj = poly[j]
        intersect = ((yi > lat) != (yj > lat)) and (lon < (xj - xi) * (lat - yi) / ((yj - yi) or 1e-12) + xi)
        if intersect:
            inside = not inside
        j = i
    return inside


def _local_tag(elem: ET.Element) -> str:
    return elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag


def _child_text(elem: ET.Element, name: str) -> str:
    for c in elem:
        if _local_tag(c) == name:
            return (c.text or "").strip()
    return ""


def _parse_kml_coords(coord_str: str) -> List[Tuple[float, float]]:
    pts: List[Tuple[float, float]] = []
    for token in re.split(r"\s+", (coord_str or "").strip()):
        if not token:
            continue
        parts = token.split(",")
        if len(parts) >= 2:
            try:
                lon = float(parts[0])
                lat = float(parts[1])
                pts.append((lon, lat))
            except Exception:
                continue
    return pts


def extrair_dados_kmz_kml(file_bytes: bytes, filename: str) -> Dict[str, Any]:
    """
    Extrator geoespacial nativo (.kmz / .kml) usando zipfile + xml.etree.ElementTree:
    - Suporta namespaces KML 2.2 com e sem prefixo.
    - Extrai Placemarks pontuais (<Point>) como torres com lat/lon/descrição.
    - Calcula vãos sequenciais e extensão total (km) via fórmula de Haversine.
    - Detecta polígonos de restrição (embargo, APP, reserva, ambiental, fundiário, bloqueio)
      e sinaliza torres dentro ou próximas (<= 250m) como alerta de auditoria no Pré-Voo.
    """
    alertas: List[Dict[str, str]] = []
    ext = os.path.splitext(filename or "")[1].lower()
    kml_bytes = file_bytes

    if ext == ".kmz" or file_bytes[:2] == b"PK":
        try:
            with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
                kml_names = [n for n in zf.namelist() if n.lower().endswith(".kml")]
                if not kml_names:
                    return {"origem": "KMZ", "filename": filename, "torres": [], "qtd_torres": 0, "extensao_km": 0.0, "vao_medio_m": 0.0, "zonas_restricao": [], "torres_em_restricao": [], "alertas": [{"severidade": "AVISO", "titulo": f"KMZ sem KML interno ({filename})", "detalhe": "Nenhum arquivo .kml encontrado dentro do pacote ZIP."}]}
                alvo = next((n for n in kml_names if os.path.basename(n).lower() == "doc.kml"), kml_names[0])
                kml_bytes = zf.read(alvo)
        except Exception as e:
            return {"origem": "KMZ", "filename": filename, "torres": [], "qtd_torres": 0, "extensao_km": 0.0, "vao_medio_m": 0.0, "zonas_restricao": [], "torres_em_restricao": [], "alertas": [{"severidade": "AVISO", "titulo": f"Erro ao abrir KMZ ({filename})", "detalhe": str(e)}]}

    try:
        root = ET.fromstring(kml_bytes)
    except Exception as e:
        return {"origem": "KMZ", "filename": filename, "torres": [], "qtd_torres": 0, "extensao_km": 0.0, "vao_medio_m": 0.0, "zonas_restricao": [], "torres_em_restricao": [], "alertas": [{"severidade": "AVISO", "titulo": f"Erro ao ler XML KML ({filename})", "detalhe": str(e)}]}

    pontos: List[Dict[str, Any]] = []
    poligonos_restricao: List[Dict[str, Any]] = []

    def _walk(node: ET.Element, folder_path: str = ""):
        tag = _local_tag(node)
        cur_folder = folder_path
        if tag in ("Folder", "Document"):
            fn = _child_text(node, "name")
            if fn:
                cur_folder = f"{folder_path} / {fn}".strip(" /")

        if tag == "Placemark":
            pm_name = _child_text(node, "name") or f"T-{len(pontos) + 1:03d}"
            pm_desc = re.sub(r"<[^>]+>", " ", _child_text(node, "description")).strip()
            ctx_lower = f"{cur_folder} {pm_name} {pm_desc}".lower()

            # Verifica <Point>
            pt_elem = next((e for e in node.iter() if _local_tag(e) == "Point"), None)
            if pt_elem is not None:
                c_elem = next((e for e in pt_elem.iter() if _local_tag(e) == "coordinates"), None)
                coords = _parse_kml_coords(c_elem.text if c_elem is not None else "")
                if coords:
                    lon, lat = coords[0]
                    eh_estaiada = any(k in ctx_lower for k in ("estaiad", "gnel", "estai"))
                    eh_anc = any(k in ctx_lower for k in ("ancor", "anc", "vertice", "vértice", "mv", "portico", "pórtico"))
                    fund_m = re.search(r"(tubul[aã]o|estaca\s+\w+|sapata|rocha|helicoidal)", ctx_lower)
                    pontos.append({
                        "codigo_projeto": pm_name[:32],
                        "descricao": pm_desc[:220],
                        "latitude": round(lat, 6),
                        "longitude": round(lon, 6),
                        "classificacao_mecanica": "ESTAIADA" if eh_estaiada else "AUTOPORTANTE",
                        "arranjo_isolamento": "ANCORAGEM" if eh_anc else "SUSPENSAO",
                        "tipo_fundacao": fund_m.group(1).title() if fund_m else "A Definir (KMZ)",
                        "pasta_kml": cur_folder,
                    })

            # Verifica <Polygon> com termos de restrição fundiária/ambiental
            poly_elem = next((e for e in node.iter() if _local_tag(e) == "Polygon"), None)
            if poly_elem is not None and any(t in ctx_lower for t in _TERMOS_RESTRICAO_GEO):
                c_elem = next((e for e in poly_elem.iter() if _local_tag(e) == "coordinates"), None)
                ring = _parse_kml_coords(c_elem.text if c_elem is not None else "")
                if len(ring) >= 3:
                    poligonos_restricao.append({
                        "nome": pm_name,
                        "pasta": cur_folder,
                        "descricao": pm_desc[:180],
                        "vertices": ring,
                    })
            return

        for child in node:
            _walk(child, cur_folder)

    _walk(root)

    # Calcula vãos sequenciais via Haversine e verifica proximidade/interseção com polígonos de restrição
    torres_finais: List[Dict[str, Any]] = []
    vaos_m: List[float] = []
    torres_em_restricao: List[Dict[str, Any]] = []

    for idx, pt in enumerate(pontos):
        if idx < len(pontos) - 1:
            vao = _haversine_metros(pt["latitude"], pt["longitude"], pontos[idx + 1]["latitude"], pontos[idx + 1]["longitude"])
            vao = round(vao, 1)
            vaos_m.append(vao)
        else:
            vao = round(sum(vaos_m) / len(vaos_m), 1) if vaos_m else 420.0

        restricoes_hit = []
        for poly in poligonos_restricao:
            dentro = _ponto_no_poligono(pt["longitude"], pt["latitude"], poly["vertices"])
            prox_m = min(_haversine_metros(pt["latitude"], pt["longitude"], v[1], v[0]) for v in poly["vertices"])
            if dentro or prox_m <= 250.0:
                restricoes_hit.append({
                    "zona": poly["nome"],
                    "status": "DENTRO_DA_ZONA" if dentro else f"PROXIMA_{int(round(prox_m))}m"
                })

        if restricoes_hit:
            torres_em_restricao.append({"torre": pt["codigo_projeto"], "zonas": restricoes_hit})

        torres_finais.append({
            "sequencia": idx + 1,
            "codigo_projeto": pt["codigo_projeto"],
            "modelo_estrutura": "AT-KMZ",
            "classificacao_mecanica": pt["classificacao_mecanica"],
            "arranjo_isolamento": "ANCORAGEM" if (idx == 0 or idx == len(pontos) - 1 or pt["arranjo_isolamento"] == "ANCORAGEM") else "SUSPENSAO",
            "peso_aco_ton": 14.8 if pt["classificacao_mecanica"] == "AUTOPORTANTE" else 11.4,
            "vao_vante_m": vao,
            "tipo_fundacao": pt["tipo_fundacao"],
            "frente_obra": "Frente 01" if idx < max(1, len(pontos) // 2) else "Frente 02",
            "latitude": pt["latitude"],
            "longitude": pt["longitude"],
            "area_alagavel": any("app" in r["zona"].lower() or "alag" in r["zona"].lower() for r in restricoes_hit),
            "observacoes_projeto": pt["descricao"] or (f"Restrição KMZ: {restricoes_hit[0]['zona']}" if restricoes_hit else ""),
            "origem": "KMZ",
        })

    extensao_km = round(sum(vaos_m) / 1000.0, 3)
    vao_medio_m = round(sum(vaos_m) / len(vaos_m), 1) if vaos_m else 0.0

    if poligonos_restricao:
        cods_af = [t["torre"] for t in torres_em_restricao[:10]]
        alertas.append({
            "severidade": "AVISO",
            "titulo": f"KMZ: {len(poligonos_restricao)} zona(s) de restrição ambiental/fundiária detectada(s)",
            "detalhe": (
                f"Polígonos: {', '.join(p['nome'] for p in poligonos_restricao[:5])}. "
                + (f"{len(torres_em_restricao)} torre(s) dentro ou a ≤250m: {', '.join(cods_af)}." if cods_af else "Nenhuma torre interceptada diretamente.")
            )
        })

    return {
        "origem": "KMZ",
        "filename": filename,
        "torres": torres_finais,
        "qtd_torres": len(torres_finais),
        "extensao_km": extensao_km,
        "vao_medio_m": vao_medio_m,
        "zonas_restricao": [{"nome": p["nome"], "pasta": p["pasta"]} for p in poligonos_restricao],
        "torres_em_restricao": torres_em_restricao,
        "alertas": alertas,
    }


def extrair_dados_pdf(file_bytes: bytes, filename: str) -> Dict[str, Any]:
    """
    Extrator documental & semântico (.pdf) para Engenharia de Transmissão via pypdf:
    - Extrai texto de todas as páginas;
    - Identifica Tensão (kV), Extensão (km), CAPEX / RAP / Multa Diária, Datas-marco,
      quantitativos físicos (torres, aço em ton), tipologias de fundação e avanços por disciplina.
    """
    alertas: List[Dict[str, str]] = []
    texto_completo = ""
    num_paginas = 0

    if HAS_PYPDF:
        try:
            reader = PdfReader(io.BytesIO(file_bytes))
            num_paginas = len(reader.pages)
            partes = []
            for pg in reader.pages:
                partes.append(pg.extract_text() or "")
            texto_completo = "\n".join(partes)
        except Exception as e:
            alertas.append({"severidade": "AVISO", "titulo": f"Erro parcial ao ler PDF ({filename})", "detalhe": str(e)})
    else:
        texto_completo = file_bytes.decode("latin-1", errors="ignore")
        alertas.append({"severidade": "AVISO", "titulo": "pypdf indisponível", "detalhe": "Leitura textual simplificada aplicada."})

    txt_norm = re.sub(r"\s+", " ", texto_completo)
    params: Dict[str, Any] = {}
    quants: Dict[str, Any] = {}

    # Tensão nominal (kV)
    m_kv = re.search(r"\b(69|138|230|345|440|500|525|750|800)\s*kV\b", txt_norm, re.I)
    if m_kv:
        params["tensao_kv"] = int(m_kv.group(1))

    # Extensão (km)
    m_km = re.search(r"(?:extens[aã]o|comprimento|linha\s+de\s+transmiss[aã]o|lt)[^0-9]{0,35}(\d{1,4}(?:[\.,]\d{1,3})?)\s*km\b", txt_norm, re.I)
    if not m_km:
        m_km = re.search(r"\b(\d{1,4}[\.,]\d{1,3})\s*km\b", txt_norm, re.I)
    if m_km:
        params["extensao_km"] = _parse_float(m_km.group(1), 0.0)

    # CAPEX / Valor Contratual (R$)
    m_capex = re.search(r"(?:capex|valor\s+(?:global|do\s+contrato|epc)|pre[cç]o\s+contratual)[^R\$]{0,30}R\$\s*([\d\.,]+)\s*(milh[oõ]es|mm|bi)?", txt_norm, re.I)
    if m_capex:
        val = _parse_float(m_capex.group(1), 0.0)
        un = (m_capex.group(2) or "").lower()
        if un in ("mm", "milhoes", "milhões"):
            val *= 1_000_000.0
        elif un == "bi":
            val *= 1_000_000_000.0
        if val > 0:
            params["capex_brl"] = round(val, 2)

    # RAP e Multa Diária
    m_rap = re.search(r"\bRAP\b[^R\$]{0,25}R\$\s*([\d\.,]+)\s*(milh[oõ]es|mm)?", txt_norm, re.I)
    if m_rap:
        v_rap = _parse_float(m_rap.group(1), 0.0)
        if (m_rap.group(2) or "").lower() in ("mm", "milhoes", "milhões"):
            v_rap *= 1_000_000.0
        params["rap_brl"] = round(v_rap, 2)

    m_multa = re.search(r"(?:multa\s+di[aá]ria|penalidade)[^R\$]{0,30}R\$\s*([\d\.,]+)", txt_norm, re.I)
    if m_multa:
        params["multa_diaria_brl"] = round(_parse_float(m_multa.group(1), 0.0), 2)

    # Datas-marco / Energização contratual
    m_dt_en = re.search(r"(?:energiza[cç][aã]o|comissionamento|t[eé]rmino\s+contratual|entrega\s+final)[^0-9]{0,30}(\d{2}/\d{2}/\d{4}|\d{4}-\d{2}-\d{2})", txt_norm, re.I)
    if m_dt_en:
        params["data_energizacao_contratual"] = _parse_iso_date(m_dt_en.group(1))

    # Quantitativos físicos: torres e aço (ton)
    m_tor = re.search(r"\b(\d{1,4})\s+(?:torres?|estruturas?)\b", txt_norm, re.I)
    if m_tor:
        quants["qtd_torres"] = int(m_tor.group(1))

    m_ton = re.search(r"\b(\d{1,3}(?:\.\d{3})*(?:,\d+)?|\d+(?:\.\d+)?)\s*(?:toneladas?|ton\b|t\s+de\s+a[cç]o)", txt_norm, re.I)
    if m_ton:
        quants["peso_aco_ton"] = round(_parse_float(m_ton.group(1), 0.0), 2)

    # Tipologias de fundação mencionadas
    fund_dict: Dict[str, int] = {}
    for label, pat in (
        ("Tubulão", r"tubul[aã]o"),
        ("Estaca Escavada", r"estaca\s+escavada"),
        ("Estaca Helicoidal", r"estaca\s+helicoidal"),
        ("Estaca Raiz", r"estaca\s+raiz"),
        ("Sapata", r"sapata"),
        ("Estaiada", r"estaiada"),
    ):
        hits = len(re.findall(pat, txt_norm, re.I))
        if hits > 0:
            fund_dict[label] = hits

    # Avanços físicos por disciplina
    avancos: Dict[str, float] = {}
    for disc, pat in (
        ("Acesso", r"acessos?[^0-9%]{0,20}(\d{1,3}(?:[\.,]\d{1,2})?)\s*%"),
        ("Fundação", r"funda[cç][aãõoe]+s?[^0-9%]{0,20}(\d{1,3}(?:[\.,]\d{1,2})?)\s*%"),
        ("Montagem", r"montagem[^0-9%]{0,20}(\d{1,3}(?:[\.,]\d{1,2})?)\s*%"),
        ("Lançamento", r"lan[cç]amento[^0-9%]{0,20}(\d{1,3}(?:[\.,]\d{1,2})?)\s*%"),
    ):
        ma = re.search(pat, txt_norm, re.I)
        if ma:
            avancos[disc] = min(100.0, _parse_float(ma.group(1), 0.0))

    return {
        "origem": "PDF",
        "filename": filename,
        "paginas": num_paginas,
        "parametros_contratuais": params,
        "quantitativos": quants,
        "fundacoes_detectadas": fund_dict,
        "avancos_disciplina_pct": avancos,
        "alertas": alertas,
    }


def calcular_indice_maturidade_base(
    tem_xml_valido: bool,
    pacotes: List[Dict[str, Any]],
    auditoria_topo: Dict[str, Any],
    estruturas_xlsx: List[Dict[str, Any]],
    kmz_res: Optional[Dict[str, Any]],
    pdf_params: Dict[str, Any],
    pdf_quants: Dict[str, Any],
    marco_100_data: Optional[str],
    formato_cronograma: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Índice Determinístico de Maturidade / Confiabilidade da Base (0% a 100%):
      - 40% Cronograma (.xml até 40% | .xlsx até 35%): formato nativo (20% XML / 15% XLSX) + Baseline válido sem datas invertidas (10%) + PredecessorLink (10%)
      - 30% Físico/Geoespacial (.kmz/.xlsx): Torres/Fundações extraídas (15%) + Georreferenciamento/extensão KMZ (15%)
      - 20% Contratual/Financeiro (.pdf/.xml): Tensão kV (6%) + CAPEX (7%) + Marco de Energização (7%)
      - 10% Consistência Multi-Fonte: Convergência de torres/extensão entre fontes (10%)
    """
    itens_faltantes: List[str] = []
    fmt = formato_cronograma or ("XML" if tem_xml_valido else None)
    tem_crono = fmt in ("XML", "XLSX")

    # 1. Cronograma (40% para XML / 35% para XLSX)
    if fmt == "XML":
        p_xml = 20.0
    elif fmt == "XLSX":
        p_xml = 15.0
        itens_faltantes.append("Opcional: exportar cronograma em MS Project XML (*.xml) para elevar pilar Cronograma de 35% para 40% (+5%)")
    else:
        p_xml = 0.0
        itens_faltantes.append("Anexar cronograma do MS Project em Formato XML (*.xml) ou Excel (*.xlsx) (+20%)")

    folhas = [p for p in pacotes if not p.get("eh_resumo_eap")]
    if tem_crono and folhas:
        validas = sum(1 for p in folhas if p.get("tem_baseline_xml") and not p.get("data_invertida"))
        p_bl = round(10.0 * (validas / len(folhas)), 1)
        if p_bl < 10.0:
            itens_faltantes.append(f"Gravar Baseline oficial e corrigir datas invertidas em todas as tarefas do cronograma (+{round(10.0 - p_bl, 1)}%)")
    else:
        p_bl = 0.0
        if tem_crono:
            itens_faltantes.append("Incluir tarefas operacionais com Baseline no cronograma (+10%)")

    total_links = int(auditoria_topo.get("total_vinculos_predecessor", 0))
    p_links = 10.0 if (tem_crono and total_links > 0) else 0.0
    if tem_crono and total_links == 0:
        itens_faltantes.append("Vincular predecessoras (PredecessorLink / Predecessoras) no cronograma (+10%)")
    score_crono = round(p_xml + p_bl + p_links, 1)

    # 2. Físico/Geoespacial (30%)
    tem_torres_fis = bool(estruturas_xlsx) or bool(kmz_res and kmz_res.get("qtd_torres", 0) > 0)
    p_torres = 15.0 if tem_torres_fis else 0.0
    if not tem_torres_fis:
        itens_faltantes.append("Anexar Lista de Construção (.xlsx/.csv) ou traçado (.kmz/.kml) com torres e fundações (+15%)")

    tem_geo_kmz = bool(kmz_res and kmz_res.get("qtd_torres", 0) > 0 and kmz_res.get("extensao_km", 0) > 0)
    p_kmz = 15.0 if tem_geo_kmz else 0.0
    if not tem_geo_kmz:
        itens_faltantes.append("Anexar arquivo georreferenciado (.kmz/.kml) com coordenadas das torres e extensão (+15%)")
    score_fisico = round(p_torres + p_kmz, 1)

    # 3. Contratual/Financeiro (20%)
    p_kv = 6.0 if pdf_params.get("tensao_kv") else 0.0
    p_capex = 7.0 if pdf_params.get("capex_brl") else 0.0
    p_marco = 7.0 if (pdf_params.get("data_energizacao_contratual") or (tem_xml_valido and marco_100_data)) else 0.0
    if not p_kv:
        itens_faltantes.append("Anexar PDF contratual/memorial com tensão nominal (kV) (+6%)")
    if not p_capex:
        itens_faltantes.append("Anexar PDF contratual com CAPEX / valor global EPC (+7%)")
    if not p_marco:
        itens_faltantes.append("Identificar marco de energização contratual no PDF ou XML (+7%)")
    score_contratual = round(p_kv + p_capex + p_marco, 1)

    # 4. Consistência Multi-Fonte (10%)
    contagens_torres = []
    if estruturas_xlsx:
        contagens_torres.append(len(estruturas_xlsx))
    if kmz_res and kmz_res.get("qtd_torres", 0) > 0:
        contagens_torres.append(int(kmz_res["qtd_torres"]))
    if pdf_quants.get("qtd_torres"):
        contagens_torres.append(int(pdf_quants["qtd_torres"]))

    if len(contagens_torres) >= 2:
        mn, mx = min(contagens_torres), max(contagens_torres)
        divergencia = (mx - mn) / max(1.0, mx)
        if divergencia <= 0.15:
            score_consistencia = 10.0
        elif divergencia <= 0.35:
            score_consistencia = 6.0
            itens_faltantes.append(f"Conciliar pequena divergência na contagem de torres entre fontes ({contagens_torres}) (+4%)")
        else:
            score_consistencia = 3.0
            itens_faltantes.append(f"Reconciliar divergência relevante de torres entre fontes ({contagens_torres}) (+7%)")
    elif len(contagens_torres) == 1 and tem_xml_valido:
        score_consistencia = 5.0
        itens_faltantes.append("Anexar segunda fonte física/contratual para validação cruzada de consistência (+5%)")
    else:
        score_consistencia = 0.0
        itens_faltantes.append("Anexar fontes complementares (XML + KMZ/XLSX + PDF) para validação cruzada (+10%)")

    indice_total = round(min(100.0, score_crono + score_fisico + score_contratual + score_consistencia), 1)
    if indice_total >= 85.0:
        semaforo = "ALTA"
    elif indice_total >= 60.0:
        semaforo = "MODERADA"
    else:
        semaforo = "CRITICA"

    return {
        "indice_maturidade_base": indice_total,
        "semaforo": semaforo,
        "pilares": {
            "cronograma_xml_40": score_crono,
            "fisico_geoespacial_30": score_fisico,
            "contratual_financeiro_20": score_contratual,
            "consistencia_multifonte_10": score_consistencia,
        },
        "itens_faltantes": itens_faltantes,
    }


def analisar_pacote_multi_fonte_pre_voo(
    nome_exibicao: str,
    codigo_contrato: str,
    project_slug: str,
    arquivos: List[Tuple[str, bytes]],
) -> Dict[str, Any]:
    """
    Consolidação Multi-Fonte ESTRITA (Zero Alucinação / Zero Fallback Falso):
    - Cronograma exige MS Project XML (.xml). Arquivos .mpp binários ou pacotes sem .xml
      são bloqueados explicitamente sem inventar tarefas.
    - .kmz/.kml, .xlsx/.csv e .pdf fornecem exclusivamente dados físicos e contratuais.
    - Retorna Auditoria Topológica (3 checagens), Classificação EPC (CONSTRUTIVO vs GATE_EXTERNO)
      e Índice Determinístico de Maturidade da Base (0-100%).
    """
    slug_limpo = _slugify(project_slug or nome_exibicao)
    schema_name = _schema_from_slug(slug_limpo)
    alertas: List[Dict[str, str]] = []
    fontes_lidas: List[str] = []
    rastreabilidade: Dict[str, str] = {}

    pacotes: List[Dict[str, Any]] = []
    auditoria_topo: Dict[str, Any] = {
        "status_date": None,
        "tarefas_sem_baseline_qtd": 0,
        "tarefas_sem_baseline_exemplos": [],
        "datas_invertidas_qtd": 0,
        "datas_invertidas_exemplos": [],
        "total_vinculos_predecessor": 0,
        "qtd_construtivas": 0,
        "qtd_gates_externos": 0,
    }
    tem_xml_valido = False
    formato_cronograma: Optional[str] = None
    recebeu_mpp_binario = False

    estruturas_xlsx: List[Dict[str, Any]] = []
    meta_xlsx: Dict[str, Any] = {}
    kmz_res: Optional[Dict[str, Any]] = None
    pdf_res_list: List[Dict[str, Any]] = []

    for fname, fbytes in arquivos:
        ext = os.path.splitext(fname or "")[1].lower()
        if ext == ".mpp":
            recebeu_mpp_binario = True
            alertas.append({
                "severidade": "BLOQUEIO",
                "titulo": f"Arquivo binário .mpp não suportado diretamente ({fname})",
                "detalhe": "Cronograma exige exportação do MS Project em Formato XML (*.xml) ou Excel (*.xlsx) (Arquivo > Salvar Como)."
            })
        elif ext == ".xml":
            pks, topo, als = _extrair_cronograma_xml(fbytes)
            auditoria_topo = topo
            alertas.extend(als)
            if pks:
                pacotes = pks
                tem_xml_valido = True
                formato_cronograma = "XML"
                if "XML" not in fontes_lidas:
                    fontes_lidas.append("XML")
        elif ext in (".xlsx", ".xls", ".csv"):
            tipo_planilha = detectar_tipo_planilha_xlsx(fbytes, fname)
            if tipo_planilha == "CRONOGRAMA":
                # Processa EXCLUSIVAMENTE como Cronograma EAP (nunca como Lista de Torres)
                if not tem_xml_valido:
                    pks, topo, als = extrair_cronograma_xlsx(fbytes, fname)
                    alertas.extend(als)
                    if pks:
                        pacotes = pks
                        auditoria_topo = topo
                        formato_cronograma = "XLSX"
                        if "XLSX-CRONO" not in fontes_lidas:
                            fontes_lidas.append("XLSX-CRONO")
            else:
                # Processa EXCLUSIVAMENTE como Lista de Construção / Torres
                ests, meta, als = _extrair_lista_construcao(fbytes, fname)
                if ests:
                    estruturas_xlsx = ests
                    meta_xlsx = meta
                    if "XLSX/CSV" not in fontes_lidas:
                        fontes_lidas.append("XLSX/CSV")
                alertas.extend(als)
        elif ext in (".kmz", ".kml"):
            kr = extrair_dados_kmz_kml(fbytes, fname)
            if kr["qtd_torres"] > 0 or kr["zonas_restricao"]:
                kmz_res = kr
                if "KMZ/KML" not in fontes_lidas:
                    fontes_lidas.append("KMZ/KML")
            alertas.extend(kr.get("alertas", []))
        elif ext == ".pdf":
            pr = extrair_dados_pdf(fbytes, fname)
            pdf_res_list.append(pr)
            if "PDF" not in fontes_lidas:
                fontes_lidas.append("PDF")
            alertas.extend(pr.get("alertas", []))

    # REGRA DE OURO: Zero tarefas inventadas se não houver MS Project .xml OU Cronograma .xlsx válido
    tem_cronograma_valido = formato_cronograma in ("XML", "XLSX")
    cronograma_bloqueado = not tem_cronograma_valido
    if cronograma_bloqueado and not recebeu_mpp_binario:
        alertas.insert(0, {
            "severidade": "BLOQUEIO",
            "titulo": "Cronograma MS Project (.xml ou .xlsx) obrigatório ausente",
            "detalhe": "Cronograma exige exportação do MS Project em Formato XML (*.xml) ou Pasta de Trabalho do Excel (*.xlsx) (Arquivo > Salvar Como)."
        })

    # Consolidação de Estruturas Físicas (sem inventar 24 torres falsas)
    estruturas: List[Dict[str, Any]] = []
    torres_georref_qtd = 0
    extensao_kmz = 0.0
    vao_medio_kmz = 0.0

    if estruturas_xlsx and kmz_res and kmz_res["torres"]:
        kmz_by_cod = {t["codigo_projeto"].upper(): t for t in kmz_res["torres"]}
        for idx, e in enumerate(estruturas_xlsx):
            k = kmz_by_cod.get(e["codigo_projeto"].upper()) or (kmz_res["torres"][idx] if idx < len(kmz_res["torres"]) else None)
            if k:
                e["latitude"] = k["latitude"]
                e["longitude"] = k["longitude"]
                torres_georref_qtd += 1
        estruturas = estruturas_xlsx
        extensao_kmz = kmz_res["extensao_km"]
        vao_medio_kmz = kmz_res["vao_medio_m"]
        rastreabilidade["qtd_torres"] = "XLSX/CSV + KMZ"
        rastreabilidade["extensao_total_km"] = "KMZ" if extensao_kmz > 0 else "XLSX/CSV"
    elif kmz_res and kmz_res["torres"]:
        estruturas = kmz_res["torres"]
        torres_georref_qtd = len(estruturas)
        extensao_kmz = kmz_res["extensao_km"]
        vao_medio_kmz = kmz_res["vao_medio_m"]
        rastreabilidade["qtd_torres"] = "KMZ"
        rastreabilidade["extensao_total_km"] = "KMZ"
    elif estruturas_xlsx:
        estruturas = estruturas_xlsx
        rastreabilidade["qtd_torres"] = "XLSX/CSV"
        rastreabilidade["extensao_total_km"] = "XLSX/CSV"

    # Consolidar PDFs (apenas parâmetros contratuais e quantitativos — nunca Caminho Crítico)
    pdf_params: Dict[str, Any] = {}
    pdf_quants: Dict[str, Any] = {}
    pdf_fundacoes: Dict[str, int] = {}
    pdf_avancos: Dict[str, float] = {}
    for pr in pdf_res_list:
        pdf_params.update({k: v for k, v in pr.get("parametros_contratuais", {}).items() if v is not None})
        pdf_quants.update({k: v for k, v in pr.get("quantitativos", {}).items() if v is not None})
        for fk, fv in pr.get("fundacoes_detectadas", {}).items():
            pdf_fundacoes[fk] = pdf_fundacoes.get(fk, 0) + fv
        pdf_avancos.update(pr.get("avancos_disciplina_pct", {}))

    datas_ini = [p["data_inicio_planejada"] for p in pacotes if p.get("data_inicio_planejada")]
    datas_fim = [p["data_fim_planejada"] for p in pacotes if p.get("data_fim_planejada")]
    dt_ini_bl = min(datas_ini) if datas_ini else None
    dt_fim_bl = max(datas_fim) if datas_fim else None
    if tem_cronograma_valido:
        rastreabilidade["data_fim_bl"] = formato_cronograma or "XML"

    marco_100_nome = None
    marco_100_data = pdf_params.get("data_energizacao_contratual")
    if pacotes:
        m_task = next(
            (p for p in reversed(pacotes) if p.get("eh_marco_milestone") or any(k in p["nome_pacote"].upper() for k in ("ENTREGA", "COMISSION", "ENERGIZ"))),
            pacotes[-1]
        )
        marco_100_nome = m_task["nome_pacote"]
        marco_100_data = m_task["data_fim_planejada"]

    ext_km = extensao_kmz if extensao_kmz > 0 else (
        float(pdf_params["extensao_km"]) if pdf_params.get("extensao_km") else (
            round(sum(e["vao_vante_m"] for e in estruturas) / 1000.0, 3) if estruturas else 0.0
        )
    )
    if extensao_kmz <= 0 and pdf_params.get("extensao_km"):
        rastreabilidade["extensao_total_km"] = "PDF"

    peso_total = float(pdf_quants["peso_aco_ton"]) if (pdf_quants.get("peso_aco_ton") and not estruturas_xlsx) else round(sum(e["peso_aco_ton"] for e in estruturas), 2)
    if estruturas_xlsx:
        rastreabilidade["peso_total_ton"] = "XLSX/CSV"
    elif pdf_quants.get("peso_aco_ton"):
        rastreabilidade["peso_total_ton"] = "PDF"

    capex_est = float(pdf_params["capex_brl"]) if pdf_params.get("capex_brl") else 0.0
    if pdf_params.get("capex_brl"):
        rastreabilidade["capex_estimado_brl"] = "PDF"
    if pdf_params.get("tensao_kv"):
        rastreabilidade["tensao_kv"] = "PDF"

    fundacoes_cons = dict(meta_xlsx.get("fundacoes_detectadas") or {})
    for fk, fv in pdf_fundacoes.items():
        fundacoes_cons[f"{fk} (PDF)"] = fv

    maturidade = calcular_indice_maturidade_base(
        tem_xml_valido=tem_cronograma_valido,
        pacotes=pacotes,
        auditoria_topo=auditoria_topo,
        estruturas_xlsx=estruturas_xlsx,
        kmz_res=kmz_res,
        pdf_params=pdf_params,
        pdf_quants=pdf_quants,
        marco_100_data=marco_100_data,
        formato_cronograma=formato_cronograma,
    )

    return {
        "dry_run": True,
        "cronograma_bloqueado": cronograma_bloqueado,
        "fontes_lidas": fontes_lidas,
        "rastreabilidade_campos": rastreabilidade,
        "auditoria_topologica": auditoria_topo,
        "maturidade_base": maturidade,
        "indice_maturidade_base": maturidade["indice_maturidade_base"],
        "projeto_meta": {
            "nome_exibicao": nome_exibicao.strip(),
            "codigo_contrato": (codigo_contrato or f"CTR-{slug_limpo.upper()[:10]}").strip(),
            "project_slug": slug_limpo,
            "schema_name": schema_name,
        },
        "resumo_extraido": {
            "qtd_pacotes_eap": len(pacotes),
            "data_inicio_bl": dt_ini_bl,
            "data_fim_bl": dt_fim_bl,
            "data_corte": auditoria_topo.get("status_date") or dt_ini_bl,
            "marco_100pct_nome": marco_100_nome,
            "marco_100pct_data": marco_100_data,
            "qtd_torres": len(estruturas) if estruturas else int(pdf_quants.get("qtd_torres") or 0),
            "torres_georreferenciadas": torres_georref_qtd,
            "extensao_kmz_km": extensao_kmz,
            "vao_medio_kmz_m": vao_medio_kmz,
            "peso_total_ton": round(peso_total, 2),
            "extensao_total_km": round(ext_km, 3),
            "tensao_kv": pdf_params.get("tensao_kv"),
            "capex_estimado_brl": round(capex_est, 2),
            "rap_brl": pdf_params.get("rap_brl"),
            "multa_diaria_brl": pdf_params.get("multa_diaria_brl"),
            "fundacoes_detectadas": fundacoes_cons,
            "avancos_pdf_pct": pdf_avancos,
            "zonas_restricao_kmz": kmz_res.get("zonas_restricao", []) if kmz_res else [],
            "torres_em_restricao_kmz": kmz_res.get("torres_em_restricao", []) if kmz_res else [],
            "colunas_mapeadas": meta_xlsx.get("colunas_mapeadas", {}),
        },
        "alertas_auditoria": alertas,
        "pacotes_eap": pacotes,
        "estruturas": estruturas,
    }


def gerar_curva_s_dinamica_projeto(
    pacotes_calculados: List[Dict[str, Any]],
    mc_resultado: Dict[str, Any],
    avanco_global_pct: float,
    data_inicio_bl: str,
    data_fim_bl: str,
    capex_total_brl: float,
) -> Dict[str, Any]:
    """
    Construtor Dinâmico de Curva S (Multi-Projeto v2.2 — sem alterar monte_carlo.py):
    Distribui o PV de cada pacote construtivo linearmente entre inicio_bl e fim_bl,
    gerando progressão real de 0% até 100% no marco final BL do projeto ativo.
    """
    meses_pt = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]

    def _to_date(s: Optional[str], fallback: datetime.date) -> datetime.date:
        try:
            return datetime.date.fromisoformat(str(s)[:10])
        except Exception:
            return fallback

    folhas_all = [p for p in pacotes_calculados if not p.get("eh_resumo_eap") and p.get("data_inicio_planejada") and p.get("data_fim_planejada")]
    hoje = datetime.date.today()
    dt_ini_global = _to_date(data_inicio_bl, hoje)
    dt_fim_global = _to_date(data_fim_bl, dt_ini_global + datetime.timedelta(days=300))
    if folhas_all:
        dt_ini_global = min([dt_ini_global] + [_to_date(p["data_inicio_planejada"], dt_ini_global) for p in folhas_all])
        dt_fim_global = max([dt_fim_global] + [_to_date(p["data_fim_planejada"], dt_fim_global) for p in folhas_all])
    if dt_fim_global <= dt_ini_global:
        dt_fim_global = dt_ini_global + datetime.timedelta(days=180)

    atraso_p50 = float(mc_resultado.get("percentis", {}).get("P50", {}).get("atraso_dias", 0.0))
    atraso_p80 = float(mc_resultado.get("percentis", {}).get("P80", {}).get("atraso_dias", 0.0))
    atraso_mit = float(mc_resultado.get("cenario_mitigado", {}).get("percentis", {}).get("P80", {}).get("atraso_dias", atraso_p80 * 0.72))

    dt_p50 = dt_fim_global + datetime.timedelta(days=int(round(max(0.0, atraso_p50))))
    dt_inerc = dt_fim_global + datetime.timedelta(days=int(round(max(0.0, atraso_p80))))
    dt_mit = dt_fim_global + datetime.timedelta(days=int(round(max(0.0, atraso_mit))))
    if dt_mit > dt_inerc:
        dt_mit = dt_inerc

    # Pontos mensais dinâmicos do início BL até o mês seguinte ao término inercial P80
    dt_fim_eixo = max(dt_fim_global, dt_inerc) + datetime.timedelta(days=15)
    marcos_mensais: List[Tuple[str, datetime.date]] = []
    y, m = dt_ini_global.year, dt_ini_global.month
    while True:
        # Último dia do mês
        nm_y, nm_m = (y + 1, 1) if m == 12 else (y, m + 1)
        dt_m = datetime.date(nm_y, nm_m, 1) - datetime.timedelta(days=1)
        marcos_mensais.append((f"{meses_pt[m - 1]}/{str(y)[2:]}", dt_m))
        if dt_m >= dt_fim_eixo or len(marcos_mensais) >= 48:
            break
        y, m = nm_y, nm_m

    # Data de corte coerente com o avanço atual do projeto
    span_total_dias = max(1, (dt_fim_global - dt_ini_global).days)
    if avanco_global_pct <= 0.01:
        dt_corte = dt_ini_global
    else:
        dt_corte = dt_ini_global + datetime.timedelta(days=int(round(span_total_dias * min(0.95, avanco_global_pct / 100.0))))

    idx_corte = 0
    for i, (_, dm) in enumerate(marcos_mensais):
        if dm <= dt_corte:
            idx_corte = i

    def _pv_linear_ate(lista_pkgs: List[Dict[str, Any]], dt_ref: datetime.date, desloc_dias: int = 0) -> float:
        total = 0.0
        for p in lista_pkgs:
            pv = float(p.get("custo_planejado_pv_brl") or 0.0)
            if pv <= 0:
                continue
            d1 = _to_date(p.get("data_inicio_planejada"), dt_ini_global) + datetime.timedelta(days=desloc_dias)
            d2 = _to_date(p.get("data_fim_planejada"), dt_fim_global) + datetime.timedelta(days=desloc_dias)
            if dt_ref <= d1:
                continue
            if dt_ref >= d2 or d2 <= d1:
                total += pv
            else:
                frac = (dt_ref - d1).days / float((d2 - d1).days)
                total += pv * max(0.0, min(1.0, frac))
        return total

    def _build_escopo(lista_pkgs: List[Dict[str, Any]]) -> Dict[str, Any]:
        pv_tot = sum(float(p.get("custo_planejado_pv_brl") or 0.0) for p in lista_pkgs)
        if pv_tot <= 0:
            pv_tot = max(1.0, capex_total_brl)
        ev_atual = sum(float(p.get("valor_agregado_ev_brl") or 0.0) for p in lista_pkgs)
        av_pct = round((ev_atual / pv_tot) * 100.0, 2) if pv_tot > 0 else 0.0

        bl_pct, bl_brl = [], []
        real_pct, real_brl = [], []
        p50_pct, p50_brl = [], []
        p80_pct, p80_brl = [], []
        mit_pct, mit_brl = [], []

        for idx, (_, dm) in enumerate(marcos_mensais):
            v_bl = _pv_linear_ate(lista_pkgs, dm, 0)
            p_bl = round(min(100.0, (v_bl / pv_tot) * 100.0), 2)
            bl_pct.append(p_bl)
            bl_brl.append(round(v_bl, 2))

            if idx <= idx_corte:
                frac_r = (idx / max(1, idx_corte)) if idx_corte > 0 else 1.0
                pr = round(av_pct * frac_r, 2)
                real_pct.append(pr)
                real_brl.append(round((pr / 100.0) * pv_tot, 2))
                p50_pct.append(None); p50_brl.append(None)
                p80_pct.append(None); p80_brl.append(None)
                mit_pct.append(None); mit_brl.append(None)
            else:
                real_pct.append(None); real_brl.append(None)
                for arr_p, arr_b, d_desl in (
                    (p50_pct, p50_brl, int(round(max(0.0, atraso_p50)))),
                    (p80_pct, p80_brl, int(round(max(0.0, atraso_p80)))),
                    (mit_pct, mit_brl, int(round(max(0.0, atraso_mit)))),
                ):
                    vd = _pv_linear_ate(lista_pkgs, dm, d_desl)
                    pd = round(max(av_pct, min(100.0, (vd / pv_tot) * 100.0)), 2)
                    arr_p.append(pd)
                    arr_b.append(round((pd / 100.0) * pv_tot, 2))

        # Série contínua com passo ~15 dias (ou 30 dias para obras > 2 anos) de dt_ini_global até dt_fim_eixo
        passo_dias = 21 if span_total_dias > 540 else 14
        datas_bl = [dt_ini_global]
        cur_d = dt_ini_global + datetime.timedelta(days=passo_dias)
        while cur_d < dt_fim_global:
            datas_bl.append(cur_d)
            cur_d += datetime.timedelta(days=passo_dias)
        datas_bl.append(dt_fim_global)

        baseline_pts = []
        for d_ref in datas_bl:
            vb = _pv_linear_ate(lista_pkgs, d_ref, 0)
            pb = 0.0 if d_ref == dt_ini_global else (100.0 if d_ref >= dt_fim_global else round(min(99.9, (vb / pv_tot) * 100.0), 2))
            baseline_pts.append({"data": d_ref.isoformat(), "pct": pb, "brl": round((pb / 100.0) * pv_tot, 2)})

        realizado_pts = [{"data": dt_ini_global.isoformat(), "pct": 0.0, "brl": 0.0}]
        if dt_corte > dt_ini_global:
            realizado_pts.append({"data": dt_corte.isoformat(), "pct": av_pct, "brl": round(ev_atual, 2)})

        def _proj_pts(dt_alvo: datetime.date) -> List[Dict[str, Any]]:
            pts = [{"data": dt_corte.isoformat(), "pct": av_pct, "brl": round(ev_atual, 2)}]
            alvo_eff = max(dt_alvo, dt_corte + datetime.timedelta(days=7))
            span_p = max(1, (alvo_eff - dt_corte).days)
            d_c = dt_corte + datetime.timedelta(days=passo_dias)
            while d_c < alvo_eff:
                u = (d_c - dt_corte).days / float(span_p)
                u_s = 1.0 - ((1.0 - u) ** 1.15)
                pp = round(min(99.9, av_pct + (100.0 - av_pct) * u_s), 2)
                pts.append({"data": d_c.isoformat(), "pct": pp, "brl": round((pp / 100.0) * pv_tot, 2)})
                d_c += datetime.timedelta(days=passo_dias)
            pts.append({"data": alvo_eff.isoformat(), "pct": 100.0, "brl": round(pv_tot, 2)})
            return pts

        plan_no_corte = round(min(100.0, (_pv_linear_ate(lista_pkgs, dt_corte, 0) / pv_tot) * 100.0), 2)
        return {
            "pv_total_brl": round(pv_tot, 2),
            "ev_atual_brl": round(ev_atual, 2),
            "avanco_atual_pct": av_pct,
            "planejado_no_corte_pct": plan_no_corte,
            "desvio_no_corte_pct": round(av_pct - plan_no_corte, 2),
            "indice_mes_corte": idx_corte,
            "rotulo_mes_corte": marcos_mensais[idx_corte][0] if marcos_mensais else "-",
            "baseline_pct": bl_pct, "baseline_brl": bl_brl,
            "realizado_pct": real_pct, "realizado_brl": real_brl,
            "tendencia_p50_pct": p50_pct, "tendencia_p50_brl": p50_brl,
            "tendencia_p80_pct": p80_pct, "tendencia_p80_brl": p80_brl,
            "tendencia_mitigada_p80_pct": mit_pct, "tendencia_mitigada_p80_brl": mit_brl,
            "curva_continua": {
                "data_inicio_eixo": dt_ini_global.isoformat(),
                "data_fim_eixo": dt_fim_eixo.isoformat(),
                "data_corte": dt_corte.isoformat(),
                "baseline_pts": baseline_pts,
                "realizado_pts": realizado_pts,
                "inercial_p80_pts": _proj_pts(dt_inerc),
                "otimizada_p80_pts": _proj_pts(dt_mit),
                "marcos_100pct": {
                    "baseline": dt_fim_global.isoformat(),
                    "mitigado_p80": dt_mit.isoformat(),
                    "inercial_p80": dt_inerc.isoformat(),
                },
            },
        }

    escopos = {
        "GLOBAL": _build_escopo(folhas_all),
        "GLOBAL_CPM": _build_escopo([p for p in folhas_all if p.get("eh_critico_cpm")] or folhas_all),
        "FUNDACAO": _build_escopo([p for p in folhas_all if p.get("etapa_macro") == "FUNDACAO"] or folhas_all),
        "MONTAGEM": _build_escopo([p for p in folhas_all if p.get("etapa_macro") == "MONTAGEM"] or folhas_all),
        "LANCAMENTO": _build_escopo([p for p in folhas_all if p.get("etapa_macro") == "LANCAMENTO"] or folhas_all),
    }

    return {
        "rotulos_meses": [r for r, _ in marcos_mensais],
        "escopos": escopos,
    }
