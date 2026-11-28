#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Sonova | PDF Renamer & Splitter  v2.0
=====================================================================
Evolução da v1 (mantém TODAS as funções anteriores):
  * Renomear com seleção de texto / nome manual / Enter / Shift+Enter / Anterior / Pular
  * Separar PDF por quantidade de páginas (com prefixo)

Novidades v2.0:
  1. MOTOR AUTÔNOMO  – lê o PDF e detecta CPF + Nome sozinho, por 3 estratégias
     (rótulo "Nome:" / proximidade do CPF / texto em maiúsculas) e calcula
     uma CONFIANÇA (0-100). Candidatos que concordam entre estratégias sobem de nota.
  2. LOTE MASSIVO    – seleciona a pasta (opcional: subpastas), analisa tudo em
     segundo plano, mostra uma TABELA de prévia (dry-run) e renomeia de uma vez
     todos que passarem do limiar de confiança. Só o que sobrar vai para revisão.
  3. FLAG DE SUPRESSÃO – Ctrl+D (ou botão) marca/desmarca o PDF com 🚫. Ao executar,
     o arquivo é movido para a subpasta _SUPRIMIDOS (reversível) ou apenas marcado.
     Também há supressão AUTOMÁTICA por palavras-chave no texto do PDF.
  4. APRENDIZADO     – quando você seleciona o nome na mão, o programa aprende o
     rótulo que vinha antes ("Nome do Segurado:") e reaplica nos pendentes.
  5. SEGURANÇA       – Desfazer (Ctrl+Z, por lote), log CSV de auditoria, nunca
     sobrescreve (sufixo _1, _2...), arquivo já no padrão é ignorado.
  6. SEPARAR + NOMEAR – ao separar, cada parte pode ser nomeada pelo CPF/Nome
     detectado no texto da própria parte; várias PDFs de uma vez; opção de
     suprimir (mover) o PDF original após separar.

Dependências: customtkinter, PyPDF2 (ou pypdf como alternativa automática).
PDF digitalizado (imagem) NÃO tem texto: o programa avisa e manda para revisão (OCR não incluído).

Anderson Souza
"""

import csv
import json
import math
import os
import re
import shutil
import time
import unicodedata
from datetime import datetime
from functools import lru_cache
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont

import customtkinter as ctk

try:
    import PyPDF2 as pdflib
except ImportError:  # contingência
    import pypdf as pdflib

APP_VERSION = "2.1.0"
SUPPRESS_DIR = "_SUPRIMIDOS"
MAX_PAGES_SCAN = 10            # páginas lidas por PDF na análise automática
CONFIG_PATH = Path.home() / ".sonova_pdf_renamer_v2.json"

# ══════════════════════════════════════════════════════════════════
# PALETA SONOVA OFC
# ══════════════════════════════════════════════════════════════════
C = {
    "primary": "#0083CA", "primary_dark": "#003C64", "primary_hover": "#006BA7",
    "teal": "#005A64", "light": "#6EB4DC", "light_hover": "#4FA1D1",
    "wine": "#7D0041", "rust": "#8C321E",
    "text": "#333333", "muted": "#646464",
    "bg": "#FFFFFF", "input": "#F5F5F5", "border": "#CCCCCC",
    "head_tbl": "#E8F3FA", "zebra": "#F6F8FA",
    "green": "#1E8E5A", "green_hover": "#177548",
    "grey": "#8A8F94", "grey_hover": "#70757A",
    "red": "#B3261E", "red_hover": "#8F1E18",
    "track": "#EEF3F7", "thumb": "#B9CBD8",
}

# ══════════════════════════════════════════════════════════════════
# CONFIGURAÇÃO PERSISTENTE
# ══════════════════════════════════════════════════════════════════
DEFAULT_CONFIG = {
    "threshold": 85,
    "template": "CPF_NOME",
    "require_cpf": True,
    "recursive": False,
    "suppress_mode": "Mover para _SUPRIMIDOS",
    "auto_after": False,
    "write_csv": True,
    "extra_labels": "",
    "extra_ignore": "",
    "suppress_kw": "",
    "split_auto_name": True,
    "split_suppress_original": False,
}


def load_config():
    cfg = dict(DEFAULT_CONFIG)
    try:
        if CONFIG_PATH.exists():
            cfg.update(json.loads(CONFIG_PATH.read_text(encoding="utf-8")))
    except Exception:
        pass
    return cfg


def save_config(cfg):
    try:
        CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════════
# MOTOR DE EXTRAÇÃO (puro, sem interface — testável isoladamente)
# ══════════════════════════════════════════════════════════════════
LETTERS = "A-Za-zÀ-ÖØ-öø-ÿ"
TOKEN_RE = re.compile(rf"^[{LETTERS}][{LETTERS}'’\-\.]*$")
CONNECTORS = {"DA", "DE", "DO", "DAS", "DOS", "E", "DI", "DU"}

DEFAULT_LABELS = [
    "Nome do Funcionário", "Nome do Colaborador", "Nome do Empregado", "Nome do Trabalhador",
    "Nome do Beneficiário", "Nome do Titular", "Nome do Segurado", "Nome do Paciente",
    "Nome Completo", "Funcionário", "Colaborador", "Empregado", "Trabalhador",
    "Beneficiário", "Titular", "Segurado", "Paciente", "Nome",
]

DEFAULT_IGNORE = [
    "LTDA", "S.A", "S.A.", "EIRELI", "EPP", "CNPJ", "CPF", "SONOVA", "UNIAUDIO", "AUDIOCLIN", "CONECT",
    "SOLUCOES", "AUDITIVAS", "RECIBO", "DEMONSTRATIVO", "FOLHA", "PAGAMENTO", "CONTRACHEQUE",
    "HOLERITE", "COMPETENCIA", "DECLARACAO", "TERMO", "EMPRESA", "FUNCIONARIO", "COLABORADOR",
    "EMPREGADO", "TRABALHADOR", "BENEFICIARIO", "TITULAR", "SEGURADO", "PACIENTE", "NOME",
    "MATRICULA", "CARGO", "FUNCAO", "ADMISSAO", "SALARIO", "VENCIMENTOS", "DESCONTOS", "LIQUIDO",
    "TOTAL", "INSS", "FGTS", "IRRF", "PAGINA", "DATA", "CODIGO", "DESCRICAO", "REFERENCIA", "BANCO",
    "AGENCIA", "CONTA", "DEPARTAMENTO", "SETOR", "CENTRO", "CUSTO", "FILIAL", "ESTABELECIMENTO",
    "UNIDADE", "ENDERECO", "RUA", "AVENIDA", "CIDADE", "ESTADO", "ASSINATURA", "EMISSAO",
]

STOP_RE = re.compile(
    r"\b(?:CPF|CNPJ|MATR[IÍ]CULA|MATR|ADMISS[AÃ]O|CARGO|FUN[CÇ][AÃ]O|CBO|RG|PIS|PASEP|NASC\w*|DATA|"
    r"C[OÓ]D\w*|DEPARTAMENTO|SETOR|SE[CÇ][AÃ]O|EMPRESA|ESTABELECIMENTO|FILIAL|CENTRO|CTPS|"
    r"S[EÉ]RIE|COMPET[EÊ]NCIA|SAL[AÁ]RIO)\b", re.I)

NOME_TRAP_RE = re.compile(
    r"\s*(?:d[aeo]s?\s+)?(?:empresa|m[aã]e|pai|banco|c[oô]njuge|conjuge|fantasia|social|empresarial|"
    r"institui|sindicato|dependente|respons[aá]vel|arquivo|evento|filho|filha)", re.I)

LEARN_HINT = re.compile(
    r"nome|funcion|colab|empreg|benefic|segur|titular|pacient|trabalh|servidor|associad|cliente|"
    r"aluno|participante|candidat", re.I)

_ACC = {"a": "aáàâãä", "e": "eéèêë", "i": "iíìîï", "o": "oóòôõö", "u": "uúùûü", "c": "cç"}


def strip_accents(s):
    s = unicodedata.normalize("NFKD", s)
    return "".join(c for c in s if not unicodedata.combining(c))


def norm_key(s):
    return re.sub(r"\s+", " ", strip_accents(s).upper()).strip()


def normalize_name(name):
    name = strip_accents(name).upper()
    name = re.sub(r"[^\w\s]", "", name)
    name = re.sub(r"\s+", "_", name)
    name = re.sub(r"_+", "_", name)
    return name.strip("_")


def split_csv_field(value):
    return [p.strip() for p in re.split(r"[;,\n]", value or "") if p.strip()]


def accent_pattern(word):
    out = []
    for ch in word:
        lo = ch.lower()
        if lo in _ACC:
            out.append("[" + _ACC[lo] + _ACC[lo].upper() + "]")
        elif ch.isspace():
            out.append(r"\s+")
        else:
            out.append(re.escape(ch))
    return "".join(out)


@lru_cache(maxsize=16)
def label_regex(labels_tuple):
    alts = sorted(labels_tuple, key=len, reverse=True)
    body = "|".join(accent_pattern(l) for l in alts)
    return re.compile(rf"(?<![{LETTERS}])(?:{body})(?![{LETTERS}])[ \t]*[:\-–]?[ \t]*", re.I)


def validate_cpf(cpf):
    """Valida CPF com dígitos verificadores (rejeita 111.111.111-11)."""
    if len(cpf) != 11 or not cpf.isdigit() or cpf == cpf[0] * 11:
        return False
    for n in (9, 10):
        soma = sum(int(cpf[i]) * (n + 1 - i) for i in range(n))
        resto = (soma * 10) % 11
        if resto == 10:
            resto = 0
        if resto != int(cpf[n]):
            return False
    return True


# Camadas de padrões de CPF (da mais confiável para a mais frouxa)
_CPF_TIER12 = [
    re.compile(r"(?<!\d)\d{3}\.\d{3}\.\d{3}[-/]\d{2}(?!\d)"),
    re.compile(r"(?<!\d)\d{3}\.\d{3}\.\d{5}(?!\d)"),
    re.compile(r"(?<!\d)\d{3}\s+\d{3}\s+\d{3}\s+\d{2}(?!\d)"),
    re.compile(r"(?<!\d)\d{3}-\d{3}-\d{3}-\d{2}(?!\d)"),
    re.compile(r"(?<!\d)\d{11}(?!\d)"),
]
_CPF_TIER3 = re.compile(r"(?<!\d)\d(?:[.\-\s/]?\d){10}(?!\d)")


def _collect_cpf(text, patterns):
    found = {}
    for pat in patterns:
        for m in pat.finditer(text):
            digits = re.sub(r"\D", "", m.group(0))
            if len(digits) != 11 or m.start() in found:
                continue
            ctx = text[max(0, m.start() - 12):m.start()]
            found[m.start()] = {
                "digits": digits, "raw": m.group(0), "pos": m.start(),
                "valid": validate_cpf(digits),
                "labeled": bool(re.search(r"CPF\W{0,6}$", ctx, re.I)),
            }
    return sorted(found.values(), key=lambda c: c["pos"])


def find_cpf_detail(text):
    """Retorna dict(digits, raw, pos, status[ok|invalid|none], multi)."""
    cands = _collect_cpf(text, _CPF_TIER12)
    valid = [c for c in cands if c["valid"]]
    if not valid:
        cands3 = _collect_cpf(text, [_CPF_TIER3])
        valid = [c for c in cands3 if c["valid"]]
    if valid:
        uniq = []
        for c in valid:
            if c["digits"] not in [u["digits"] for u in uniq]:
                uniq.append(c)
        uniq.sort(key=lambda c: (not c["labeled"], c["pos"]))
        best = dict(uniq[0])
        best["status"] = "ok"
        best["multi"] = len(uniq) > 1
        return best
    if cands:  # formato de CPF mas dígito verificador inválido
        best = dict(cands[0])
        best["status"] = "invalid"
        best["multi"] = False
        return best
    return {"digits": "", "raw": "", "pos": -1, "status": "none", "multi": False}


def find_cpf_in_text(text):
    """Compatibilidade com a v1: devolve os 11 dígitos ou 'SEMCPF'."""
    d = find_cpf_detail(text)
    return d["digits"] if d["digits"] else "SEMCPF"


# ── Nomes ─────────────────────────────────────────────────────────
def build_ignore(extra_csv):
    s = {norm_key(w) for w in DEFAULT_IGNORE}
    s.update(norm_key(w) for w in split_csv_field(extra_csv))
    return s


def name_runs(line, ignore, allow_initials=False):
    """
    Sequências contíguas de palavras com cara de nome; palavras ignoradas separam.
    allow_initials=True: uma letra solta SEM ponto ("LORRENE A DOS SANTOS") é aceita como
    inicial quando está no MEIO do nome (entre duas palavras do nome). No início/fim é descartada.
    """
    runs, cur, pend = [], [], []
    for raw in line.split():
        tok = raw.strip(",;:()[]{}|*_\"")
        if len(tok) > 2:
            tok = tok.rstrip(".")
        key = norm_key(tok)
        base_ok = bool(tok) and TOKEN_RE.match(tok) is not None and key not in ignore
        is_initial = (base_ok and len(key.replace(".", "")) == 1 and key not in CONNECTORS
                      and not tok.endswith("."))
        if base_ok and not is_initial:
            if pend and cur:
                cur.extend(pend)          # as iniciais pendentes estavam entre duas palavras do nome
            pend = []
            cur.append(tok)
        elif is_initial and allow_initials and cur and len(pend) < 2:
            pend.append(tok)              # só confirma se vier outra palavra do nome depois
        else:
            if cur:
                runs.append(cur)
            cur, pend = [], []
    if cur:
        runs.append(cur)
    return runs


def clean_run(tokens):
    toks = list(tokens)
    while toks and norm_key(toks[0]) in CONNECTORS:
        toks.pop(0)
    while toks and norm_key(toks[-1]) in CONNECTORS:
        toks.pop()
    core = [t for t in toks if norm_key(t) not in CONNECTORS]
    if len(core) < 2 or len(toks) > 9:
        return None
    if not any(len(norm_key(t).replace(".", "")) >= 2 for t in core):
        return None
    return toks


def is_proper(tokens):
    return all(t[0].isupper() for t in tokens if norm_key(t) not in CONNECTORS)


def is_allcaps(tokens):
    return all(t.upper() == t for t in tokens if norm_key(t) not in CONNECTORS)


def cut_chunk(chunk):
    m = re.search(r"\d", chunk)
    if m:
        chunk = chunk[:m.start()]
    m = STOP_RE.search(chunk)
    if m:
        chunk = chunk[:m.start()]
    return chunk


def first_run(chunk, ignore, need_proper=False, allow_initials=True):
    for run in name_runs(chunk, ignore, allow_initials):
        v = clean_run(run)
        if v and (not need_proper or is_proper(v)):
            return v
    return None


def analyze_text(text, cfg):
    """
    Analisa o texto de um PDF.
    cfg: dict com extra_labels, extra_ignore (strings separadas por vírgula/;).
    Retorna dict: cpf, cpf_raw, cpf_status, cpf_multi, cands[], best, best_raw, score, strat, notes[]
    """
    ignore = build_ignore(cfg.get("extra_ignore", ""))
    labels = tuple(DEFAULT_LABELS + split_csv_field(cfg.get("extra_labels", "")))
    lre = label_regex(labels)
    notes = []
    cands = []  # dict(name, score, strat)

    text = unicodedata.normalize("NFC", text or "")
    lines = text.split("\n")
    cpf = find_cpf_detail(text)

    # A. Rótulos ("Nome:", "Funcionário", ...) ------------------------------------
    n_labels = 0
    for m in lre.finditer(text):
        if n_labels >= 25:
            break
        label_txt = norm_key(m.group(0).strip(" :-–\t"))
        if label_txt == "NOME" and NOME_TRAP_RE.match(text[m.end():m.end() + 40]):
            continue
        n_labels += 1
        line_end = text.find("\n", m.end())
        line_end = len(text) if line_end == -1 else line_end
        same = cut_chunk(text[m.end():line_end])
        run = first_run(same, ignore)
        if run:
            sc = 92 - (12 if len(run) > 6 else 0) - (0 if is_proper(run) else 8)
            cands.append({"name": " ".join(run), "score": sc, "strat": "Rótulo (mesma linha)"})
            continue
        # tabela com cabeçalho: valor nas próximas linhas
        nxt = [l for l in text[line_end + 1:].split("\n", 6)[:6] if l.strip()][:2]
        for k, ln in enumerate(nxt):
            run = first_run(cut_chunk(ln), ignore)
            if run:
                sc = (88 if k == 0 else 76) - (12 if len(run) > 6 else 0) - (0 if is_proper(run) else 8)
                cands.append({"name": " ".join(run), "score": sc, "strat": "Rótulo (linha seguinte)"})
                break

    # B. Vizinhança do CPF ---------------------------------------------------------
    if cpf["pos"] >= 0:
        li = text.count("\n", 0, cpf["pos"])
        for off, sc in ((0, 72), (-1, 66), (1, 66), (-2, 58), (2, 58)):
            idx = li + off
            if 0 <= idx < len(lines):
                ln = lines[idx].replace(cpf["raw"], " ")
                run = first_run(ln, ignore, need_proper=True)
                if run:
                    cands.append({"name": " ".join(run), "score": sc, "strat": "Próximo ao CPF"})

    # C. Texto em maiúsculas nas primeiras linhas ----------------------------------
    found_c = 0
    for ln in lines[:60]:
        for run in name_runs(ln, ignore, allow_initials=False):
            v = clean_run(run)
            if v and is_allcaps(v) and len(v) <= 6:
                cands.append({"name": " ".join(v), "score": 48, "strat": "Texto em maiúsculas"})
                found_c += 1
                break
        if found_c >= 3:
            break

    # Agregação ---------------------------------------------------------------------
    groups = {}
    for c in cands:
        k = norm_key(c["name"])
        g = groups.setdefault(k, {"name": c["name"], "score": 0, "strats": [], "count": 0, "key": k})
        g["count"] += 1
        g["score"] = max(g["score"], c["score"])
        if c["strat"] not in g["strats"]:
            g["strats"].append(c["strat"])
    glist = []
    for g in groups.values():
        adj = g["score"] + 5 * (len(g["strats"]) - 1) + (2 if g["count"] >= 2 else 0)
        g["score"] = min(98, adj)
        glist.append(g)
    glist.sort(key=lambda g: -g["score"])

    best, score, strat = "", 0, ""
    if glist:
        top = glist[0]
        best, score, strat = top["name"], top["score"], " + ".join(top["strats"])
        if len(glist) > 1:
            sec = glist[1]
            t1, t2 = set(top["key"].split()), set(sec["key"].split())
            if top["score"] - sec["score"] <= 10 and not (t1 <= t2 or t2 <= t1):
                score -= 25
                notes.append(f"Ambíguo: outro nome possível — {sec['name']}")
        if len(top["name"].split()) > 6:
            score -= 10
            notes.append("Nome muito longo (pode ter pego texto extra)")
    else:
        notes.append("Nome não localizado")

    if cpf["status"] == "none":
        notes.append("CPF não encontrado")
        score -= 5
    elif cpf["status"] == "invalid":
        notes.append("CPF com dígito verificador inválido")
        score -= 25
    elif cpf["multi"]:
        notes.append("Mais de um CPF válido no PDF — confira qual é o do titular")
        score -= 20

    return {
        "cpf": cpf["digits"], "cpf_raw": cpf["raw"], "cpf_status": cpf["status"],
        "cands": [{"name": g["name"], "score": max(0, g["score"]), "strat": " + ".join(g["strats"])}
                  for g in glist[:6]],
        "best": best, "score": max(0, min(100, score)), "strat": strat, "notes": notes,
    }


def check_suppress(text, keywords_csv):
    """Devolve a primeira palavra-chave de supressão encontrada no texto (ou '')."""
    t = norm_key(text or "")
    for kw in split_csv_field(keywords_csv):
        if norm_key(kw) and norm_key(kw) in t:
            return kw
    return ""


def derive_label(text, offset, known_labels):
    """Aprende o rótulo que antecede o nome (mesma linha ou linha anterior)."""
    line_start = text.rfind("\n", 0, offset) + 1
    before = text[line_start:offset].strip()
    cand = before
    if not cand and line_start > 1:
        prev = text[:line_start - 1].rstrip("\n").rsplit("\n", 1)[-1].strip()
        cand = prev
    had_colon = cand.endswith(":")
    cand = cand.rstrip(":-–— ").strip()
    cand = re.split(r"\d", cand)[-1].strip()
    cand = re.split(r"[:]", cand)[-1].strip() if ":" in cand else cand
    words = cand.split()
    if not (1 <= len(words) <= 5) or len(cand) > 40:
        return None
    if not re.fullmatch(rf"[{LETTERS}\s\.\-/]+", cand):
        return None
    if not (had_colon or LEARN_HINT.search(strip_accents(cand))):
        return None
    if cand == cand.upper() and len(words) >= 2 and not had_colon and not LEARN_HINT.search(strip_accents(cand)):
        return None
    if norm_key(cand) in {norm_key(l) for l in known_labels}:
        return None
    return cand


# ── Utilidades de arquivo ─────────────────────────────────────────
def compose_base(cpf, nome_norm, template):
    cpf_part = cpf if cpf else "SEMCPF"
    if template == "NOME_CPF":
        base = f"{nome_norm}_{cpf_part}"
    elif template == "NOME":
        base = nome_norm
    else:
        base = f"{cpf_part}_{nome_norm}"
    return base[:150]


def _same_file(a, b):
    if not a or not b:
        return False
    return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def unique_path(folder, base, own_path=None, ext=".pdf"):
    cand = os.path.join(folder, base + ext)
    n = 1
    while os.path.exists(cand) and not _same_file(cand, own_path):
        cand = os.path.join(folder, f"{base}_{n}{ext}")
        n += 1
    return cand


def read_pdf_text(path, max_pages=MAX_PAGES_SCAN):
    """Extrai texto das primeiras páginas. Retorna (texto, total_paginas)."""
    text = ""
    with open(path, "rb") as f:
        pdf = pdflib.PdfReader(f)
        if getattr(pdf, "is_encrypted", False):
            try:
                pdf.decrypt("")
            except Exception:
                raise RuntimeError("PDF protegido por senha")
        total = len(pdf.pages)
        for page in pdf.pages[:max_pages]:
            try:
                text += (page.extract_text() or "") + "\n"
            except Exception:
                pass
    return text, total



def split_pdf_file(src, pages_per, prefix="", auto=True, thr=85, tpl="CPF_NOME", require_cpf=True,
                   rcfg=None, suppress_original=False, log=lambda t: None, progress=lambda f: None):
    """
    Separa `src` em partes de `pages_per` páginas dentro de <prefixo>_separado/.
    Com auto=True, nomeia cada parte por CPF/Nome detectados no texto da parte (se confiança >= thr);
    senão usa <prefixo>_parteN. Nunca sobrescreve. Retorna dict(out_dir, parts, named_auto, original_moved).
    """
    rcfg = rcfg or {"extra_labels": "", "extra_ignore": "", "suppress_kw": ""}
    base_name = prefix or os.path.splitext(os.path.basename(src))[0]
    prefix_safe = normalize_name(base_name) or "PDF"
    folder = os.path.dirname(src)
    out_dir = os.path.join(folder, f"{prefix_safe}_separado")
    os.makedirs(out_dir, exist_ok=True)
    log(f"▶ {os.path.basename(src)} → {out_dir}")
    parts, named_auto = 0, 0
    with open(src, "rb") as f:
        reader = pdflib.PdfReader(f)
        if getattr(reader, "is_encrypted", False):
            reader.decrypt("")
        total = len(reader.pages)
        part = 1
        for start in range(0, total, pages_per):
            end = min(start + pages_per, total)
            writer = pdflib.PdfWriter()
            ptxt = ""
            for i in range(start, end):
                writer.add_page(reader.pages[i])
                if auto:
                    try:
                        ptxt += (reader.pages[i].extract_text() or "") + "\n"
                    except Exception:
                        pass
            out_base, info = f"{prefix_safe}_parte{part}", ""
            if auto and ptxt.strip():
                res = analyze_text(ptxt, rcfg)
                ok = (res["best"] and res["score"] >= thr and res["cpf_status"] != "invalid"
                      and (res["cpf_status"] == "ok" or not require_cpf))
                if ok:
                    out_base = compose_base(res["cpf"], normalize_name(res["best"]), tpl)
                    info = f" [auto {res['score']}%]"
                    named_auto += 1
                else:
                    info = f" [sem nome confiável: {res['score']}%]"
            elif auto:
                info = " [sem texto na parte]"
            out_path = unique_path(out_dir, out_base)
            with open(out_path, "wb") as out_f:
                writer.write(out_f)
            log(f"✓ {os.path.basename(out_path)} (páginas {start + 1}–{end}){info}")
            part += 1
            parts += 1
            progress(min(1.0, end / max(1, total)))
    moved = ""
    if suppress_original:
        dest = os.path.join(folder, SUPPRESS_DIR)
        os.makedirs(dest, exist_ok=True)
        moved = unique_path(dest, os.path.splitext(os.path.basename(src))[0])
        shutil.move(src, moved)
        log(f"🚫 Original suprimido → {moved}")
    return {"out_dir": out_dir, "parts": parts, "named_auto": named_auto, "original_moved": moved}



# ── Matrícula + exportação da relação em Excel (padrão "CPFs_Recibos") ───────────
def find_matricula(text):
    """Matrícula impressa no PDF ("MATRÍCULA : 11314"). Retorna só dígitos ou ''."""
    t = unicodedata.normalize("NFC", text or "")
    m = re.search(r"MATR[IÍ]CULA\s*[:\-]?\s*(\d{1,10})(?!\d)", t, re.I)
    return m.group(1) if m else ""


def _mat_key(v):
    d = re.sub(r"\D", "", str(v))
    return str(int(d)) if d else str(v).strip()


def clean_person_name(name):
    """Padrão da planilha: MAIÚSCULAS, sem acento, espaços simples."""
    return re.sub(r"\s+", " ", strip_accents(name or "")).upper().strip()


def _cpf11(value):
    d = re.sub(r"\D", "", str(value if value is not None else ""))
    return d.zfill(11) if 9 <= len(d) <= 11 else ""


def load_base_xlsx(path):
    """
    Base opcional (mesmo layout do BASE usado nos XLOOKUP da planilha CPFs_Recibos):
    G = CPF, F = Matrícula, H = Nome, W = E-mail. Aba "BASE" (ou a primeira aba). Linha 1 = cabeçalho.
    Retorna (dict cpf -> {mat, nome, email}, cabeçalhos lidos).
    """
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb["BASE"] if "BASE" in wb.sheetnames else wb.worksheets[0]
        out, heads = {}, {}
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i == 0:
                get = lambda k: (row[k] if len(row) > k else None)
                heads = {"F": get(5), "G": get(6), "H": get(7), "W": get(22)}
                continue
            if len(row) < 8:
                continue
            cpf = _cpf11(row[6])
            if not cpf or cpf in out:
                continue
            mat = row[5]
            if isinstance(mat, float) and mat.is_integer():
                mat = int(mat)
            email = row[22] if len(row) > 22 else None
            out[cpf] = {"mat": "" if mat is None else str(mat).strip(),
                        "nome": clean_person_name(row[7] or ""),
                        "email": "" if email is None else str(email).strip()}
        return out, heads
    finally:
        wb.close()


def export_relacao(records, out_path, base=None):
    """
    Gera o Excel com TODOS os casos da tela.
      Aba "CPFs"        -> padrão de envio (CPF, CPF2, Matricula, Nome, Email Alternativo, App):
                           só CPF válido, sem suprimidos, 1 linha por CPF, ordenado por nome.
      Aba "Conferência" -> todos os casos (status, motivo de ficar fora de "CPFs", observações).
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = base or {}
    font = Font(name="Calibri", size=12)
    font_h = Font(name="Calibri", size=12, bold=True)
    yellow = PatternFill("solid", fgColor="FFFF00")

    rows, seen, stats = [], {}, {"total": len(records), "cpfs": 0, "dup": 0, "sem_cpf": 0,
                                 "cpf_invalido": 0, "suprimidos": 0, "sem_nome": 0, "com_email": 0}
    conf = []
    for rec in sorted(records, key=lambda r: (r["best"] or "~").upper()):
        cpf = rec["cpf"] if rec["cpf_status"] == "ok" else ""
        b = base.get(cpf, {}) if cpf else {}
        mat = rec.get("matricula", "") or b.get("mat", "")
        nome = clean_person_name(rec["best"])
        email = b.get("email", "")
        obs = list(rec["notes"])
        if b:
            if b.get("nome") and nome and b["nome"] != nome:
                obs.append(f"Nome na base difere: {b['nome']}")
            if b.get("mat") and rec.get("matricula") and _mat_key(b["mat"]) != _mat_key(rec["matricula"]):
                obs.append(f"Matrícula na base difere: {b['mat']}")
        if base and cpf and not b:
            obs.append("CPF não encontrado na base (sem e-mail)")
        motivo = ""
        if rec["status"] in ("SUPRIMIR", "SUPRIMIDO"):
            motivo, stats["suprimidos"] = "Suprimido (flag)", stats["suprimidos"] + 1
        elif rec["cpf_status"] == "invalid":
            motivo, stats["cpf_invalido"] = "CPF com dígito verificador inválido", stats["cpf_invalido"] + 1
        elif not cpf:
            motivo, stats["sem_cpf"] = "CPF não encontrado", stats["sem_cpf"] + 1
        elif not nome:
            motivo, stats["sem_nome"] = "Nome não detectado", stats["sem_nome"] + 1
        elif cpf in seen:
            motivo = f"CPF repetido (já listado: {seen[cpf]})"
            stats["dup"] += 1
        if not motivo:
            seen[cpf] = rec["name"]
            matv = int(mat) if str(mat).isdigit() else mat       # numérico, como na planilha de referência
            app = ";".join([cpf, cpf, str(matv), nome, email])
            rows.append([cpf, cpf, matv, nome, email, app])
            stats["cpfs"] += 1
            stats["com_email"] += 1 if email else 0
        conf.append([rec["name"], os.path.dirname(rec["path"]), rec["status"],
                     "Sim" if not motivo else "Não — " + motivo,
                     cpf or rec["cpf"], mat, nome, rec["score"] if rec["best"] else "",
                     rec["strat"], "; ".join(obs), rec["path"]])

    wb = Workbook()
    ws = wb.active
    ws.title = "CPFs"
    ws.append(["CPF", "CPF2", "Matricula", "Nome", "Email Alternativo", "App"])
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=1, max_row=max(ws.max_row, 1)):
        for c in row:
            c.font = font
    for c in ws[1][2:6]:          # C1:F1 amarelo, como na planilha de referência
        c.fill = yellow
    for r in range(2, ws.max_row + 1):
        for col in (1, 2):
            ws.cell(r, col).number_format = "@"
    widths = [14, 14, 11, 40, 40, 60]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    if ws.max_row >= 1:
        ws.auto_filter.ref = f"A1:F{ws.max_row}"

    wc = wb.create_sheet("Conferência")
    wc.append(["Arquivo", "Pasta", "Status na tela", "Entrou em CPFs?", "CPF", "Matrícula", "Nome detectado",
               "Confiança %", "Estratégia", "Observações", "Caminho completo"])
    for r in conf:
        wc.append(r)
    for row in wc.iter_rows(min_row=1, max_row=wc.max_row):
        for c in row:
            c.font = font
            c.alignment = Alignment(vertical="top")
    for c in wc[1]:
        c.font = font_h
    for r in range(2, wc.max_row + 1):
        wc.cell(r, 5).number_format = "@"
    for i, w in enumerate([44, 36, 14, 34, 14, 11, 40, 12, 36, 60, 60], 1):
        wc.column_dimensions[get_column_letter(i)].width = w
    wc.freeze_panes = "A2"
    wc.auto_filter.ref = f"A1:K{wc.max_row}"

    for sheet in (ws, wc):
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.print_title_rows = "1:1"
    wb.save(out_path)
    return stats

# ══════════════════════════════════════════════════════════════════
# WIDGETS AUXILIARES
# ══════════════════════════════════════════════════════════════════
class AutoScrollbar(ttk.Scrollbar):
    """Scrollbar que se esconde sozinha quando não há o que rolar (usar com grid)."""

    def set(self, lo, hi):
        if float(lo) <= 0.0 and float(hi) >= 1.0:
            self.grid_remove()
        else:
            self.grid()
        super().set(lo, hi)


class ScrollPage(ctk.CTkFrame):
    """Página com canvas rolável; o conteúdo expande quando há espaço e rola quando falta."""

    def __init__(self, master, min_height=820):
        super().__init__(master, fg_color=C["bg"], corner_radius=0)
        self.min_height = min_height
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.canvas = tk.Canvas(self, highlightthickness=0, bd=0, bg=C["bg"])
        self.vsb = AutoScrollbar(self, orient="vertical", style="Sonova.Vertical.TScrollbar",
                                 command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        self.vsb.grid(row=0, column=1, sticky="ns")
        self.body = ctk.CTkFrame(self.canvas, fg_color=C["bg"], corner_radius=0)
        self._win = self.canvas.create_window(0, 0, anchor="nw", window=self.body)
        self.canvas.bind("<Configure>", self._on_cfg)
        # CTkFrame proíbe bind_all; o canvas é um tk.Canvas puro, então o bind global é feito por ele.
        self.canvas.bind_all("<MouseWheel>", self._wheel, add="+")
        self.canvas.bind_all("<Button-4>", self._wheel, add="+")
        self.canvas.bind_all("<Button-5>", self._wheel, add="+")

    def _on_cfg(self, e):
        h = max(e.height, self.min_height)
        self.canvas.itemconfigure(self._win, width=e.width, height=h)
        self.canvas.configure(scrollregion=(0, 0, e.width, h))

    def _wheel(self, e):
        try:
            if not self.canvas.winfo_ismapped():
                return
            if e.widget.winfo_class() in ("Text", "Treeview", "Listbox", "TCombobox"):
                return
            if self.vsb.winfo_ismapped():
                if getattr(e, "num", 0) == 4:
                    d = -1
                elif getattr(e, "num", 0) == 5:
                    d = 1
                else:
                    d = -1 * int(e.delta / 120) if e.delta else 0
                self.canvas.yview_scroll(d * 2, "units")
        except Exception:
            pass


# ══════════════════════════════════════════════════════════════════
# APLICATIVO
# ══════════════════════════════════════════════════════════════════
STATUS_LABEL = {
    "PENDENTE": "… Analisando", "AUTO": "● Automático", "REVISAR": "◐ Revisar",
    "SUPRIMIR": "🚫 Suprimir", "RENOMEADO": "✓ Renomeado", "SUPRIMIDO": "🚫 Suprimido",
    "PULADO": "↷ Pulado", "ERRO": "✗ Erro", "OK": "✓ Já no padrão",
}
STATUS_ORDER = {"REVISAR": 0, "ERRO": 1, "AUTO": 2, "SUPRIMIR": 3, "PENDENTE": 4,
                "PULADO": 5, "OK": 6, "RENOMEADO": 7, "SUPRIMIDO": 8}
STATUS_COLOR = {
    "AUTO": C["green"], "REVISAR": C["wine"], "SUPRIMIR": C["muted"], "RENOMEADO": C["teal"],
    "SUPRIMIDO": C["muted"], "PULADO": C["muted"], "ERRO": C["red"], "OK": C["teal"],
    "PENDENTE": C["muted"],
}
FINAL_STATES = ("RENOMEADO", "SUPRIMIDO", "OK")


class PDFRenamerPro:
    def __init__(self):
        self.cfg = load_config()
        ctk.set_appearance_mode("light")
        self.app = ctk.CTk()
        self.app.title(f"Sonova | PDF Renamer & Splitter v{APP_VERSION}")
        self.app.geometry("1320x900")
        self.app.minsize(1100, 740)
        self.app.configure(fg_color=C["bg"])

        fams = set(tkfont.families(self.app))
        self.FH = "Rufina" if "Rufina" in fams else "Segoe UI Semibold"
        self.FB = "Roboto Light" if "Roboto Light" in fams else "Segoe UI"
        self.FBB = "Roboto" if "Roboto" in fams else "Segoe UI Semibold"
        self._setup_styles()

        # Estado — Renomear
        self.records = []
        self.base_map = {}
        self.base_path = ""
        self.root_folder = ""
        self.cur_id = None
        self.sort_col, self.sort_asc = "arq", True
        self.undo_stack = []
        self.csv_path = ""
        self._analysis_ids, self._analysis_pos = [], 0
        self._analysis_running, self._cancel = False, False
        self._loading = False
        self._prefilling = False
        self.manual_is_prefill = False
        self.manual_name_var = ctk.StringVar()
        self.manual_name_var.trace_add("write", self._on_manual_write)

        # Estado — Separar
        self.split_sources = []
        self.split_total_pages = 0
        self.last_split_dir = ""

        self._build_ui()
        self.app.bind("<Control-d>", lambda e: self.toggle_flag())
        self.app.bind("<Control-z>", self._ctrl_z)
        self.app.protocol("WM_DELETE_WINDOW", self._on_close)

    # ══════════════════════════════════════════════════════════
    # ESTILOS (Treeview + scrollbars Sonova OFC)
    # ══════════════════════════════════════════════════════════
    def _setup_styles(self):
        st = ttk.Style(self.app)
        try:
            st.theme_use("clam")
        except Exception:
            pass

        # Correção do bug de tags do Treeview no Tk 8.6.9 (Python 3.10 no Windows)
        def fixed_map(option):
            return [e for e in st.map("Treeview", query_opt=option) if e[:2] != ("!disabled", "!selected")]

        st.map("Treeview", foreground=fixed_map("foreground"), background=fixed_map("background"))

        st.configure("Sonova.Treeview", background="#FFFFFF", fieldbackground="#FFFFFF",
                     foreground=C["text"], rowheight=26, borderwidth=0, font=(self.FB, 10))
        st.map("Sonova.Treeview", background=[("selected", C["primary"])],
               foreground=[("selected", "#FFFFFF")])
        st.configure("Sonova.Treeview.Heading", background=C["head_tbl"], foreground=C["primary_dark"],
                     font=(self.FH, 10, "bold"), relief="flat", borderwidth=0, padding=(6, 5))
        st.map("Sonova.Treeview.Heading", background=[("active", "#CFE5F3")])

        for orient, name in (("Vertical", "Sonova.Vertical.TScrollbar"),
                             ("Horizontal", "Sonova.Horizontal.TScrollbar")):
            st.layout(name, [(f"{orient}.Scrollbar.trough", {
                "sticky": "nswe" if orient == "Horizontal" else "ns",
                "children": [(f"{orient}.Scrollbar.thumb", {"expand": "1", "sticky": "nswe"})]})])
            st.configure(name, troughcolor=C["track"], background=C["thumb"], bordercolor=C["track"],
                         lightcolor=C["thumb"], darkcolor=C["thumb"], relief="flat", gripcount=0,
                         width=11, arrowsize=11)
            st.map(name, background=[("active", C["primary"]), ("pressed", C["primary"])],
                   lightcolor=[("active", C["primary"]), ("pressed", C["primary"])],
                   darkcolor=[("active", C["primary"]), ("pressed", C["primary"])])

    # ── fábrica de botões (hierarquia: verde=avançar, azul=primário, azul-claro=secundário, cinza=auxiliar, vermelho=destrutivo)
    def _btn(self, parent, text, command, kind="primary", width=150, height=36, **kw):
        palette = {
            "green": (C["green"], C["green_hover"], "#FFFFFF"),
            "primary": (C["primary"], C["primary_hover"], "#FFFFFF"),
            "secondary": (C["light"], C["light_hover"], "#FFFFFF"),
            "grey": (C["grey"], C["grey_hover"], "#FFFFFF"),
            "red": (C["red"], C["red_hover"], "#FFFFFF"),
        }[kind]
        return ctk.CTkButton(parent, text=text, command=command, width=width, height=height,
                             fg_color=palette[0], hover_color=palette[1], text_color=palette[2],
                             font=(self.FBB, 12), corner_radius=6, **kw)

    def _card(self, parent, **kw):
        return ctk.CTkFrame(parent, fg_color=C["bg"], corner_radius=8, border_width=1,
                            border_color=C["border"], **kw)

    def _lbl(self, parent, text, size=11, color=None, head=False, **kw):
        return ctk.CTkLabel(parent, text=text, font=(self.FH if head else self.FB, size),
                            text_color=color or C["muted"], **kw)

    # ══════════════════════════════════════════════════════════
    # UI
    # ══════════════════════════════════════════════════════════
    def _build_ui(self):
        header = ctk.CTkFrame(self.app, height=64, fg_color=C["primary"], corner_radius=0)
        header.pack(fill="x")
        header.pack_propagate(False)
        inner = ctk.CTkFrame(header, fg_color="transparent")
        inner.pack(side="left", padx=20)
        ctk.CTkLabel(inner, text="◈", font=("Segoe UI", 26), text_color="#FFFFFF").pack(side="left", padx=(0, 10))
        tb = ctk.CTkFrame(inner, fg_color="transparent")
        tb.pack(side="left")
        ctk.CTkLabel(tb, text="PDF Renamer & Splitter", font=(self.FH, 20), text_color="#FFFFFF").pack(anchor="w")
        ctk.CTkLabel(tb, text=f"Sonova — Ferramentas de RH  ·  v{APP_VERSION}", font=(self.FB, 11),
                     text_color="#FFFFFF").pack(anchor="w")

        tab_bar = ctk.CTkFrame(self.app, height=48, fg_color=C["bg"], corner_radius=0)
        tab_bar.pack(fill="x")
        tab_bar.pack_propagate(False)
        self.tab_rename_btn = ctk.CTkButton(
            tab_bar, text="  ✏  Renomear PDFs  ", font=(self.FBB, 13), height=34, corner_radius=6,
            fg_color=C["primary"], text_color="#FFFFFF", hover_color=C["primary_hover"],
            command=lambda: self._switch_tab("rename"))
        self.tab_rename_btn.pack(side="left", padx=(20, 4), pady=7)
        self.tab_split_btn = ctk.CTkButton(
            tab_bar, text="  ✂  Separar PDF  ", font=(self.FBB, 13), height=34, corner_radius=6,
            fg_color="#E8E8E8", text_color=C["text"], hover_color="#D6D6D6",
            command=lambda: self._switch_tab("split"))
        self.tab_split_btn.pack(side="left", padx=4, pady=7)
        ctk.CTkFrame(self.app, height=1, fg_color=C["border"], corner_radius=0).pack(fill="x")

        footer = ctk.CTkFrame(self.app, height=28, fg_color="#F0F0F0", corner_radius=0)
        footer.pack(fill="x", side="bottom")
        footer.pack_propagate(False)
        ctk.CTkLabel(footer, text="Anderson Souza", font=(self.FB, 11),
                     text_color=C["muted"]).pack(side="right", padx=18)

        self.content = ctk.CTkFrame(self.app, fg_color=C["bg"], corner_radius=0)
        self.content.pack(fill="both", expand=True)
        self.rename_page = ScrollPage(self.content, min_height=800)
        self.split_page = ScrollPage(self.content, min_height=700)
        self._build_rename_page(self.rename_page.body)
        self._build_split_page(self.split_page.body)
        self.current_tab = "rename"
        self.rename_page.pack(fill="both", expand=True)

    def _switch_tab(self, tab):
        if tab == self.current_tab:
            return
        self.current_tab = tab
        self.rename_page.pack_forget()
        self.split_page.pack_forget()
        on = dict(fg_color=C["primary"], text_color="#FFFFFF")
        off = dict(fg_color="#E8E8E8", text_color=C["text"])
        if tab == "rename":
            self.tab_rename_btn.configure(**on)
            self.tab_split_btn.configure(**off)
            self.rename_page.pack(fill="both", expand=True)
        else:
            self.tab_rename_btn.configure(**off)
            self.tab_split_btn.configure(**on)
            self.split_page.pack(fill="both", expand=True)

    # ══════════════════════════════════════════════════════════
    # RENAME PAGE
    # ══════════════════════════════════════════════════════════
    def _build_rename_page(self, page):
        # ── Barra 1: pasta + execução ──
        bar = self._card(page)
        bar.pack(fill="x", padx=16, pady=(14, 0))
        r1 = ctk.CTkFrame(bar, fg_color="transparent")
        r1.pack(fill="x", padx=12, pady=(10, 4))
        self.btn_folder = self._btn(r1, "📂  Selecionar Pasta", self.select_folder, "primary", 180, 38)
        self.btn_folder.pack(side="left", padx=(0, 8))
        self.var_recursive = ctk.BooleanVar(value=self.cfg["recursive"])
        ctk.CTkCheckBox(r1, text="Incluir subpastas", variable=self.var_recursive, font=(self.FB, 12),
                        text_color=C["text"], fg_color=C["primary"], hover_color=C["primary_hover"],
                        command=self._save_ui_cfg).pack(side="left", padx=8)
        self.btn_reapply = self._btn(r1, "↻  Reaplicar regras", self.reapply_rules, "secondary", 150, 34)
        self.btn_reapply.pack(side="left", padx=8)
        self.btn_cancel = self._btn(r1, "⏹  Parar", self.cancel_analysis, "grey", 90, 34, state="disabled")
        self.btn_cancel.pack(side="left", padx=4)
        self.lbl_progress = ctk.CTkLabel(r1, text="", font=(self.FB, 11), text_color=C["muted"])
        self.lbl_progress.pack(side="right", padx=(8, 0))
        self.progress = ctk.CTkProgressBar(r1, width=180, height=8, progress_color=C["primary"],
                                           fg_color=C["track"])
        self.progress.set(0)
        self.progress.pack(side="right", padx=6)

        r2 = ctk.CTkFrame(bar, fg_color="transparent")
        r2.pack(fill="x", padx=12, pady=(0, 6))
        self.btn_run = self._btn(r2, "⚡  Executar automáticos", self.apply_batch, "green", 290, 40, state="disabled")
        self.btn_run.pack(side="left", padx=(0, 8))
        self.btn_review = self._btn(r2, "👁  Revisar pendentes", self.go_first_review, "primary", 180, 36)
        self.btn_review.pack(side="left", padx=4)
        self.btn_undo = self._btn(r2, "↶  Desfazer (Ctrl+Z)", self.undo_last, "grey", 160, 36, state="disabled")
        self.btn_undo.pack(side="left", padx=4)
        self.var_auto_after = ctk.BooleanVar(value=self.cfg["auto_after"])
        ctk.CTkCheckBox(r2, text="Executar sozinho ao terminar a análise", variable=self.var_auto_after,
                        font=(self.FB, 12), text_color=C["text"], fg_color=C["green"],
                        hover_color=C["green_hover"], command=self._save_ui_cfg).pack(side="left", padx=(16, 8))
        self.var_csv = ctk.BooleanVar(value=self.cfg["write_csv"])
        ctk.CTkCheckBox(r2, text="Gerar log CSV", variable=self.var_csv, font=(self.FB, 12),
                        text_color=C["text"], fg_color=C["primary"], hover_color=C["primary_hover"],
                        command=self._save_ui_cfg).pack(side="left", padx=8)

        r3 = ctk.CTkFrame(bar, fg_color="transparent")
        r3.pack(fill="x", padx=12, pady=(0, 10))
        self.btn_export = self._btn(r3, "📊  Exportar Excel (todos da tela)", self.export_excel, "primary", 290, 36)
        self.btn_export.pack(side="left", padx=(0, 8))
        self.btn_base = self._btn(r3, "🗂  Carregar base p/ e-mail (opcional)", self.load_base, "secondary", 290, 34)
        self.btn_base.pack(side="left", padx=4)
        self.lbl_base = ctk.CTkLabel(r3, text="Sem base: coluna Email Alternativo sai em branco.",
                                     font=(self.FB, 11), text_color=C["muted"])
        self.lbl_base.pack(side="left", padx=10)

        # ── Barra 2: configurações ──
        cfgc = self._card(page)
        cfgc.pack(fill="x", padx=16, pady=(10, 0))
        c1 = ctk.CTkFrame(cfgc, fg_color="transparent")
        c1.pack(fill="x", padx=12, pady=(10, 8))
        self._lbl(c1, "Confiança mínima p/ automático:").pack(side="left")
        self.sl_thr = ctk.CTkSlider(c1, from_=50, to=100, number_of_steps=50, width=170,
                                    progress_color=C["primary"], button_color=C["primary_dark"],
                                    button_hover_color=C["primary"], command=self._on_threshold)
        self.sl_thr.set(self.cfg["threshold"])
        self.sl_thr.pack(side="left", padx=8)
        self.lbl_thr = ctk.CTkLabel(c1, text=f"{int(self.cfg['threshold'])}%", font=(self.FBB, 12),
                                    text_color=C["primary"], width=44)
        self.lbl_thr.pack(side="left")
        self._lbl(c1, "Formato:").pack(side="left", padx=(16, 4))
        self.opt_tpl = ctk.CTkOptionMenu(c1, values=["CPF_NOME", "NOME_CPF", "NOME"], width=120, height=30,
                                         fg_color=C["light"], button_color=C["primary"],
                                         button_hover_color=C["primary_hover"], text_color="#FFFFFF",
                                         font=(self.FB, 12), command=lambda v: self._on_rules_changed())
        self.opt_tpl.set(self.cfg["template"])
        self.opt_tpl.pack(side="left")
        self.var_req_cpf = ctk.BooleanVar(value=self.cfg["require_cpf"])
        ctk.CTkCheckBox(c1, text="Exigir CPF válido no automático", variable=self.var_req_cpf,
                        font=(self.FB, 12), text_color=C["text"], fg_color=C["primary"],
                        hover_color=C["primary_hover"], command=self._on_rules_changed).pack(side="left", padx=14)
        self._lbl(c1, "Ao suprimir:").pack(side="left", padx=(6, 4))
        self.opt_supp = ctk.CTkOptionMenu(c1, values=["Mover para _SUPRIMIDOS", "Só marcar (não mexe no arquivo)"],
                                          width=230, height=30, fg_color=C["light"], button_color=C["primary"],
                                          button_hover_color=C["primary_hover"], text_color="#FFFFFF",
                                          font=(self.FB, 12), command=lambda v: self._save_ui_cfg())
        self.opt_supp.set(self.cfg["suppress_mode"])
        self.opt_supp.pack(side="left")
        self.btn_adv = self._btn(c1, "⚙ Avançado ▾", self._toggle_adv, "grey", 120, 30)
        self.btn_adv.pack(side="right")

        self.adv_frame = ctk.CTkFrame(cfgc, fg_color="transparent")
        self._adv_open = False
        self.var_labels = ctk.StringVar(value=self.cfg["extra_labels"])
        self.var_ignore = ctk.StringVar(value=self.cfg["extra_ignore"])
        self.var_suppkw = ctk.StringVar(value=self.cfg["suppress_kw"])
        for text, var, ph in (
                ("Rótulos extras do nome (separe por vírgula; o programa também aprende sozinho):", self.var_labels,
                 "Ex: Nome do Segurado, Associado"),
                ("Palavras a ignorar (empresa, cabeçalhos…):", self.var_ignore, "Ex: AUDIOWAVE, HOSPITAL"),
                ("Suprimir automaticamente se o texto do PDF contiver:", self.var_suppkw,
                 "Ex: PÁGINA EM BRANCO, CAPA DO LOTE")):
            row = ctk.CTkFrame(self.adv_frame, fg_color="transparent")
            row.pack(fill="x", padx=12, pady=2)
            self._lbl(row, text, width=430, anchor="w").pack(side="left")
            e = ctk.CTkEntry(row, textvariable=var, height=30, font=(self.FB, 12), fg_color=C["input"],
                             border_color=C["border"], text_color=C["text"], placeholder_text=ph,
                             placeholder_text_color=C["muted"])
            e.pack(side="left", fill="x", expand=True)
            e.bind("<Return>", lambda ev: self.reapply_rules())
            e.bind("<FocusOut>", lambda ev: self._save_ui_cfg())
        ctk.CTkFrame(self.adv_frame, height=6, fg_color="transparent").pack()

        # ── KPIs ──
        kp = ctk.CTkFrame(page, fg_color="transparent")
        kp.pack(fill="x", padx=16, pady=(10, 0))
        self.kpis = {}
        for i, (key, title, color) in enumerate((
                ("total", "TOTAL", C["primary_dark"]), ("AUTO", "AUTOMÁTICOS", C["green"]),
                ("REVISAR", "PARA REVISAR", C["wine"]), ("SUPRIMIR", "FLAG 🚫", C["muted"]),
                ("DONE", "CONCLUÍDOS", C["teal"]), ("ERRO", "ERROS", C["red"]))):
            kp.columnconfigure(i, weight=1)
            card = self._card(kp, height=54)
            card.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 4, 0))
            card.pack_propagate(False)
            self._lbl(card, title, 9).pack(anchor="w", padx=12, pady=(6, 0))
            v = ctk.CTkLabel(card, text="0", font=(self.FH, 18, "bold"), text_color=color)
            v.pack(anchor="w", padx=12)
            self.kpis[key] = v

        # ── Área principal: tabela + visualizador ──
        main = ctk.CTkFrame(page, fg_color="transparent")
        main.pack(fill="both", expand=True, padx=16, pady=(10, 0))
        main.columnconfigure(0, weight=11, uniform="m")
        main.columnconfigure(1, weight=9, uniform="m")
        main.rowconfigure(0, weight=1)

        tcard = self._card(main)
        tcard.grid(row=0, column=0, sticky="nsew", padx=(0, 5))
        self._lbl(tcard, "PRÉVIA DO LOTE — clique no cabeçalho p/ ordenar · duplo clique p/ detalhes",
                  10).pack(anchor="w", padx=12, pady=(8, 4))
        tf = tk.Frame(tcard, bg="#FFFFFF", highlightthickness=1, highlightbackground=C["border"], bd=0)
        tf.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        tf.grid_rowconfigure(0, weight=1)
        tf.grid_columnconfigure(0, weight=1)
        cols = ("st", "arq", "cpf", "nome", "conf", "novo")
        self.tree = ttk.Treeview(tf, columns=cols, show="headings", style="Sonova.Treeview",
                                 selectmode="browse", height=9)
        self.col_titles = {"st": "Status", "arq": "Arquivo", "cpf": "CPF", "nome": "Nome detectado",
                           "conf": "Conf.", "novo": "Novo nome"}
        widths = {"st": (112, False), "arq": (170, True), "cpf": (108, False),
                  "nome": (170, True), "conf": (56, False), "novo": (220, True)}
        for c in cols:
            self.tree.heading(c, text=self.col_titles[c], command=lambda c=c: self._sort_by(c))
            w, stretch = widths[c]
            self.tree.column(c, width=w, minwidth=50, stretch=stretch,
                             anchor="center" if c == "conf" else "w")
        vsb = AutoScrollbar(tf, orient="vertical", style="Sonova.Vertical.TScrollbar", command=self.tree.yview)
        hsb = AutoScrollbar(tf, orient="horizontal", style="Sonova.Horizontal.TScrollbar", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.tree.tag_configure("even", background="#FFFFFF")
        self.tree.tag_configure("odd", background=C["zebra"])
        for s, col in STATUS_COLOR.items():
            self.tree.tag_configure("st_" + s, foreground=col)
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.tree.bind("<Double-1>", self._on_tree_double)
        self._update_headings()

        vcard = self._card(main)
        vcard.grid(row=0, column=1, sticky="nsew", padx=(5, 0))
        info = ctk.CTkFrame(vcard, fg_color="transparent")
        info.pack(fill="x", padx=10, pady=(10, 0))
        info.columnconfigure(0, weight=1)
        info.columnconfigure(1, weight=1)

        def mini(parent, r, c, label, span=1, color=None):
            f = ctk.CTkFrame(parent, fg_color=C["input"], corner_radius=6, height=48)
            f.grid(row=r, column=c, columnspan=span, sticky="ew", padx=(0 if c == 0 else 4, 0), pady=2)
            f.pack_propagate(False)
            self._lbl(f, label, 9).pack(anchor="w", padx=10, pady=(4, 0))
            lb = ctk.CTkLabel(f, text="—", font=(self.FBB, 12), text_color=color or C["text"], anchor="w")
            lb.pack(anchor="w", padx=10)
            return lb

        self.lbl_file = mini(info, 0, 0, "ARQUIVO", 2)
        self.lbl_cpf = mini(info, 1, 0, "CPF DETECTADO", 1, C["primary"])
        self.lbl_conf = mini(info, 1, 1, "CONFIANÇA / ESTRATÉGIA", 1, C["primary_dark"])
        self.lbl_sugestao = mini(info, 2, 0, "NOVO NOME", 2, C["green"])

        self._lbl(vcard, "Sugestões do motor (clique para usar):", 10).pack(anchor="w", padx=12, pady=(8, 0))
        self.opt_cands = ctk.CTkOptionMenu(vcard, values=["—"], height=30, fg_color=C["light"],
                                           button_color=C["primary"], button_hover_color=C["primary_hover"],
                                           text_color="#FFFFFF", font=(self.FB, 12),
                                           command=self._on_pick_candidate, dynamic_resizing=False)
        self.opt_cands.pack(fill="x", padx=10, pady=(2, 0))

        self._lbl(vcard, "Nome manual (opcional — prevalece sobre a seleção de texto):", 10).pack(
            anchor="w", padx=12, pady=(8, 0))
        self.entry_name = ctk.CTkEntry(vcard, textvariable=self.manual_name_var, height=34, font=(self.FB, 13),
                                       fg_color=C["input"], border_color=C["border"], text_color=C["text"],
                                       placeholder_text="Ex: João da Silva Pereira",
                                       placeholder_text_color=C["muted"], corner_radius=6)
        self.entry_name.pack(fill="x", padx=10, pady=(2, 0))
        self.entry_name.bind("<Return>", lambda e: self.rename_selected())

        brow = ctk.CTkFrame(vcard, fg_color="transparent")
        brow.pack(fill="x", padx=10, pady=(8, 0))
        self.btn_rename = self._btn(brow, "✓  Renomear e Próximo", self.rename_selected, "green", 190, 36)
        self.btn_rename.pack(side="left")
        self.btn_prev = self._btn(brow, "◀", self.previous_pdf, "grey", 40, 36)
        self.btn_prev.pack(side="left", padx=(6, 0))
        self.btn_skip = self._btn(brow, "Pular ▶", self.skip_pdf, "grey", 80, 36)
        self.btn_skip.pack(side="left", padx=(4, 0))
        self.btn_flag = self._btn(brow, "🚫 Flag (Ctrl+D)", self.toggle_flag, "red", 130, 36)
        self.btn_flag.pack(side="right")

        self._lbl(vcard, "CONTEÚDO DO PDF — selecione um trecho para usar como nome (o motor aprende o rótulo)",
                  10).pack(anchor="w", padx=12, pady=(8, 0))
        self.textbox = ctk.CTkTextbox(vcard, font=("Consolas", 12), fg_color=C["input"], text_color=C["text"],
                                      border_width=1, border_color=C["border"], corner_radius=6, height=120)
        self.textbox.pack(fill="both", expand=True, padx=10, pady=(4, 10))
        self.textbox.tag_config("hit_name", background="#FFE9A8")
        self.textbox.tag_config("hit_cpf", background="#CFE5F3")
        self.textbox.bind("<Return>", self.enter_renomear)
        self.textbox.bind("<Shift-Return>", self.shift_enter_skip)
        self.textbox.bind("<Control-d>", lambda e: (self.toggle_flag(), "break")[1])
        self.entry_name.bind("<Control-d>", lambda e: (self.toggle_flag(), "break")[1])
        self.textbox.bind("<ButtonRelease-1>", self.on_text_selection)
        self.textbox.bind("<KeyRelease>", self.on_text_selection)

        # ── Log ──
        lc = self._card(page)
        lc.pack(fill="x", padx=16, pady=(10, 14))
        lh = ctk.CTkFrame(lc, fg_color="transparent")
        lh.pack(fill="x", padx=12, pady=(8, 0))
        self._lbl(lh, "LOG DE ATIVIDADE", 10).pack(side="left")
        self._lbl(lh, "Enter = renomear  |  Shift+Enter = pular  |  Ctrl+D = flag 🚫  |  Ctrl+Z = desfazer",
                  11).pack(side="right")
        self.log = ctk.CTkTextbox(lc, height=90, font=("Consolas", 11), fg_color=C["input"],
                                  text_color=C["text"], border_width=0, corner_radius=6)
        self.log.pack(fill="x", padx=10, pady=(4, 10))
        self.update_navigation_buttons()
        self._update_kpis()

    def _toggle_adv(self):
        self._adv_open = not self._adv_open
        if self._adv_open:
            self.adv_frame.pack(fill="x")
            self.btn_adv.configure(text="⚙ Avançado ▴")
        else:
            self.adv_frame.pack_forget()
            self.btn_adv.configure(text="⚙ Avançado ▾")

    # ══════════════════════════════════════════════════════════
    # CONFIG DE RUNTIME
    # ══════════════════════════════════════════════════════════
    def _save_ui_cfg(self):
        self.cfg.update({
            "threshold": int(self.sl_thr.get()), "template": self.opt_tpl.get(),
            "require_cpf": bool(self.var_req_cpf.get()), "recursive": bool(self.var_recursive.get()),
            "suppress_mode": self.opt_supp.get(), "auto_after": bool(self.var_auto_after.get()),
            "write_csv": bool(self.var_csv.get()), "extra_labels": self.var_labels.get().strip(),
            "extra_ignore": self.var_ignore.get().strip(), "suppress_kw": self.var_suppkw.get().strip(),
        })
        if hasattr(self, "var_split_auto"):
            self.cfg["split_auto_name"] = bool(self.var_split_auto.get())
            self.cfg["split_suppress_original"] = bool(self.var_split_supp.get())
        save_config(self.cfg)

    def _on_threshold(self, v):
        self.lbl_thr.configure(text=f"{int(float(v))}%")
        self._on_rules_changed()

    def _on_rules_changed(self):
        self._save_ui_cfg()
        self._reclassify_all()

    def _on_close(self):
        self._save_ui_cfg()
        self.app.destroy()

    # ══════════════════════════════════════════════════════════
    # LOG / UTILS
    # ══════════════════════════════════════════════════════════
    def write_log(self, text):
        now = datetime.now().strftime("%H:%M:%S")
        self.log.insert("end", f"[{now}] {text}\n")
        self.log.see("end")

    def normalize_name(self, name):
        return normalize_name(name)

    def clean_selected_name(self, text):
        text = text.strip()
        text = re.sub(r"(?i)\b(nome|cpf|benefici[aá]rio)\b\s*:?", "", text)
        text = text.strip(" :-\n\t")
        text = re.sub(r"\s+", " ", text)
        return text.strip()

    def get_selected_text(self):
        try:
            ranges = self.textbox.tag_ranges("sel")
            if not ranges:
                return ""
            return self.textbox.get(ranges[0], ranges[1]).strip()
        except Exception:
            return ""

    def validate_cpf(self, cpf):
        return validate_cpf(cpf)

    def find_cpf_in_text(self, text):
        return find_cpf_in_text(text)

    def _runtime_cfg(self):
        return {"extra_labels": self.var_labels.get(), "extra_ignore": self.var_ignore.get(),
                "suppress_kw": self.var_suppkw.get()}

    def _thr(self):
        return int(self.sl_thr.get())

    def _rec(self, rid):
        return self.records[rid] if rid is not None and 0 <= rid < len(self.records) else None

    # ══════════════════════════════════════════════════════════
    # PASTA / ANÁLISE EM LOTE
    # ══════════════════════════════════════════════════════════
    def select_folder(self):
        folder = filedialog.askdirectory(title="Selecione a pasta com os PDFs",
                                         initialdir=self.cfg.get("last_folder") or None)
        if folder:
            self.load_folder(folder)

    def load_folder(self, folder):
        if self._analysis_running:
            self.cancel_analysis()
        paths = []
        if self.var_recursive.get():
            for dp, dn, fn in os.walk(folder):
                dn[:] = [d for d in dn if d != SUPPRESS_DIR]
                paths += [os.path.join(dp, f) for f in fn if f.lower().endswith(".pdf")]
        else:
            paths = [os.path.join(folder, f) for f in os.listdir(folder) if f.lower().endswith(".pdf")]
        paths.sort(key=lambda p: p.lower())

        self.root_folder = folder
        self.cfg["last_folder"] = folder
        save_config(self.cfg)
        self.csv_path = ""
        self.undo_stack = []
        self.cur_id = None
        self.records = [self._new_record(i, p) for i, p in enumerate(paths)]
        self.write_log(f"{len(paths)} PDFs encontrados em: {folder}" +
                       (" (com subpastas)" if self.var_recursive.get() else ""))
        self._clear_viewer()
        self._refresh_tree()
        self._update_kpis()
        self.update_navigation_buttons()
        if not paths:
            messagebox.showwarning("Aviso", "Nenhum PDF encontrado na pasta selecionada.")
            return
        self._start_analysis([r["id"] for r in self.records])

    def _new_record(self, rid, path):
        return {"id": rid, "path": path, "name": os.path.basename(path), "text": "", "pages": 0,
                "cpf": "", "cpf_raw": "", "cpf_status": "none", "cands": [], "best": "", "score": 0,
                "strat": "", "notes": [], "status": "PENDENTE", "prev_status": "PENDENTE",
                "base": "", "error": "", "loaded": False, "matricula": ""}

    def _start_analysis(self, ids):
        self._analysis_ids, self._analysis_pos = list(ids), 0
        self._analysis_running, self._cancel = True, False
        self.btn_cancel.configure(state="normal")
        self.btn_folder.configure(state="disabled")
        self.btn_run.configure(state="disabled")
        self.progress.set(0)
        self.app.after(10, self._analysis_step)

    def _analysis_step(self):
        t0 = time.time()
        total = len(self._analysis_ids)
        while self._analysis_pos < total and not self._cancel and time.time() - t0 < 0.1:
            rec = self.records[self._analysis_ids[self._analysis_pos]]
            self._analysis_pos += 1
            self._analyze_record(rec)
            self._update_row(rec["id"])
        self.progress.set(self._analysis_pos / total if total else 1)
        self.lbl_progress.configure(text=f"Analisando {self._analysis_pos}/{total}")
        self._update_kpis()
        if self._cancel or self._analysis_pos >= total:
            self._finish_analysis()
        else:
            self.app.after(5, self._analysis_step)

    def _finish_analysis(self):
        was_cancel = self._cancel
        self._analysis_running = False
        self.btn_cancel.configure(state="disabled")
        self.btn_folder.configure(state="normal")
        self.lbl_progress.configure(text="Análise interrompida" if was_cancel else "Análise concluída")
        self._refresh_tree()
        self._update_kpis()
        c = self._counts()
        self.write_log(f"Análise {'interrompida' if was_cancel else 'concluída'}: {c['AUTO']} automáticos, "
                       f"{c['REVISAR']} para revisar, {c['SUPRIMIR']} com flag, {c['ERRO']} com erro.")
        if not was_cancel and self.var_auto_after.get() and (c["AUTO"] or c["SUPRIMIR"]):
            self.apply_batch(confirm=False)
        elif not was_cancel and self.cur_id is None:
            self.go_first_review(silent=True)

    def cancel_analysis(self):
        self._cancel = True

    def _analyze_record(self, rec):
        """Lê o PDF (se necessário) e roda o motor."""
        if not rec["loaded"]:
            try:
                text, pages = read_pdf_text(rec["path"])
                rec["text"], rec["pages"], rec["loaded"] = text, pages, True
            except Exception as e:
                rec["status"], rec["error"] = "ERRO", str(e)
                rec["notes"] = [f"Erro de leitura: {e}"]
                self.write_log(f"Erro leitura PDF {rec['name']}: {e}")
                return
        self._apply_engine(rec)

    def _apply_engine(self, rec):
        res = analyze_text(rec["text"], self._runtime_cfg())
        rec.update({k: res[k] for k in ("cpf", "cpf_raw", "cpf_status", "cands", "best", "score", "strat")})
        rec["notes"] = list(res["notes"])
        rec["matricula"] = find_matricula(rec["text"])
        if not rec["text"].strip():
            rec["notes"].append("Sem texto extraível (PDF imagem?) — OCR não incluído")
        hit = check_suppress(rec["text"], self.var_suppkw.get())
        if hit:
            rec["notes"].append(f"Palavra-chave de supressão: {hit}")
        rec["_supp_hit"] = bool(hit)
        self._classify(rec)

    def _classify(self, rec):
        """Define status/novo nome a partir da análise (não mexe em estados finais/manuais)."""
        if rec["status"] in ("RENOMEADO", "SUPRIMIDO", "PULADO", "ERRO") and not rec.get("_reclass"):
            return
        if rec.get("manual_flag"):
            rec["status"] = "SUPRIMIR"
        elif rec.get("_supp_hit"):
            rec["status"] = "SUPRIMIR"
        else:
            rec["base"] = ""
            if rec["best"]:
                rec["base"] = compose_base(rec["cpf"], normalize_name(rec["best"]), self.opt_tpl.get())
            eligible = (rec["best"] and rec["score"] >= self._thr() and rec["cpf_status"] != "invalid"
                        and (rec["cpf_status"] == "ok" or not self.var_req_cpf.get()))
            if rec["base"] and rec["base"].lower() == os.path.splitext(rec["name"])[0].lower():
                rec["status"] = "OK"
            else:
                rec["status"] = "AUTO" if eligible else "REVISAR"
                if re.match(r"^\d{11}_", rec["name"]):
                    msg = "Arquivo já tinha CPF_NOME, mas o nome detectado agora é diferente — conferir"
                    if msg not in rec["notes"]:
                        rec["notes"].append(msg)
        if rec["best"] and not rec["base"]:
            rec["base"] = compose_base(rec["cpf"], normalize_name(rec["best"]), self.opt_tpl.get())

    def _reclassify_all(self):
        """Reclassifica a partir do cache (limiar/formato mudaram) — não relê PDFs."""
        for rec in self.records:
            if rec["loaded"] and rec["status"] in ("AUTO", "REVISAR", "OK", "SUPRIMIR", "PENDENTE") \
                    and not rec.get("manual_flag"):
                rec["_reclass"] = True
                rec["status"] = "PENDENTE"
                self._classify(rec)
                rec["_reclass"] = False
        for rec in self.records:
            self._update_row(rec["id"])
        self._update_kpis()
        if self.cur_id is not None:
            self.update_suggestion_label()

    def reapply_rules(self):
        """Reaplica rótulos/palavras ignoradas/supressão sobre o texto já em cache (sem reler PDFs)."""
        self._save_ui_cfg()
        n = 0
        for rec in self.records:
            if rec["loaded"] and rec["status"] in ("AUTO", "REVISAR", "OK", "SUPRIMIR", "PENDENTE"):
                if not rec.get("manual_flag"):
                    rec["status"] = "PENDENTE"
                self._apply_engine(rec)
                n += 1
        self.write_log(f"Regras reaplicadas em {n} PDFs (texto em cache).")
        self._refresh_tree()
        self._update_kpis()
        if self.cur_id is not None:
            self.load_record(self.cur_id)

    # ══════════════════════════════════════════════════════════
    # TABELA
    # ══════════════════════════════════════════════════════════
    def _row_values(self, rec):
        cpf = rec["cpf"]
        cpf_fmt = f"{cpf[:3]}.{cpf[3:6]}.{cpf[6:9]}-{cpf[9:]}" if len(cpf) == 11 else "—"
        if rec["cpf_status"] == "invalid":
            cpf_fmt += " ⚠"
        novo = (rec["base"] + ".pdf") if rec["base"] and rec["status"] in ("AUTO", "REVISAR", "OK") else (
            rec["name"] if rec["status"] in ("RENOMEADO", "SUPRIMIDO") else "—")
        if rec["status"] == "REVISAR" and rec["base"]:
            novo = "? " + novo
        conf = f"{rec['score']}%" if rec["best"] else "—"
        return (STATUS_LABEL.get(rec["status"], rec["status"]), rec["name"], cpf_fmt,
                rec["best"] or "—", conf, novo)

    def _tags(self, rec, zebra_idx):
        return ("odd" if zebra_idx % 2 else "even", "st_" + rec["status"])

    def _sort_key(self, rec, col):
        if col == "arq":
            return rec["name"].lower()
        if col == "st":
            return (STATUS_ORDER.get(rec["status"], 9), rec["name"].lower())
        if col == "cpf":
            return rec["cpf"] or "~"
        if col == "nome":
            return (rec["best"] or "~").lower()
        if col == "conf":
            return rec["score"]
        if col == "novo":
            return (rec["base"] or "~").lower()
        return rec["id"]

    def _update_headings(self):
        for c, t in self.col_titles.items():
            arrow = ""
            if c == self.sort_col:
                arrow = "  ^" if self.sort_asc else "  v"
            self.tree.heading(c, text=t + arrow)

    def _sort_by(self, col):
        if self.sort_col == col:
            self.sort_asc = not self.sort_asc
        else:
            self.sort_col, self.sort_asc = col, True
        self._update_headings()
        self._refresh_tree()

    def _refresh_tree(self):
        sel = self.cur_id
        self._loading = True
        self.tree.delete(*self.tree.get_children())
        ordered = sorted(self.records, key=lambda r: self._sort_key(r, self.sort_col),
                         reverse=not self.sort_asc)
        for i, rec in enumerate(ordered):
            self.tree.insert("", "end", iid=str(rec["id"]), values=self._row_values(rec),
                             tags=self._tags(rec, i))
        if sel is not None and self.tree.exists(str(sel)):
            self.tree.selection_set(str(sel))
            self.tree.see(str(sel))
        self._loading = False

    def _update_row(self, rid):
        iid = str(rid)
        if not self.tree.exists(iid):
            self.tree.insert("", "end", iid=iid, values=self._row_values(self.records[rid]),
                             tags=self._tags(self.records[rid], rid))
            return
        rec = self.records[rid]
        self.tree.item(iid, values=self._row_values(rec), tags=self._tags(rec, self.tree.index(iid)))

    def _order(self):
        return [int(i) for i in self.tree.get_children()]

    def _on_tree_select(self, e=None):
        if self._loading:
            return
        sel = self.tree.selection()
        if sel and int(sel[0]) != self.cur_id:
            self.load_record(int(sel[0]))

    def _on_tree_double(self, e=None):
        iid = self.tree.identify_row(e.y) if e else ""
        if iid:
            self._open_detail(int(iid))

    def _open_detail(self, rid):
        rec = self.records[rid]
        win = ctk.CTkToplevel(self.app)
        win.title(f"Detalhes — {rec['name']}")
        win.geometry("760x600")
        win.configure(fg_color=C["bg"])
        win.transient(self.app)
        tb = ctk.CTkTextbox(win, font=("Consolas", 12), fg_color=C["input"], text_color=C["text"],
                            border_width=1, border_color=C["border"])
        tb.pack(fill="both", expand=True, padx=14, pady=(14, 8))
        lines = [f"Arquivo : {rec['path']}", f"Status  : {STATUS_LABEL.get(rec['status'])}",
                 f"CPF     : {rec['cpf'] or '—'}  ({rec['cpf_status']})  texto original: {rec['cpf_raw'] or '—'}",
                 f"Páginas : {rec['pages']} (lidas até {MAX_PAGES_SCAN})",
                 f"Confiança: {rec['score']}%  ·  Estratégia: {rec['strat'] or '—'}",
                 f"Novo nome: {(rec['base'] + '.pdf') if rec['base'] else '—'}", ""]
        if rec["error"]:
            lines += [f"ERRO: {rec['error']}", ""]
        lines.append("CANDIDATOS A NOME")
        lines += [f"  {c['score']:>3}%  {c['name']}   [{c['strat']}]" for c in rec["cands"]] or ["  (nenhum)"]
        lines += ["", "OBSERVAÇÕES"] + [f"  - {n}" for n in rec["notes"]] if rec["notes"] else []
        lines += ["", "TEXTO (primeiros 2.500 caracteres)", "-" * 60, rec["text"][:2500]]
        tb.insert("1.0", "\n".join(lines))
        row = ctk.CTkFrame(win, fg_color="transparent")
        row.pack(fill="x", padx=14, pady=(0, 12))
        self._btn(row, "Fechar", win.destroy, "grey", 100, 32).pack(side="right")
        self._btn(row, "Abrir no visualizador", lambda: (win.destroy(), self.load_record(rid)),
                  "primary", 180, 32).pack(side="right", padx=8)

    # ══════════════════════════════════════════════════════════
    # KPIs / BOTÕES
    # ══════════════════════════════════════════════════════════
    def _counts(self):
        c = {"total": len(self.records), "AUTO": 0, "REVISAR": 0, "SUPRIMIR": 0, "DONE": 0, "ERRO": 0}
        for r in self.records:
            s = r["status"]
            if s in ("AUTO", "REVISAR", "SUPRIMIR", "ERRO"):
                c[s] += 1
            elif s in ("RENOMEADO", "SUPRIMIDO", "OK"):
                c["DONE"] += 1
        return c

    def _update_kpis(self):
        c = self._counts()
        for k, lbl in self.kpis.items():
            lbl.configure(text=str(c[k]))
        n = c["AUTO"] + c["SUPRIMIR"]
        txt = "⚡  Executar automáticos"
        if n:
            txt = f"⚡  Executar: {c['AUTO']} renomear · {c['SUPRIMIR']} suprimir"
        self.btn_run.configure(text=txt, state="normal" if (n and not self._analysis_running) else "disabled")
        self.btn_undo.configure(state="normal" if self.undo_stack else "disabled")

    def update_navigation_buttons(self):
        tem = len(self.records) > 0 and self.cur_id is not None
        st = "normal" if tem else "disabled"
        for b in (self.btn_prev, self.btn_skip, self.btn_rename, self.btn_flag):
            b.configure(state=st)

    # ══════════════════════════════════════════════════════════
    # VISUALIZADOR
    # ══════════════════════════════════════════════════════════
    def _clear_viewer(self):
        self.textbox.delete("1.0", "end")
        for lb in (self.lbl_file, self.lbl_cpf, self.lbl_conf, self.lbl_sugestao):
            lb.configure(text="—")
        self.opt_cands.configure(values=["—"])
        self.opt_cands.set("—")
        self._set_manual("", prefill=False)

    def _set_manual(self, value, prefill):
        self._prefilling = True
        self.manual_name_var.set(value)
        self._prefilling = False
        self.manual_is_prefill = prefill and bool(value)

    def _on_manual_write(self, *_):
        if not self._prefilling:
            self.manual_is_prefill = False
        self.update_suggestion_label()

    def load_record(self, rid):
        rec = self._rec(rid)
        if not rec:
            return
        self.cur_id = rid
        if not rec["loaded"] and rec["status"] != "ERRO":
            self._analyze_record(rec)
            self._update_row(rid)
        self.textbox.delete("1.0", "end")
        self.textbox.insert("1.0", rec["text"] if rec["text"] else "(sem texto extraído)")
        self._highlight(rec)
        self.lbl_file.configure(text=rec["name"])
        self.update_file_info()
        vals = ["—"] + [f"{c['name']}  ({c['score']}% · {c['strat']})" for c in rec["cands"]]
        self.opt_cands.configure(values=vals)
        self.opt_cands.set("—")
        pre = rec["best"] if rec["status"] in ("REVISAR", "AUTO") and rec["best"] else ""
        self._set_manual(pre, prefill=True)
        self.update_suggestion_label()
        self.update_navigation_buttons()
        if self.tree.exists(str(rid)) and (not self.tree.selection() or self.tree.selection()[0] != str(rid)):
            self._loading = True
            self.tree.selection_set(str(rid))
            self.tree.see(str(rid))
            self._loading = False
        n = "; ".join(rec["notes"])
        if n:
            self.write_log(f"{rec['name']}: {n}")
        self.textbox.focus_set()

    def _text_index(self, text, off):
        line = text.count("\n", 0, off) + 1
        col = off - (text.rfind("\n", 0, off) + 1)
        return f"{line}.{col}"

    def _highlight(self, rec):
        for t in ("hit_name", "hit_cpf"):
            self.textbox.tag_remove(t, "1.0", "end")
        text = unicodedata.normalize("NFC", rec["text"] or "")
        if rec["cpf_raw"]:
            o = text.find(rec["cpf_raw"])
            if o >= 0:
                self.textbox.tag_add("hit_cpf", self._text_index(text, o), self._text_index(text, o + len(rec["cpf_raw"])))
        if rec["best"]:
            o = text.find(rec["best"])
            if o >= 0:
                self.textbox.tag_add("hit_name", self._text_index(text, o), self._text_index(text, o + len(rec["best"])))
                self.textbox.see(self._text_index(text, o))

    def update_file_info(self):
        rec = self._rec(self.cur_id)
        if not rec:
            self.lbl_file.configure(text="—")
            self.lbl_cpf.configure(text="—")
            self.lbl_conf.configure(text="—")
            return
        cpf = rec["cpf"]
        if len(cpf) == 11:
            t = f"{cpf[:3]}.{cpf[3:6]}.{cpf[6:9]}-{cpf[9:]}"
            if rec["cpf_status"] == "invalid":
                t += "  ⚠ dígito inválido"
            self.lbl_cpf.configure(text=t)
        else:
            self.lbl_cpf.configure(text="Não encontrado")
        self.lbl_conf.configure(text=f"{rec['score']}% · {rec['strat'] or '—'}" if rec["best"] else "—")

    def _on_pick_candidate(self, choice):
        rec = self._rec(self.cur_id)
        if not rec or choice == "—":
            return
        idx = self.opt_cands.cget("values").index(choice) - 1
        if 0 <= idx < len(rec["cands"]):
            self._set_manual(rec["cands"][idx]["name"], prefill=False)
            self.update_suggestion_label()

    def _resolve_name(self):
        """Prioridade: manual digitado > seleção de texto > sugestão pré-preenchida pelo motor."""
        manual = self.manual_name_var.get().strip()
        if manual and not self.manual_is_prefill:
            return manual, "manual"
        sel = self.get_selected_text()
        if sel:
            return self.clean_selected_name(sel), "selecao"
        if manual:
            return manual, "motor"
        return "", ""

    def _show_suggestion(self):
        self.update_suggestion_label()

    def update_suggestion_label(self):
        rec = self._rec(self.cur_id)
        if not rec:
            self.lbl_sugestao.configure(text="—")
            return
        nome, _ = self._resolve_name()
        nn = normalize_name(nome) if nome else ""
        if not nn:
            self.lbl_sugestao.configure(text="—")
            return
        self.lbl_sugestao.configure(text=compose_base(rec["cpf"], nn, self.opt_tpl.get()) + ".pdf")

    # ── Eventos de teclado/mouse (v1) ──
    def on_text_selection(self, event=None):
        self.update_suggestion_label()

    def enter_renomear(self, event):
        self.rename_selected()
        return "break"

    def shift_enter_skip(self, event):
        self.skip_pdf()
        return "break"

    def _ctrl_z(self, event=None):
        w = self.app.focus_get()
        if w is not None and w.winfo_class() == "Entry":
            return  # dentro de um campo de texto, Ctrl+Z fica para o próprio campo
        self.undo_last()

    # ══════════════════════════════════════════════════════════
    # NAVEGAÇÃO
    # ══════════════════════════════════════════════════════════
    def _advance(self, from_id):
        order = self._order()
        if not order:
            return
        start = order.index(from_id) + 1 if from_id in order else 0
        for rid in order[start:] + order[:start]:
            if rid != from_id and self.records[rid]["status"] == "REVISAR":
                self.load_record(rid)
                return
        c = self._counts()
        self._update_kpis()
        extra = f" Restam {c['AUTO']} automáticos: use “Executar”." if c["AUTO"] else ""
        self.write_log("Fila de revisão concluída — nenhum PDF pendente." + extra)
        messagebox.showinfo("Concluído", "Não há mais PDFs para revisar." + extra)

    def go_first_review(self, silent=False):
        for rid in self._order():
            if self.records[rid]["status"] == "REVISAR":
                self.load_record(rid)
                return
        if not silent:
            messagebox.showinfo("Revisão", "Nenhum PDF marcado para revisão.")

    def previous_pdf(self):
        if self.cur_id is None:
            self.write_log("Nenhum PDF carregado")
            return
        order = self._order()
        i = order.index(self.cur_id) if self.cur_id in order else 0
        if i <= 0:
            self.write_log("Já está no primeiro PDF")
            return
        self.load_record(order[i - 1])

    def skip_pdf(self):
        rec = self._rec(self.cur_id)
        if not rec:
            self.write_log("Nenhum PDF carregado")
            return
        if rec["status"] not in FINAL_STATES:
            rec["status"] = "PULADO"
        self.write_log(f"Pulado: {rec['name']}")
        self._update_row(rec["id"])
        self._update_kpis()
        self._advance(rec["id"])

    # ══════════════════════════════════════════════════════════
    # FLAG DE SUPRESSÃO
    # ══════════════════════════════════════════════════════════
    def toggle_flag(self):
        rec = self._rec(self.cur_id)
        if not rec or rec["status"] in ("RENOMEADO", "SUPRIMIDO"):
            return
        if rec["status"] == "SUPRIMIR":
            rec["manual_flag"] = False
            rec["_supp_hit"] = False
            rec["_reclass"] = True
            rec["status"] = "PENDENTE"
            self._classify(rec)
            rec["_reclass"] = False
            self.write_log(f"Flag removido: {rec['name']}")
        else:
            rec["manual_flag"] = True
            rec["prev_status"] = rec["status"]
            rec["status"] = "SUPRIMIR"
            self.write_log(f"🚫 Flag de supressão: {rec['name']}")
        self._update_row(rec["id"])
        self._update_kpis()
        if rec["status"] == "SUPRIMIR":
            self._advance(rec["id"])

    # ══════════════════════════════════════════════════════════
    # AÇÕES EM ARQUIVO (rename / suppress) + undo + CSV
    # ══════════════════════════════════════════════════════════
    def _csv_log(self, row):
        if not self.var_csv.get() or not self.root_folder:
            return
        try:
            if not self.csv_path:
                self.csv_path = os.path.join(
                    self.root_folder, f"_log_pdf_renamer_{datetime.now():%Y%m%d_%H%M%S}.csv")
            new = not os.path.exists(self.csv_path)
            with open(self.csv_path, "a", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=";")
                if new:
                    w.writerow(["data_hora", "acao", "origem_da_decisao", "arquivo_origem",
                                "arquivo_destino", "cpf", "nome", "confianca", "estrategia"])
                w.writerow(row)
        except Exception as e:
            self.write_log(f"Aviso: não foi possível gravar o log CSV ({e})")

    def _do_rename(self, rec, base, batch, origin):
        folder = os.path.dirname(rec["path"])
        new_path = unique_path(folder, base, own_path=rec["path"])
        old_path = rec["path"]
        if _same_file(new_path, old_path) and os.path.basename(new_path) == os.path.basename(old_path):
            rec["status"] = "OK"
            return True
        try:
            os.rename(old_path, new_path)
        except Exception as e:
            rec["status"], rec["error"] = "ERRO", str(e)
            self.write_log(f"Erro renomear {rec['name']}: {e}")
            return False
        batch.append({"kind": "rename", "src": old_path, "dst": new_path, "rid": rec["id"],
                      "prev_status": rec["status"]})
        self.write_log(f"✓ {os.path.basename(old_path)}  →  {os.path.basename(new_path)}")
        self._csv_log([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "RENOMEAR", origin,
                       old_path, new_path, rec["cpf"], rec["best"], rec["score"], rec["strat"]])
        rec["path"], rec["name"], rec["status"] = new_path, os.path.basename(new_path), "RENOMEADO"
        rec["base"] = os.path.splitext(rec["name"])[0]
        return True

    def _do_suppress(self, rec, batch):
        mode_move = self.opt_supp.get().startswith("Mover")
        origin = "palavra-chave" if rec.get("_supp_hit") and not rec.get("manual_flag") else "flag manual"
        old_path = rec["path"]
        if not mode_move:
            self._csv_log([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "SUPRIMIR (só marcado)", origin,
                           old_path, "", rec["cpf"], rec["best"], rec["score"], rec["strat"]])
            batch.append({"kind": "mark", "src": old_path, "dst": old_path, "rid": rec["id"],
                          "prev_status": rec["status"]})
            rec["status"] = "SUPRIMIDO"
            self.write_log(f"🚫 Marcado como suprimido (arquivo mantido): {rec['name']}")
            return True
        dest_dir = os.path.join(os.path.dirname(old_path), SUPPRESS_DIR)
        try:
            os.makedirs(dest_dir, exist_ok=True)
            stem = os.path.splitext(rec["name"])[0]
            dst = unique_path(dest_dir, stem)
            shutil.move(old_path, dst)
        except Exception as e:
            rec["status"], rec["error"] = "ERRO", str(e)
            self.write_log(f"Erro suprimir {rec['name']}: {e}")
            return False
        batch.append({"kind": "move", "src": old_path, "dst": dst, "rid": rec["id"], "prev_status": rec["status"]})
        self._csv_log([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "SUPRIMIR (movido)", origin,
                       old_path, dst, rec["cpf"], rec["best"], rec["score"], rec["strat"]])
        self.write_log(f"🚫 Suprimido → {SUPPRESS_DIR}: {rec['name']}")
        rec["path"], rec["status"] = dst, "SUPRIMIDO"
        return True

    def apply_batch(self, confirm=True):
        if self._analysis_running:
            return
        auto = [r for r in self.records if r["status"] == "AUTO"]
        flags = [r for r in self.records if r["status"] == "SUPRIMIR"]
        if not auto and not flags:
            return
        if confirm:
            msg = (f"Renomear {len(auto)} PDFs automaticamente (confiança ≥ {self._thr()}%) "
                   f"e suprimir {len(flags)} com flag?\n\nVocê poderá desfazer com Ctrl+Z.")
            if not messagebox.askyesno("Executar lote", msg):
                return
        batch, ok_r, ok_s = [], 0, 0
        for rec in auto:
            if self._do_rename(rec, rec["base"], batch, "automático"):
                ok_r += 1
        for rec in flags:
            if self._do_suppress(rec, batch):
                ok_s += 1
        if batch:
            self.undo_stack.append(batch)
        self._refresh_tree()
        self._update_kpis()
        self.write_log(f"Lote executado: {ok_r} renomeados, {ok_s} suprimidos."
                       + (f" Log CSV: {self.csv_path}" if self.csv_path else ""))
        self.go_first_review(silent=True)

    def rename_selected(self):
        rec = self._rec(self.cur_id)
        if not rec:
            self.write_log("Nenhum PDF carregado")
            return
        nome, origin = self._resolve_name()
        if not nome:
            self.write_log("Digite um nome ou selecione texto no PDF")
            return
        nn = normalize_name(nome)
        if not nn:
            self.write_log("Nome inválido após normalização")
            return
        sel_info = None
        if origin == "selecao":
            sel_info = self._selection_offset()
        rec["best"] = rec["best"] if origin == "motor" else nome
        base = compose_base(rec["cpf"], nn, self.opt_tpl.get())
        batch = []
        if self._do_rename(rec, base, batch, {"manual": "manual", "selecao": "seleção de texto",
                                              "motor": "sugestão do motor"}[origin]):
            if batch:
                self.undo_stack.append(batch)
            self._update_row(rec["id"])
            self._update_kpis()
            if origin in ("selecao", "manual"):
                self._learn_from_choice(rec, nome, sel_info)
            self._advance(rec["id"])
        else:
            self._update_row(rec["id"])
            messagebox.showerror("Erro", f"Erro ao renomear o arquivo:\n{rec['error']}")

    # ── Aprendizado de rótulo ──
    def _selection_offset(self):
        try:
            r = self.textbox.tag_ranges("sel")
            if not r:
                return None
            full = unicodedata.normalize("NFC", self.textbox.get("1.0", "end-1c"))
            return full, len(self.textbox.get("1.0", r[0]))
        except Exception:
            return None

    def _learn_from_choice(self, rec, nome, sel_info):
        try:
            if sel_info:
                full, off = sel_info
            else:  # nome digitado: procura a ocorrência no texto
                full = unicodedata.normalize("NFC", rec["text"] or "")
                o = norm_key(full).find(norm_key(nome))
                if o < 0:
                    return
                off = o
            known = DEFAULT_LABELS + split_csv_field(self.var_labels.get())
            label = derive_label(full, off, known)
            if not label:
                return
            cur = split_csv_field(self.var_labels.get())
            cur.append(label)
            self.var_labels.set(", ".join(cur))
            self._save_ui_cfg()
            self.write_log(f"Aprendi o rótulo “{label}” — reaplicando nos pendentes…")
            before = self._counts()["AUTO"]
            self.reapply_rules()
            gained = self._counts()["AUTO"] - before
            if gained > 0:
                self.write_log(f"+{gained} PDFs passaram a ser automáticos com o novo rótulo.")
        except Exception as e:
            self.write_log(f"Aviso: aprendizado de rótulo ignorado ({e})")

    # ── Desfazer ──
    def undo_last(self):
        if not self.undo_stack:
            return
        batch = self.undo_stack.pop()
        n_ok = 0
        for op in reversed(batch):
            rec = self.records[op["rid"]]
            try:
                if op["kind"] == "rename":
                    os.rename(op["dst"], op["src"])
                elif op["kind"] == "move":
                    shutil.move(op["dst"], op["src"])
                rec["path"], rec["name"] = op["src"], os.path.basename(op["src"])
                rec["manual_flag"] = False
                rec["_supp_hit"] = bool(check_suppress(rec["text"], self.var_suppkw.get()))
                rec["_reclass"] = True
                rec["status"] = "PENDENTE"
                self._classify(rec)
                rec["_reclass"] = False
                n_ok += 1
            except Exception as e:
                self.write_log(f"Erro ao desfazer {os.path.basename(op['dst'])}: {e}")
        self.write_log(f"↶ Desfeito: {n_ok}/{len(batch)} operações.")
        self._csv_log([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), f"DESFAZER ({n_ok} itens)", "usuário",
                       "", "", "", "", "", ""])
        self._refresh_tree()
        self._update_kpis()


    # ══════════════════════════════════════════════════════════
    # EXPORTAR EXCEL (padrão CPFs_Recibos)
    # ══════════════════════════════════════════════════════════
    def load_base(self):
        path = filedialog.askopenfilename(
            title="Selecione a base (aba BASE: F=Matrícula, G=CPF, H=Nome, W=E-mail)",
            initialdir=self.cfg.get("last_base_dir") or None,
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")])
        if not path:
            return
        try:
            self.base_map, heads = load_base_xlsx(path)
        except Exception as e:
            self.base_map = {}
            self.write_log(f"Erro ao ler a base: {e}")
            messagebox.showerror("Erro", f"Não foi possível ler a base:\n{e}")
            return
        self.base_path = path
        self.cfg["last_base_dir"] = os.path.dirname(path)
        save_config(self.cfg)
        n_email = sum(1 for v in self.base_map.values() if v["email"])
        self.lbl_base.configure(text=f"Base: {os.path.basename(path)} — {len(self.base_map)} CPFs, {n_email} com e-mail")
        self.write_log(f"Base carregada: {len(self.base_map)} CPFs. Cabeçalhos lidos → F: {heads.get('F')} | "
                       f"G: {heads.get('G')} | H: {heads.get('H')} | W: {heads.get('W')}  (confira se são os esperados)")

    def export_excel(self):
        if not self.records:
            messagebox.showwarning("Aviso", "Não há PDFs na tela. Selecione uma pasta primeiro.")
            return
        if self._analysis_running:
            messagebox.showinfo("Aguarde", "A análise ainda está em andamento.")
            return
        default = f"CPFs_Recibos_{datetime.now():%Y-%m}.xlsx"
        out = filedialog.asksaveasfilename(
            title="Salvar relação em Excel", defaultextension=".xlsx", initialfile=default,
            initialdir=self.root_folder or None, filetypes=[("Excel", "*.xlsx")])
        if not out:
            return
        try:
            st = export_relacao(self.records, out, self.base_map)
        except PermissionError:
            messagebox.showerror("Erro", "Não foi possível gravar: feche o arquivo se ele estiver aberto no Excel.")
            return
        except Exception as e:
            self.write_log(f"Erro ao exportar Excel: {e}")
            messagebox.showerror("Erro", f"Erro ao exportar:\n{e}")
            return
        fora = st["total"] - st["cpfs"]
        self.write_log(f"Excel salvo: {out} — {st['cpfs']} em “CPFs” de {st['total']} na tela "
                       f"({fora} fora: {st['sem_cpf']} sem CPF, {st['cpf_invalido']} CPF inválido, "
                       f"{st['dup']} CPF repetido, {st['suprimidos']} suprimidos, {st['sem_nome']} sem nome). "
                       f"E-mail preenchido em {st['com_email']}.")
        if messagebox.askyesno("Exportado", f"{st['cpfs']} CPFs na aba “CPFs” ({fora} ficaram só na aba “Conferência”).\n\nAbrir o arquivo agora?"):
            try:
                if hasattr(os, "startfile"):
                    os.startfile(out)
            except Exception as e:
                self.write_log(f"Não foi possível abrir o arquivo: {e}")

    # ══════════════════════════════════════════════════════════
    # SPLIT PAGE
    # ══════════════════════════════════════════════════════════
    def _build_split_page(self, page):
        top = self._card(page)
        top.pack(fill="x", padx=16, pady=(16, 0))
        self._lbl(top, "Separar PDF em partes por quantidade de páginas", 16, C["primary_dark"], head=True).pack(
            anchor="w", padx=16, pady=(14, 2))
        self._lbl(top, "Selecione um ou vários PDFs, defina as páginas por parte e clique em Separar. "
                       "Cada parte pode ser nomeada sozinha pelo CPF/Nome lidos no próprio texto.", 12,
                  C["muted"]).pack(anchor="w", padx=16, pady=(0, 14))

        src = self._card(page)
        src.pack(fill="x", padx=16, pady=(10, 0))
        self._lbl(src, "ARQUIVO(S) DE ORIGEM", 10).pack(anchor="w", padx=16, pady=(10, 2))
        fr = ctk.CTkFrame(src, fg_color="transparent")
        fr.pack(fill="x", padx=16, pady=(0, 10))
        self.lbl_split_file = ctk.CTkLabel(fr, text="Nenhum arquivo selecionado", font=(self.FB, 13),
                                           text_color=C["text"], anchor="w")
        self.lbl_split_file.pack(side="left", fill="x", expand=True)
        self._btn(fr, "📂  Selecionar PDF(s)", self.select_split_file, "primary", 190, 38).pack(side="right")

        cfg = self._card(page)
        cfg.pack(fill="x", padx=16, pady=(10, 0))
        inn = ctk.CTkFrame(cfg, fg_color="transparent")
        inn.pack(fill="x", padx=16, pady=12)
        tp = ctk.CTkFrame(inn, fg_color="transparent")
        tp.pack(side="left", padx=(0, 30))
        self._lbl(tp, "TOTAL DE PÁGINAS", 10).pack(anchor="w")
        self.lbl_total_pages = ctk.CTkLabel(tp, text="—", font=(self.FH, 20), text_color=C["text"])
        self.lbl_total_pages.pack(anchor="w")
        pps = ctk.CTkFrame(inn, fg_color="transparent")
        pps.pack(side="left", padx=(0, 30))
        self._lbl(pps, "PÁGINAS POR ARQUIVO", 10).pack(anchor="w")
        self.split_pages_var = ctk.StringVar(value="1")
        ctk.CTkEntry(pps, textvariable=self.split_pages_var, font=(self.FBB, 18), width=80, height=40,
                     fg_color=C["input"], border_color=C["border"], text_color=C["text"],
                     corner_radius=6, justify="center").pack(anchor="w", pady=(2, 0))
        rc = ctk.CTkFrame(inn, fg_color="transparent")
        rc.pack(side="left", padx=(0, 30))
        self._lbl(rc, "ARQUIVOS GERADOS", 10).pack(anchor="w")
        self.lbl_result_count = ctk.CTkLabel(rc, text="—", font=(self.FH, 20), text_color=C["primary"])
        self.lbl_result_count.pack(anchor="w")
        of = ctk.CTkFrame(inn, fg_color="transparent")
        of.pack(side="left", fill="x", expand=True)
        self._lbl(of, "PASTA DE SAÍDA", 10).pack(anchor="w")
        self.lbl_output_folder = ctk.CTkLabel(of, text="Subpasta “<prefixo>_separado” ao lado do original",
                                              font=(self.FB, 12), text_color=C["text"])
        self.lbl_output_folder.pack(anchor="w")
        self.split_pages_var.trace_add("write", lambda *_: self._update_split_preview())

        nm = self._card(page)
        nm.pack(fill="x", padx=16, pady=(10, 0))
        self._lbl(nm, "PREFIXO DO NOME DOS ARQUIVOS (opcional — usado quando o nome automático não for confiável)",
                  10).pack(anchor="w", padx=16, pady=(10, 2))
        self.split_prefix_var = ctk.StringVar()
        ctk.CTkEntry(nm, textvariable=self.split_prefix_var, font=(self.FB, 13), height=36, fg_color=C["input"],
                     border_color=C["border"], text_color=C["text"],
                     placeholder_text="Ex: Contracheque_Marco — resultado: Contracheque_Marco_parte1.pdf",
                     placeholder_text_color=C["muted"], corner_radius=6).pack(fill="x", padx=16, pady=(0, 8))
        opts = ctk.CTkFrame(nm, fg_color="transparent")
        opts.pack(fill="x", padx=16, pady=(0, 12))
        self.var_split_auto = ctk.BooleanVar(value=self.cfg["split_auto_name"])
        ctk.CTkCheckBox(opts, text="Nomear cada parte pelo CPF/Nome detectado no texto (usa o limiar e o formato da aba Renomear)",
                        variable=self.var_split_auto, font=(self.FB, 12), text_color=C["text"],
                        fg_color=C["primary"], hover_color=C["primary_hover"],
                        command=self._save_ui_cfg).pack(anchor="w", pady=2)
        self.var_split_supp = ctk.BooleanVar(value=self.cfg["split_suppress_original"])
        ctk.CTkCheckBox(opts, text="Suprimir o PDF original depois de separar (move para _SUPRIMIDOS — reversível)",
                        variable=self.var_split_supp, font=(self.FB, 12), text_color=C["text"],
                        fg_color=C["red"], hover_color=C["red_hover"],
                        command=self._save_ui_cfg).pack(anchor="w", pady=2)

        act = ctk.CTkFrame(page, fg_color="transparent")
        act.pack(fill="x", padx=16, pady=(14, 0))
        self.btn_split = self._btn(act, "✂  Separar PDF", self.execute_split, "green", 220, 46)
        self.btn_split.pack(side="left", expand=True, anchor="e", padx=(0, 6))
        self.btn_send = self._btn(act, "➜  Enviar partes p/ aba Renomear", self.send_split_to_rename, "primary",
                                  270, 46, state="disabled")
        self.btn_send.pack(side="left", expand=True, anchor="w", padx=(6, 0))
        self.split_progress = ctk.CTkProgressBar(page, height=8, progress_color=C["primary"], fg_color=C["track"])
        self.split_progress.set(0)
        self.split_progress.pack(fill="x", padx=16, pady=(10, 0))

        sl = self._card(page)
        sl.pack(fill="both", expand=True, padx=16, pady=(10, 14))
        self._lbl(sl, "LOG", 10).pack(anchor="w", padx=14, pady=(8, 0))
        self.split_log = ctk.CTkTextbox(sl, font=("Consolas", 11), fg_color=C["input"], text_color=C["text"],
                                        border_width=0, corner_radius=6)
        self.split_log.pack(fill="both", expand=True, padx=10, pady=(4, 10))

    def write_split_log(self, text):
        now = datetime.now().strftime("%H:%M:%S")
        self.split_log.insert("end", f"[{now}] {text}\n")
        self.split_log.see("end")

    def select_split_file(self):
        paths = filedialog.askopenfilenames(title="Selecione o(s) PDF(s) para separar",
                                            filetypes=[("PDF", "*.pdf")])
        if not paths:
            return
        self.split_sources = list(paths)
        total = 0
        for p in paths:
            try:
                with open(p, "rb") as f:
                    r = pdflib.PdfReader(f)
                    if getattr(r, "is_encrypted", False):
                        r.decrypt("")
                    n = len(r.pages)
                total += n
                self.write_split_log(f"PDF selecionado: {os.path.basename(p)} — {n} páginas")
            except Exception as e:
                self.write_split_log(f"Erro ao ler PDF {os.path.basename(p)}: {e}")
        self.split_total_pages = total
        self.lbl_split_file.configure(text=os.path.basename(paths[0]) if len(paths) == 1
                                      else f"{len(paths)} arquivos selecionados")
        self.lbl_total_pages.configure(text=str(total))
        self._update_split_preview()

    def _update_split_preview(self):
        if not self.split_sources or self.split_total_pages == 0:
            self.lbl_result_count.configure(text="—")
            return
        try:
            pp = max(1, int(self.split_pages_var.get()))
        except (ValueError, TypeError):
            self.lbl_result_count.configure(text="—")
            return
        count = 0
        for p in self.split_sources:
            try:
                with open(p, "rb") as f:
                    r = pdflib.PdfReader(f)
                    if getattr(r, "is_encrypted", False):
                        r.decrypt("")
                    count += math.ceil(len(r.pages) / pp)
            except Exception:
                pass
        self.lbl_result_count.configure(text=str(count))

    def execute_split(self):
        srcs = [p for p in self.split_sources if os.path.isfile(p)]
        if not srcs:
            messagebox.showwarning("Aviso", "Selecione um PDF primeiro.")
            return
        try:
            pages_per = int(self.split_pages_var.get())
            if pages_per < 1:
                raise ValueError
        except (ValueError, TypeError):
            messagebox.showwarning("Aviso", "Informe um número válido de páginas por arquivo.")
            return
        self._save_ui_cfg()
        auto = bool(self.var_split_auto.get())
        thr, tpl, req = self._thr(), self.opt_tpl.get(), bool(self.var_req_cpf.get())
        rcfg = self._runtime_cfg()
        prefix_in = self.split_prefix_var.get().strip()
        if len(srcs) > 1 and prefix_in:
            self.write_split_log("Vários arquivos: o prefixo é ignorado; cada PDF usa o próprio nome.")
            prefix_in = ""

        self.btn_split.configure(state="disabled")
        self.btn_send.configure(state="disabled")
        total_parts_done, named_auto, suppressed = 0, 0, 0
        try:
            for src in srcs:
                res = split_pdf_file(
                    src, pages_per, prefix=prefix_in, auto=auto, thr=thr, tpl=tpl, require_cpf=req, rcfg=rcfg,
                    suppress_original=bool(self.var_split_supp.get()), log=self.write_split_log,
                    progress=lambda fr: (self.split_progress.set(fr), self.app.update_idletasks()))
                total_parts_done += res["parts"]
                named_auto += res["named_auto"]
                suppressed += 1 if res["original_moved"] else 0
                self.last_split_dir = res["out_dir"]
            self.split_progress.set(1.0)
            msg = f"{total_parts_done} arquivos criados."
            if auto:
                msg += f"\n{named_auto} nomeados automaticamente por CPF/Nome."
            if suppressed:
                msg += f"\n{suppressed} PDF(s) original(is) movido(s) para {SUPPRESS_DIR}."
            self.write_split_log(f"Concluído — {total_parts_done} arquivos. Última pasta: {self.last_split_dir}")
            self.btn_send.configure(state="normal")
            messagebox.showinfo("Concluído", msg + f"\n\nPasta: {self.last_split_dir}")
        except Exception as e:
            self.write_split_log(f"Erro na separação: {e}")
            messagebox.showerror("Erro", f"Erro ao separar o PDF:\n{e}")
        finally:
            self.btn_split.configure(state="normal")

    def send_split_to_rename(self):
        if self.last_split_dir and os.path.isdir(self.last_split_dir):
            self._switch_tab("rename")
            self.load_folder(self.last_split_dir)

    # ══════════════════════════════════════════════════════════
    def run(self):
        self.app.mainloop()


if __name__ == "__main__":
    app = PDFRenamerPro()
    app.run()
