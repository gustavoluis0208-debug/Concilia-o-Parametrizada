"""Conciliação bancária lançamento por lançamento, com leitura parametrizável.

Uso na linha de comando:
    python conciliar.py planilha.xlsx                (detecta abas e colunas sozinho)
    python conciliar.py planilha.xlsx perfil.json    (usa um perfil salvo pelo app)
"""
from __future__ import annotations

import io
import json
import re
import sys
import unicodedata
from collections import Counter
from dataclasses import asdict, dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from itertools import combinations
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


class ErroLeitura(ValueError):
    """Problema ao ler a planilha com os parâmetros escolhidos."""


class ErroValor(ValueError):
    """Valor que não pôde ser interpretado como número."""


# ---------------------------------------------------------------- parâmetros

IGNORAR_PADRAO = ["SALDO", "SDO", "S A L D O", "TOTAL"]

REGRAS_PADRAO = {
    "TAR": "Tarifa bancária: lançar na despesa financeira",
    "IOF": "Imposto sobre operação financeira: lançar na despesa financeira",
    "JUROS": "Juros: conferir o contrato e lançar na despesa financeira",
    "REND": "Rendimento de aplicação: lançar na receita financeira",
    "APLIC": "Movimento de aplicação: conferir a conta de contrapartida",
    "RESGATE": "Resgate de aplicação: conferir a conta de contrapartida",
    "DARF": "Tributo: localizar o título no financeiro e conferir a baixa",
    "FORNECEDOR": "Pagamento a fornecedor: localizar o título no financeiro e conferir a baixa",
}


@dataclass
class Tabela:
    """Como ler uma aba (razão ou extrato)."""
    aba: str = ""
    linha_cabecalho: int = 1          # linha do Excel onde estão os títulos
    col_data: str = ""
    col_historico: str = ""
    col_valor: str = ""               # valor único com sinal (negativo = saída)
    col_debito: str = ""              # usadas quando não há col_valor
    col_credito: str = ""
    debito_positivo: bool = True      # True: débito é entrada; False: débito é saída
    inverter_sinal: bool = False
    ignorar_inicio: list = field(default_factory=lambda: list(IGNORAR_PADRAO))
    filtro_coluna: str = ""
    filtro_valores: list = field(default_factory=list)


@dataclass
class Config:
    razao: Tabela = field(default_factory=Tabela)
    extrato: Tabela = field(default_factory=lambda: Tabela(debito_positivo=False))
    formato_data: str = "dia/mes/ano"     # ou "mes/dia/ano"
    ano_padrao: int = 0                   # para datas escritas sem o ano (0 = não usar)
    tolerancia_dias: int = 3
    max_itens_soma: int = 4
    regras: dict = field(default_factory=lambda: dict(REGRAS_PADRAO))

    def para_json(self) -> str:
        return json.dumps(asdict(self), ensure_ascii=False, indent=2)

    @classmethod
    def de_json(cls, texto: str) -> "Config":
        try:
            d = json.loads(texto)

            def tab(x, padrao):
                campos = {k: v for k, v in x.items() if k in Tabela.__dataclass_fields__}
                return Tabela(**{**asdict(padrao), **campos})

            return cls(
                razao=tab(d["razao"], Tabela()),
                extrato=tab(d["extrato"], Tabela(debito_positivo=False)),
                formato_data=d.get("formato_data", "dia/mes/ano"),
                ano_padrao=int(d.get("ano_padrao", 0)),
                tolerancia_dias=int(d.get("tolerancia_dias", 3)),
                max_itens_soma=int(d.get("max_itens_soma", 4)),
                regras=dict(d.get("regras", REGRAS_PADRAO)),
            )
        except (ValueError, KeyError, TypeError, AttributeError) as erro:
            raise ErroLeitura(f"Perfil inválido: {erro}") from erro


# ---------------------------------------------------------------- leitura crua

def ler_abas(dados: bytes):
    """Lê todas as abas sem interpretar. Devolve (abas, estados).

    Cada aba vira uma tabela com a mesma posição das linhas do Excel
    (índice 0 = linha 1), então os números de linha do relatório batem com a planilha.
    """
    wb = openpyxl.load_workbook(io.BytesIO(dados), data_only=True)
    abas, estados = {}, {}
    for ws in wb.worksheets:
        linhas = [list(r) for r in ws.iter_rows(max_row=min(ws.max_row, 200000), values_only=True)]
        abas[ws.title] = pd.DataFrame(linhas, dtype=object) if linhas else pd.DataFrame()
        estados[ws.title] = ws.sheet_state
    return abas, estados


def com_cabecalho(raw: pd.DataFrame, linha: int) -> pd.DataFrame:
    """Usa a linha `linha` (do Excel) como títulos. A coluna `_linha` guarda a linha original."""
    if linha < 1 or linha > len(raw):
        raise ErroLeitura(f"A linha de títulos ({linha}) está fora da aba, que tem {len(raw)} linhas.")
    titulos, usados = [], Counter()
    for j, v in enumerate(raw.iloc[linha - 1]):
        nome = "" if pd.isna(v) else str(v).strip()
        if not nome:
            nome = f"(coluna {get_column_letter(j + 1)})"
        usados[nome] += 1
        if usados[nome] > 1:
            nome = f"{nome} ({usados[nome]})"
        titulos.append(nome)
    df = raw.iloc[linha:].copy()
    df.columns = titulos
    df.insert(0, "_linha", range(linha + 1, linha + 1 + len(df)))
    return df.reset_index(drop=True)


# ---------------------------------------------------------------- detecção

def normalizar(texto) -> str:
    t = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", " ", t).strip()


SINONIMOS = {
    "data": ["data", "dt", "date"],
    "historico": ["historico", "lancamento", "descricao", "descr", "complemento", "memo", "detalhe"],
    "valor": ["valor", "vlr", "montante", "amount"],
    "debito": ["debito", "deb", "d"],
    "credito": ["credito", "cred", "c"],
    "conta": ["conta"],
}


def campo_de(titulo):
    n = normalizar(titulo)
    for campo, sins in SINONIMOS.items():
        for s in sins:
            if n == s or (len(s) > 1 and n.startswith(s + " ")):
                return campo
    return None


def mapear_colunas(titulos):
    """Devolve ({campo: título}, {campos achados por título completo, não por sigla})."""
    achados = {}
    for t in titulos:
        c = campo_de(t)
        if not c:
            continue
        longo = len(normalizar(t)) > 1
        atual = achados.get(c)
        if atual is None or (longo and not atual[1]):
            achados[c] = (t, longo)
    return {c: v[0] for c, v in achados.items()}, {c for c, v in achados.items() if v[1]}


def detectar_cabecalho(raw: pd.DataFrame, max_linhas: int = 40):
    """Acha a linha de títulos: a que reconhece mais campos (data, histórico, valor...)."""
    melhor_linha, melhor = 1, 0
    for i in range(min(max_linhas, len(raw))):
        campos = {campo_de(v) for v in raw.iloc[i] if isinstance(v, str)} - {None}
        if len(campos) > melhor:
            melhor_linha, melhor = i + 1, len(campos)
    return melhor_linha, melhor


def texto_chave(v) -> str:
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def sugerir_tabela(raw: pd.DataFrame, papel: str, aba: str = "", linha: int | None = None) -> Tabela:
    """Sugere os parâmetros de leitura de uma aba. papel: 'razao' ou 'extrato'."""
    if linha is None:
        linha, _ = detectar_cabecalho(raw)
    t = Tabela(aba=aba, linha_cabecalho=linha, debito_positivo=(papel == "razao"))
    try:
        df = com_cabecalho(raw, linha)
    except ErroLeitura:
        return t
    cols = [c for c in df.columns if c != "_linha"]
    mapa, longos = mapear_colunas(cols)
    t.col_data = mapa.get("data", "")
    t.col_historico = mapa.get("historico", "")
    if "valor" in mapa and not {"debito", "credito"} <= longos:
        t.col_valor = mapa["valor"]
    elif "debito" in mapa or "credito" in mapa:
        t.col_debito = mapa.get("debito", "")
        t.col_credito = mapa.get("credito", "")
    if papel == "razao" and "conta" in mapa:
        contas = Counter(texto_chave(v) for v in df[mapa["conta"]] if texto_chave(v))
        if len(contas) > 1:
            t.filtro_coluna = mapa["conta"]
            t.filtro_valores = [contas.most_common(1)[0][0]]
    return t


def sugerir_config(abas: dict, estados: dict) -> Config:
    """Escolhe sozinho a aba do razão, a do extrato e as colunas de cada uma."""
    infos = []
    for nome, raw in abas.items():
        linha, score = detectar_cabecalho(raw) if len(raw) else (1, 0)
        try:
            _, longos = mapear_colunas(list(com_cabecalho(raw, linha).columns)[1:])
        except ErroLeitura:
            longos = set()
        infos.append({"nome": nome, "linha": linha, "score": score, "longos": longos,
                      "visivel": estados.get(nome) == "visible"})
    cand = [i for i in infos if i["score"] >= 2 and "concilia" not in normalizar(i["nome"])]
    cand.sort(key=lambda i: not i["visivel"])

    def nome_tem(i, *chaves):
        n = normalizar(i["nome"])
        return any(k in n for k in chaves)

    razao = (next((i for i in cand if nome_tem(i, "razao")), None)
             or next((i for i in cand if {"conta", "debito", "credito"} <= i["longos"]), None)
             or (cand[0] if cand else None))
    resto = [i for i in cand if i is not razao]
    extrato = (next((i for i in resto if nome_tem(i, "extrato", "banco", "itau", "bradesco",
                                                  "santander", "caixa", "sicoob", "inter")), None)
               or (resto[0] if resto else None))
    nomes = list(abas)
    if razao is None:
        razao = next((i for i in infos if i["nome"] == nomes[0]), None) if nomes else None
    if extrato is None and len(nomes) > 1:
        extrato = next((i for i in infos if i["nome"] == nomes[1] and i is not razao), razao)
    cfg = Config()
    if razao:
        cfg.razao = sugerir_tabela(abas[razao["nome"]], "razao", razao["nome"], razao["linha"])
    if extrato:
        cfg.extrato = sugerir_tabela(abas[extrato["nome"]], "extrato", extrato["nome"], extrato["linha"])
    return cfg


def aplicar_perfil(perfil: Config, abas: dict, padrao: Config):
    """Usa um perfil salvo se ele combina com a planilha; senão mantém a detecção automática."""
    avisos, cfg = [], padrao
    for papel in ("razao", "extrato"):
        t = getattr(perfil, papel)
        rotulo = "razão" if papel == "razao" else "extrato"
        if t.aba not in abas:
            avisos.append(f"O perfil usa a aba '{t.aba}' ({rotulo}), que não existe nesta planilha. Usei a detecção automática.")
            continue
        try:
            cols = set(com_cabecalho(abas[t.aba], t.linha_cabecalho).columns)
        except ErroLeitura:
            cols = set()
        usadas = {t.col_data, t.col_historico, t.col_valor, t.col_debito, t.col_credito, t.filtro_coluna} - {""}
        faltam = sorted(usadas - cols)
        if faltam:
            avisos.append(f"O perfil ({rotulo}) usa colunas que não existem na aba '{t.aba}': {', '.join(faltam)}. Usei a detecção automática.")
            continue
        setattr(cfg, papel, t)
    cfg.formato_data, cfg.ano_padrao = perfil.formato_data, perfil.ano_padrao
    cfg.tolerancia_dias, cfg.max_itens_soma = perfil.tolerancia_dias, perfil.max_itens_soma
    cfg.regras = perfil.regras
    return cfg, avisos


# ---------------------------------------------------------------- interpretação

def para_data(v, formato="dia/mes/ano", ano_padrao=0):
    """Aceita data do Excel, número serial do Excel e texto (dd/mm/aaaa, dd/mm/aa, aaaa-mm-dd, dd/mm)."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return None
    if isinstance(v, (datetime, pd.Timestamp)):
        return pd.Timestamp(v).normalize()
    if isinstance(v, date):
        return pd.Timestamp(v)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 20000 < v < 80000:
            return pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(v))
        return None
    s = str(v).replace("\xa0", " ").strip()
    mdy = formato == "mes/dia/ano"
    m = re.fullmatch(r"(\d{1,2})[/.\-](\d{1,2})", s)
    if m and ano_padrao:
        a, b = int(m.group(1)), int(m.group(2))
        d, mes = (b, a) if mdy else (a, b)
        try:
            return pd.Timestamp(ano_padrao, mes, d)
        except ValueError:
            return None
    m = re.fullmatch(r"(\d{1,4})[/.\-](\d{1,2})[/.\-](\d{2,4})(?:[ T].*)?", s)
    if not m:
        return None
    a, b, c = m.groups()
    try:
        if len(a) == 4:
            return pd.Timestamp(int(a), int(b), int(c))
        ano = int(c) + (2000 if len(c) == 2 else 0)
        d, mes = (int(b), int(a)) if mdy else (int(a), int(b))
        return pd.Timestamp(ano, mes, d)
    except ValueError:
        return None


def para_centavos(v):
    """Converte número ou texto brasileiro (1.234,56 / (1.234,56) / 1.234,56 D) em centavos.

    Devolve None se a célula está vazia e levanta ErroValor se o texto não é um número.
    """
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return None
    if isinstance(v, bool):
        raise ErroValor(repr(v))
    if isinstance(v, (int, float)):
        return int(round(v * 100))
    original = str(v)
    s = original.replace("\xa0", " ").upper().replace("R$", "").strip()
    if s in ("", "-"):
        return None
    negativo = False
    if s.startswith("(") and s.endswith(")"):
        negativo, s = True, s[1:-1].strip()
    m = re.search(r"\s*([DC])$", s)
    if m:
        negativo = negativo or m.group(1) == "D"
        s = s[:m.start()].strip()
    if s.endswith("-"):
        negativo, s = True, s[:-1].strip()
    if s.startswith("-"):
        negativo, s = True, s[1:].strip()
    elif s.startswith("+"):
        s = s[1:].strip()
    if not re.fullmatch(r"[\d.,\s]+", s) or not re.search(r"\d", s):
        raise ErroValor(repr(original))
    s = s.replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", "") if s.count(",") > 1 else s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")
    try:
        cent = int((Decimal(s) * 100).to_integral_value())
    except InvalidOperation as erro:
        raise ErroValor(repr(original)) from erro
    return -cent if negativo else cent


def ler_tabela(raw: pd.DataFrame, t: Tabela, cfg: Config):
    """Interpreta uma aba. Devolve (movimentos, ignoradas).

    movimentos: linha, data, historico, centavos (entrada positiva, saída negativa)
    ignoradas: linha, historico, motivo, gravidade (Informativo ou Erro)
    """
    df = com_cabecalho(raw, t.linha_cabecalho)
    cols = set(df.columns)
    for rotulo, c in (("data", t.col_data), ("histórico", t.col_historico)):
        if not c:
            raise ErroLeitura(f"Escolha a coluna de {rotulo} na aba '{t.aba}'.")
    if not t.col_valor and not (t.col_debito or t.col_credito):
        raise ErroLeitura(f"Escolha a coluna de valor (ou de débito e crédito) na aba '{t.aba}'.")
    for c in [t.col_data, t.col_historico, t.col_valor, t.col_debito, t.col_credito]:
        if c and c not in cols:
            raise ErroLeitura(f"A coluna '{c}' não existe na aba '{t.aba}' com títulos na linha {t.linha_cabecalho}.")
    if t.filtro_coluna and t.filtro_valores:
        if t.filtro_coluna not in cols:
            raise ErroLeitura(f"A coluna do filtro '{t.filtro_coluna}' não existe na aba '{t.aba}'.")
        alvo = {str(x) for x in t.filtro_valores}
        df = df[df[t.filtro_coluna].map(texto_chave).isin(alvo)]

    prefixos = [p for p in (normalizar(x) for x in t.ignorar_inicio) if p]
    movs, ign = [], []
    for _, r in df.iterrows():
        if all(pd.isna(v) for k, v in r.items() if k != "_linha"):
            continue
        linha = int(r["_linha"])
        h = r[t.col_historico]
        hist = "" if pd.isna(h) else str(h).strip()
        nh = normalizar(hist)
        if any(nh == p or nh.startswith(p + " ") for p in prefixos):
            ign.append((linha, hist, "Linha de saldo ou total (regra de ignorar)", "Informativo"))
            continue
        try:
            if t.col_valor:
                valor = para_centavos(r[t.col_valor])
            else:
                d = para_centavos(r[t.col_debito]) if t.col_debito else None
                c = para_centavos(r[t.col_credito]) if t.col_credito else None
                if d is None and c is None:
                    valor = None
                else:
                    d, c = abs(d or 0), abs(c or 0)
                    valor = d - c if t.debito_positivo else c - d
        except ErroValor as erro:
            ign.append((linha, hist, f"Valor ilegível: {erro}", "Erro"))
            continue
        if valor is None:
            ign.append((linha, hist, "Sem valor (linha informativa)", "Informativo"))
            continue
        if t.inverter_sinal:
            valor = -valor
        if valor == 0:
            ign.append((linha, hist, "Valor zero", "Informativo"))
            continue
        bruto = r[t.col_data]
        data = para_data(bruto, cfg.formato_data, cfg.ano_padrao)
        if data is None:
            texto = texto_chave(bruto)
            if re.fullmatch(r"\d{1,2}[/.\-]\d{1,2}", texto):
                motivo = f"Data sem ano ('{texto}'): informe o ano padrão nos ajustes"
            elif texto:
                motivo = f"Data ilegível: '{texto}'"
            else:
                motivo = "Data vazia"
            ign.append((linha, hist, motivo, "Erro"))
            continue
        movs.append((linha, data, hist, valor))
    movimentos = pd.DataFrame(movs, columns=["linha", "data", "historico", "centavos"])
    movimentos["data"] = pd.to_datetime(movimentos["data"])
    ignoradas = pd.DataFrame(ign, columns=["linha", "historico", "motivo", "gravidade"])
    return movimentos, ignoradas


def checar_sinal(razao: pd.DataFrame, extrato: pd.DataFrame):
    """Quantos valores coincidem com o sinal atual e com o sinal do razão invertido."""
    cr, ce = Counter(razao.centavos), Counter(extrato.centavos)
    normal = sum(min(n, ce[k]) for k, n in cr.items())
    invertido = sum(min(n, ce[-k]) for k, n in cr.items())
    return normal, invertido


# ---------------------------------------------------------------- cruzamento

def casar(razao: pd.DataFrame, extrato: pd.DataFrame, cfg: Config):
    livre_r = {x["linha"]: x for x in razao.to_dict("records")}
    livre_e = {x["linha"]: x for x in extrato.to_dict("records")}
    pares = []

    def registrar(rs, es, tipo):
        pares.append((rs, es, tipo))
        for x in rs:
            del livre_r[x["linha"]]
        for x in es:
            del livre_e[x["linha"]]

    def um_para_um(dias):
        for l in list(livre_r):
            a = livre_r[l]
            op = [b for b in livre_e.values()
                  if b["centavos"] == a["centavos"] and abs((b["data"] - a["data"]).days) <= dias]
            if op:
                b = min(op, key=lambda b: abs((b["data"] - a["data"]).days))
                registrar([a], [b], "Exato" if b["data"] == a["data"] else "Data diferente (conferir)")

    def agrupado(um, varios, um_e_razao):
        for l in list(um):
            alvo = um[l]
            cand = [x for x in varios.values()
                    if x["data"] == alvo["data"] and x["centavos"] * alvo["centavos"] > 0]
            if len(cand) > 30:
                continue
            for n in range(2, cfg.max_itens_soma + 1):
                achou = next((c for c in combinations(cand, n)
                              if sum(x["centavos"] for x in c) == alvo["centavos"]), None)
                if achou:
                    rs, es = ([alvo], list(achou)) if um_e_razao else (list(achou), [alvo])
                    registrar(rs, es, "Soma de linhas (conferir)")
                    break

    um_para_um(0)
    agrupado(livre_r, livre_e, True)
    agrupado(livre_e, livre_r, False)
    um_para_um(cfg.tolerancia_dias)
    return pares, list(livre_r.values()), list(livre_e.values())


def reais(centavos) -> str:
    return f"{centavos / 100:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def diagnosticar(item, outros, lado, cfg, todos_do_lado):
    v = item["centavos"]
    for o in outros:
        perto = abs((o["data"] - item["data"]).days) <= cfg.tolerancia_dias
        if perto and o["centavos"] == -v:
            return f"Possível débito/crédito invertido (ver linha {o['linha']} do outro lado)"
        if perto and o["centavos"] * v > 0:
            dif = abs(o["centavos"] - v)
            if dif <= max(100, abs(v) * 0.01):
                return f"Valor próximo, diferença de R$ {reais(dif)} (ver linha {o['linha']} do outro lado)"
            if dif % 9 == 0 and sorted(str(abs(v))) == sorted(str(abs(o["centavos"]))):
                return f"Possível troca de dígitos, diferença de R$ {reais(dif)} (ver linha {o['linha']} do outro lado)"
    for o in outros:
        dias = abs((o["data"] - item["data"]).days)
        if o["centavos"] == v and dias <= 45:
            return f"Mesmo valor com data {dias} dias diferente (ver linha {o['linha']} do outro lado)"
    if lado == "razão":
        iguais = [x for x in todos_do_lado if x["data"] == item["data"] and x["centavos"] == v]
        if len(iguais) > 1:
            return "Possível lançamento duplicado: há outro lançamento igual no razão na mesma data"
        return "Está no razão e não no extrato: pode ser item em trânsito (cheque, agendamento), data de outro mês ou lançamento indevido"
    palavras = normalizar(item["historico"]).split()
    for chave, sugestao in cfg.regras.items():
        k = normalizar(chave)
        if k and any(p.startswith(k) for p in palavras):
            return "Falta no razão. " + sugestao
    return "Falta no razão: identificar o documento antes de lançar"


# ---------------------------------------------------------------- resultado

@dataclass
class Resultado:
    resumo: pd.DataFrame
    pendencias: pd.DataFrame
    conciliados: pd.DataFrame
    ignoradas: pd.DataFrame
    parametros: pd.DataFrame
    avisos: list
    razao: pd.DataFrame
    extrato: pd.DataFrame


def agora() -> str:
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("America/Sao_Paulo")).strftime("%d/%m/%Y %H:%M")
    except Exception:
        return datetime.now().strftime("%d/%m/%Y %H:%M")


def executar(abas: dict, cfg: Config) -> Resultado:
    for papel, t in (("razão", cfg.razao), ("extrato", cfg.extrato)):
        if t.aba not in abas:
            raise ErroLeitura(f"A aba do {papel} ('{t.aba}') não existe na planilha.")
    razao, ign_r = ler_tabela(abas[cfg.razao.aba], cfg.razao, cfg)
    extrato, ign_e = ler_tabela(abas[cfg.extrato.aba], cfg.extrato, cfg)
    if razao.empty:
        raise ErroLeitura("Nenhum movimento foi lido no razão. Confira a linha de títulos, as colunas e o filtro.")
    if extrato.empty:
        raise ErroLeitura("Nenhum movimento foi lido no extrato. Confira a linha de títulos, as colunas e o filtro.")

    avisos = []
    normal, invertido = checar_sinal(razao, extrato)
    if invertido > normal and invertido >= 2:
        avisos.append(f"O sinal parece invertido: {invertido} valores coincidem com o sinal trocado contra {normal} no sinal atual. "
                      "Marque 'Inverter o sinal' em uma das abas ou revise a opção de débito.")
    elif normal == 0 and invertido == 0:
        avisos.append("Nenhum valor do razão coincide com o extrato. Confira as abas, as colunas, o filtro de conta e o sinal.")

    pares, sobra_r, sobra_e = casar(razao, extrato, cfg)
    todos_r, todos_e = razao.to_dict("records"), extrato.to_dict("records")

    def juntar(itens, f):
        return " + ".join(f(x) for x in itens)

    colunas_conc = ["Tipo", "Data razão", "Linhas razão", "Histórico razão",
                    "Data extrato", "Linhas extrato", "Histórico extrato", "Valor"]
    conc = pd.DataFrame([{
        "Tipo": tipo,
        "Data razão": rs[0]["data"], "Linhas razão": juntar(rs, lambda x: str(x["linha"])),
        "Histórico razão": juntar(rs, lambda x: x["historico"]),
        "Data extrato": es[0]["data"], "Linhas extrato": juntar(es, lambda x: str(x["linha"])),
        "Histórico extrato": juntar(es, lambda x: x["historico"]),
        "Valor": sum(x["centavos"] for x in es) / 100,
    } for rs, es, tipo in pares], columns=colunas_conc)
    conc = conc.assign(_ordem=(conc["Tipo"] == "Exato")).sort_values(
        ["_ordem", "Data razão"], kind="stable").drop(columns="_ordem").reset_index(drop=True)

    colunas_pend = ["Origem", "Linha", "Data", "Histórico", "Valor", "Diagnóstico", "Tratamento (preencher)"]
    pend = []
    for lado, itens, outros, todos, nome in (("razão", sobra_r, sobra_e, todos_r, "Só no razão"),
                                             ("extrato", sobra_e, sobra_r, todos_e, "Só no extrato")):
        for x in itens:
            pend.append([nome, x["linha"], x["data"], x["historico"], x["centavos"] / 100,
                         diagnosticar(x, outros, lado, cfg, todos), ""])
    pend = pd.DataFrame(pend, columns=colunas_pend)
    if len(pend):
        pend = pend.sort_values(["Data", "Origem"], kind="stable").reset_index(drop=True)

    ign = pd.concat([ign_r.assign(Origem="Razão"), ign_e.assign(Origem="Extrato")], ignore_index=True)
    ign = ign.rename(columns={"linha": "Linha", "historico": "Histórico", "motivo": "Motivo",
                              "gravidade": "Gravidade"})[["Origem", "Linha", "Histórico", "Motivo", "Gravidade"]]
    n_erros = int((ign["Gravidade"] == "Erro").sum())
    if n_erros:
        avisos.append(f"{n_erros} linha(s) não puderam ser lidas e ficaram fora da conciliação. Veja a aba 'Linhas ignoradas'.")

    tot_r, tot_e = razao.centavos.sum() / 100, extrato.centavos.sum() / 100
    linhas_resumo = [
        ["Linhas lidas no razão", len(razao)], ["Linhas lidas no extrato", len(extrato)],
        ["Movimento líquido do razão", tot_r], ["Movimento líquido do extrato", tot_e],
        ["Diferença líquida", round(tot_r - tot_e, 2)],
        ["Grupos conciliados", len(pares)],
        ["Grupos a conferir (data diferente ou soma)", sum(t != "Exato" for _, _, t in pares)],
        ["Pendências", len(pend)],
        ["Linhas ignoradas", len(ign)], ["Linhas com erro de leitura", n_erros],
    ]
    resumo = pd.DataFrame(linhas_resumo, columns=["Indicador", "Resultado"], dtype=object)

    def desc(t):
        if t.col_valor:
            valores = f"valor: {t.col_valor}"
        else:
            valores = f"débito: {t.col_debito or '-'}, crédito: {t.col_credito or '-'}, débito é {'entrada' if t.debito_positivo else 'saída'}"
        filtro = f"{t.filtro_coluna} = {', '.join(map(str, t.filtro_valores))}" if t.filtro_coluna and t.filtro_valores else "nenhum"
        return [("Aba", t.aba), ("Linha de títulos", t.linha_cabecalho), ("Coluna de data", t.col_data),
                ("Coluna de histórico", t.col_historico), ("Valores", valores),
                ("Sinal invertido", "sim" if t.inverter_sinal else "não"),
                ("Históricos ignorados que começam com", ", ".join(t.ignorar_inicio) or "nenhum"),
                ("Filtro de linhas", filtro)]
    params = [("Gerado em", agora())]
    params += [(f"Razão: {k}", v) for k, v in desc(cfg.razao)]
    params += [(f"Extrato: {k}", v) for k, v in desc(cfg.extrato)]
    params += [("Formato de data", cfg.formato_data), ("Ano padrão para datas sem ano", cfg.ano_padrao or "não usado"),
               ("Tolerância de datas (dias)", cfg.tolerancia_dias), ("Máximo de linhas somadas", cfg.max_itens_soma)]
    parametros = pd.DataFrame(params, columns=["Parâmetro", "Valor"], dtype=object)
    return Resultado(resumo, pend, conc, ign, parametros, avisos, razao, extrato)


def formatar_aba(ws):
    for linha in ws.iter_rows():
        for c in linha:
            c.font = Font(name="Arial", size=10, bold=c.row == 1, color="FFFFFF" if c.row == 1 else "000000")
            if c.row == 1:
                c.fill = PatternFill("solid", fgColor="1F4E78")
            elif c.is_date:
                c.number_format = "DD/MM/YYYY"
            elif isinstance(c.value, float):
                c.number_format = "#,##0.00;[Red]-#,##0.00"
    for col in ws.columns:
        largura = max(len(str(c.value if c.value is not None else "")) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(largura + 2, 14), 80)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def para_excel(res: Resultado) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl", datetime_format="DD/MM/YYYY") as w:
        for nome, t in (("Resumo", res.resumo), ("Pendências", res.pendencias),
                        ("Conciliados", res.conciliados), ("Linhas ignoradas", res.ignoradas),
                        ("Parâmetros", res.parametros)):
            t.to_excel(w, sheet_name=nome, index=False)
            formatar_aba(w.sheets[nome])
    return buf.getvalue()


# ---------------------------------------------------------------- linha de comando

def main(argv):
    if len(argv) < 2:
        sys.exit('Uso: python conciliar.py "planilha.xlsx" ["perfil.json"]')
    caminho = Path(argv[1])
    abas, estados = ler_abas(caminho.read_bytes())
    cfg = Config.de_json(Path(argv[2]).read_text(encoding="utf-8")) if len(argv) > 2 else sugerir_config(abas, estados)
    try:
        res = executar(abas, cfg)
    except ErroLeitura as erro:
        sys.exit(f"Erro: {erro}")
    saida = caminho.with_name("relatorio_" + caminho.stem + ".xlsx")
    saida.write_bytes(para_excel(res))
    print(res.resumo.to_string(index=False))
    for a in res.avisos:
        print("AVISO:", a)
    if len(res.pendencias):
        print(res.pendencias.drop(columns="Tratamento (preencher)").to_string(index=False))
    print("Relatório salvo em:", saida)


if __name__ == "__main__":
    main(sys.argv)
