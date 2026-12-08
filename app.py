"""Conciliação bancária: página web (Streamlit) com leitura parametrizável."""
import pandas as pd
import streamlit as st

import conciliar as cc

st.set_page_config(page_title="Conciliação bancária", layout="wide")
S = st.session_state

MODOS = {"valor": "Uma coluna de valor (negativo = saída)", "debcred": "Colunas separadas de débito e crédito"}
FORMATOS = {"dia/mes/ano": "dia/mês/ano (brasileiro)", "mes/dia/ano": "mês/dia/ano (americano)"}
DEBITO = ["Entrada (aumenta o saldo)", "Saída (diminui o saldo)"]


# ------------------------------------------------------------ utilidades

@st.cache_data(show_spinner="Lendo a planilha...")
def abrir(dados: bytes):
    return cc.ler_abas(dados)


def br(v):
    return "" if pd.isna(v) else cc.reais(round(v * 100))


def para_tela(df, datas=(), valores=()):
    d = df.copy()
    for c in datas:
        if c in d:
            d[c] = d[c].dt.strftime("%d/%m/%Y")
    for c in valores:
        if c in d:
            d[c] = d[c].map(br)
    return d


def cru_para_tela(raw, n=15):
    d = raw.head(n).astype(str).replace({"None": "", "nan": "", "NaT": ""})
    d.index = range(1, len(d) + 1)
    d.index.name = "Linha"
    d.columns = [cc.get_column_letter(i + 1) for i in range(d.shape[1])]
    return d


# ------------------------------------------------------------ estado das opções

def semear_colunas(p, t, com_linha=True):
    if com_linha:
        S[p + "_linha"] = t.linha_cabecalho
        S[p + "_linha_prev"] = t.linha_cabecalho
    S[p + "_data"] = t.col_data
    S[p + "_hist"] = t.col_historico
    S[p + "_modo"] = "valor" if t.col_valor or not (t.col_debito or t.col_credito) else "debcred"
    S[p + "_valor"] = t.col_valor
    S[p + "_deb"] = t.col_debito
    S[p + "_cred"] = t.col_credito
    S[p + "_debpos"] = DEBITO[0] if t.debito_positivo else DEBITO[1]
    S[p + "_inv"] = t.inverter_sinal
    S[p + "_ign"] = ", ".join(t.ignorar_inicio)
    S[p + "_fcol"] = t.filtro_coluna
    S[p + "_fval"] = list(t.filtro_valores)


def semear(cfg):
    for p in ("razao", "extrato"):
        t = getattr(cfg, p)
        S[p + "_aba"] = t.aba
        S[p + "_aba_prev"] = t.aba
        semear_colunas(p, t)
    S["g_fmt"] = cfg.formato_data
    S["g_ano"] = cfg.ano_padrao
    S["g_tol"] = cfg.tolerancia_dias
    S["g_max"] = cfg.max_itens_soma
    S["g_regras"] = "\n".join(f"{k} = {v}" for k, v in cfg.regras.items())


def tabela_do_estado(p):
    valor = S[p + "_modo"] == "valor"
    return cc.Tabela(
        aba=S[p + "_aba"], linha_cabecalho=int(S[p + "_linha"]),
        col_data=S[p + "_data"], col_historico=S[p + "_hist"],
        col_valor=S[p + "_valor"] if valor else "",
        col_debito="" if valor else S[p + "_deb"], col_credito="" if valor else S[p + "_cred"],
        debito_positivo=S[p + "_debpos"] == DEBITO[0], inverter_sinal=bool(S[p + "_inv"]),
        ignorar_inicio=[x.strip() for x in S[p + "_ign"].split(",") if x.strip()],
        filtro_coluna=S[p + "_fcol"], filtro_valores=list(S[p + "_fval"]),
    )


def config_do_estado():
    regras = {}
    for linha in S["g_regras"].splitlines():
        if "=" in linha:
            k, v = linha.split("=", 1)
            if k.strip() and v.strip():
                regras[k.strip().upper()] = v.strip()
    return cc.Config(razao=tabela_do_estado("razao"), extrato=tabela_do_estado("extrato"),
                     formato_data=S["g_fmt"], ano_padrao=int(S["g_ano"]),
                     tolerancia_dias=int(S["g_tol"]), max_itens_soma=int(S["g_max"]), regras=regras)


def escolha(rotulo, chave, opcoes, vazio=False, ajuda=None):
    """Lista de colunas que nunca guarda uma opção que deixou de existir."""
    lista = ([""] if vazio else []) + opcoes
    if S.get(chave) not in lista:
        S[chave] = lista[0] if lista else ""
    st.selectbox(rotulo, lista, key=chave, format_func=lambda x: x or "(nenhuma)", help=ajuda)


# ------------------------------------------------------------ bloco de uma aba

def bloco(p, titulo, nomes, abas, estados):
    st.subheader(titulo)
    st.selectbox("Aba", nomes, key=p + "_aba",
                 format_func=lambda n: n + (" (oculta)" if estados[n] != "visible" else ""))
    aba = S[p + "_aba"]
    raw = abas[aba]
    if aba != S[p + "_aba_prev"]:
        semear_colunas(p, cc.sugerir_tabela(raw, p, aba))
        S[p + "_aba_prev"] = aba

    with st.expander("Ver as primeiras linhas da aba"):
        st.dataframe(cru_para_tela(raw))
    st.number_input("Linha onde estão os títulos das colunas", min_value=1, max_value=max(1, len(raw)),
                    step=1, key=p + "_linha",
                    help="O número da linha no Excel. Ajuste se houver título ou cabeçalho do relatório acima da tabela.")
    if int(S[p + "_linha"]) != S[p + "_linha_prev"]:
        semear_colunas(p, cc.sugerir_tabela(raw, p, aba, int(S[p + "_linha"])), com_linha=False)
        S[p + "_linha_prev"] = int(S[p + "_linha"])
    try:
        colunas = [c for c in cc.com_cabecalho(raw, int(S[p + "_linha"])).columns if c != "_linha"]
    except cc.ErroLeitura as erro:
        st.error(str(erro))
        return

    escolha("Coluna da data", p + "_data", colunas)
    escolha("Coluna do histórico (descrição)", p + "_hist", colunas)
    st.radio("Como os valores aparecem?", list(MODOS), key=p + "_modo", format_func=MODOS.get)
    if S[p + "_modo"] == "valor":
        escolha("Coluna do valor", p + "_valor", colunas)
    else:
        escolha("Coluna de débito", p + "_deb", colunas, vazio=True)
        escolha("Coluna de crédito", p + "_cred", colunas, vazio=True)
        st.radio("O débito é", DEBITO, key=p + "_debpos",
                 help="No razão de uma conta de banco, o débito é entrada. No extrato do banco, o débito é saída.")
    st.checkbox("Inverter o sinal dos valores desta aba", key=p + "_inv")
    st.text_input("Ignorar históricos que começam com", key=p + "_ign",
                  help="Separe por vírgula. Serve para saldos e totais que não são movimentos.")

    with st.expander("Filtrar linhas (ex.: várias contas na mesma aba)", expanded=bool(S[p + "_fcol"])):
        escolha("Filtrar pela coluna", p + "_fcol", colunas, vazio=True)
        if S[p + "_fcol"]:
            df = cc.com_cabecalho(raw, int(S[p + "_linha"]))
            freq = pd.Series([cc.texto_chave(v) for v in df[S[p + "_fcol"]] if cc.texto_chave(v)]).value_counts()
            opcoes = list(freq.index[:200])
            S[p + "_fval"] = [v for v in S[p + "_fval"] if v in opcoes]
            st.multiselect("Manter só estes valores", opcoes, key=p + "_fval")
            if len(opcoes) > 1 and not S[p + "_fval"]:
                st.warning("Escolha ao menos um valor, senão o filtro não é aplicado.")
        else:
            S[p + "_fval"] = []


# ------------------------------------------------------------ página

st.title("Conciliação bancária")
st.caption("Envie a planilha, confira como o app leu as abas e concilie. A planilha é processada em memória e não é gravada pelo app.")

with st.sidebar:
    st.header("Perfil de leitura")
    st.caption("Salve as escolhas de abas e colunas e carregue de novo quando a planilha tiver o mesmo layout.")
    perfil_arq = st.file_uploader("Carregar perfil salvo (.json)", type="json")

arquivo = st.file_uploader("Planilha (.xlsx)", type="xlsx")
if not arquivo:
    st.info("Envie uma planilha para começar.")
    st.stop()

dados = arquivo.getvalue()
try:
    abas, estados = abrir(dados)
except Exception as erro:
    st.error(f"Não foi possível abrir o arquivo. Confirme que é um .xlsx válido. Detalhe: {erro}")
    st.stop()
if not abas:
    st.error("A planilha não tem abas.")
    st.stop()

perfil, perfil_bytes = None, b""
if perfil_arq:
    perfil_bytes = perfil_arq.getvalue()
    try:
        perfil = cc.Config.de_json(perfil_bytes.decode("utf-8"))
    except (cc.ErroLeitura, UnicodeDecodeError) as erro:
        st.sidebar.error(f"Perfil não pôde ser lido: {erro}")

assinatura = (arquivo.name, len(dados), len(perfil_bytes), perfil is not None)
if S.get("_assinatura") != assinatura:
    padrao = cc.sugerir_config(abas, estados)
    avisos_perfil = []
    if perfil:
        padrao, avisos_perfil = cc.aplicar_perfil(perfil, abas, padrao)
    semear(padrao)
    S["_assinatura"] = assinatura
    S["_resultado"] = None
    S["_avisos_perfil"] = avisos_perfil
for a in S.get("_avisos_perfil", []):
    st.warning(a)
if perfil and not S.get("_avisos_perfil"):
    st.success("Perfil de leitura aplicado.")

st.header("1. Como ler a planilha")
st.caption("O app já tentou reconhecer as abas e as colunas. Confira e corrija o que for preciso.")
nomes = list(abas)
col_r, col_e = st.columns(2)
with col_r:
    bloco("razao", "Razão (sistema)", nomes, abas, estados)
with col_e:
    bloco("extrato", "Extrato (banco)", nomes, abas, estados)

with st.expander("Ajustes de datas e do cruzamento"):
    c1, c2, c3, c4 = st.columns(4)
    c1.selectbox("Formato das datas em texto", list(FORMATOS), key="g_fmt", format_func=FORMATOS.get)
    c2.number_input("Ano para datas sem ano (0 = não usar)", min_value=0, max_value=2100, step=1, key="g_ano",
                    help="Use quando o extrato traz só dia e mês, como 03/11.")
    c3.number_input("Tolerância de datas (dias)", min_value=0, max_value=30, step=1, key="g_tol")
    c4.number_input("Máximo de linhas somadas", min_value=2, max_value=6, step=1, key="g_max",
                    help="Quantas linhas de um lado podem ser somadas para fechar com uma linha do outro.")
    st.text_area("Sugestões por palavra do histórico (uma por linha, no formato PALAVRA = sugestão)",
                 key="g_regras", height=140)

cfg = config_do_estado()
with st.sidebar:
    st.download_button("Baixar perfil de leitura (.json)", cfg.para_json(), "perfil_leitura.json",
                       mime="application/json")

# ------------------------------------------------------------ prévia da leitura

st.header("2. Prévia da leitura")
leitura = {}
for p, rotulo in (("razao", "Razão"), ("extrato", "Extrato")):
    try:
        leitura[p] = cc.ler_tabela(abas[getattr(cfg, p).aba], getattr(cfg, p), cfg)
    except cc.ErroLeitura as erro:
        st.error(f"{rotulo}: {erro}")
if len(leitura) < 2:
    st.stop()

colunas = st.columns(2)
for col, p, rotulo in zip(colunas, ("razao", "extrato"), ("Razão", "Extrato")):
    mov, ign = leitura[p]
    erros = ign[ign.gravidade == "Erro"]
    with col:
        st.markdown(f"**{rotulo}**: {len(mov)} movimentos lidos, saldo líquido R$ {br(mov.centavos.sum() / 100)}, "
                    f"{len(ign)} linhas ignoradas")
        if len(mov):
            st.dataframe(para_tela(mov.assign(valor=mov.centavos / 100)[["linha", "data", "historico", "valor"]]
                                   .rename(columns={"linha": "Linha", "data": "Data", "historico": "Histórico", "valor": "Valor"}),
                                   datas=["Data"], valores=["Valor"]).head(8),
                         hide_index=True)
        if len(erros):
            st.warning(f"{len(erros)} linha(s) com erro de leitura. Ajuste as colunas, o formato da data ou o ano padrão.")
            st.dataframe(erros.rename(columns={"linha": "Linha", "historico": "Histórico", "motivo": "Motivo"})
                         [["Linha", "Histórico", "Motivo"]], hide_index=True)
        if len(ign) > len(erros):
            with st.expander("Linhas ignoradas sem erro (saldos, totais, linhas sem valor)"):
                st.dataframe(ign[ign.gravidade != "Erro"].rename(columns={"linha": "Linha", "historico": "Histórico", "motivo": "Motivo"})
                             [["Linha", "Histórico", "Motivo"]], hide_index=True)

(razao, _), (extrato, _) = leitura["razao"], leitura["extrato"]
if len(razao) and len(extrato):
    normal, invertido = cc.checar_sinal(razao, extrato)
    if invertido > normal and invertido >= 2:
        st.warning(f"O sinal parece invertido: {invertido} valores coincidem com o sinal trocado, contra {normal} no sinal atual. "
                   "Marque 'Inverter o sinal' em uma das abas ou revise a opção do débito.")
    elif normal == 0:
        st.warning("Nenhum valor do razão coincide com o extrato. Confira as abas, as colunas, o filtro de conta e o sinal.")

# ------------------------------------------------------------ conciliação

st.header("3. Conciliação")
chave = (assinatura, cfg.para_json())
if st.button("Conciliar", type="primary"):
    try:
        resultado = cc.executar(abas, cfg)
        S["_resultado"] = (chave, resultado, cc.para_excel(resultado))
    except cc.ErroLeitura as erro:
        S["_resultado"] = None
        st.error(str(erro))

guardado = S.get("_resultado")
if guardado and guardado[0] == chave:
    _, res, excel = guardado
    resumo = dict(zip(res.resumo["Indicador"], res.resumo["Resultado"]))
    m = st.columns(4)
    m[0].metric("Grupos conciliados", resumo["Grupos conciliados"])
    m[1].metric("A conferir", resumo["Grupos a conferir (data diferente ou soma)"])
    m[2].metric("Linhas pendentes", resumo["Pendências"])
    m[3].metric("Diferença líquida (R$)", br(resumo["Diferença líquida"]))
    for a in res.avisos:
        st.warning(a)
    st.subheader("Pendências")
    if len(res.pendencias):
        st.dataframe(para_tela(res.pendencias.drop(columns="Tratamento (preencher)"), datas=["Data"], valores=["Valor"]),
                     hide_index=True)
    else:
        st.success("Nenhuma pendência encontrada.")
    with st.expander("Conciliados (os que pedem conferência aparecem primeiro)"):
        st.dataframe(para_tela(res.conciliados, datas=["Data razão", "Data extrato"], valores=["Valor"]),
                     hide_index=True)
    st.download_button("Baixar relatório em Excel", excel, "relatorio_conciliacao.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
elif guardado:
    st.info("Os parâmetros mudaram desde a última conciliação. Clique em Conciliar para atualizar.")
