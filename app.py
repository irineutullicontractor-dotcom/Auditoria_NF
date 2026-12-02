import io
import re
import datetime
import unicodedata
from collections import defaultdict

import numpy as np
import pandas as pd
import streamlit as st

# =====================================================================
# CONFIGURAÇÃO
# =====================================================================

# Relatório de NF de SERVIÇO: posição das colunas (0 = coluna A)
SERVICO_COLS = {
    'Núm/Série': 0,          # A - Número da NF
    'Emissão': 1,            # B - Data de emissão
    'Competência': 2,        # C - Competência
    'CNPJ emitente': 3,      # D - CNPJ prestador
    'Emitente': 4,           # E - Nome prestador
    'CNPJ Destinatário': 5,  # F - CNPJ tomador
    'Destinatário': 6,       # G - Nome tomador
    'Valor': 7,              # H - Valor do serviço
    'Situação NF': 10,       # K - Situação da NF
}

TOL_SUGESTAO_PEDIDO = 0.10   # pedido sugerido: até 10% de diferença de valor
TOL_DIF_VALOR_ABS = 1.00     # divergência NF x financeiro: acima de R$ 1,00 ...
TOL_DIF_VALOR_PCT = 0.005    # ... e acima de 0,5% do valor da NF

ST_LANCADA = "✅ NF Lançada"
ST_RESOLVIDO = "✅ Resolvido Painel"
ST_INCONS = "🚨 INCONSISTÊNCIA, VERIFICAR DADOS DO LANÇAMENTO"
ST_VERIF = "⚠️ Para Verificação"
ST_CONTRATO = "📄 Vínculo Contratual"
ST_SEM_HIST = "❌ Sem Histórico"
ST_SUBST = "🔄 NF Substituída"
ST_CANC = "❌ NF Cancelada"

ORDEM_STATUS = [ST_INCONS, ST_VERIF, ST_CONTRATO, ST_SEM_HIST,
                ST_SUBST, ST_CANC, ST_RESOLVIDO, ST_LANCADA]
STATUS_RESOLVIDOS = {ST_LANCADA, ST_RESOLVIDO, ST_CANC, ST_SUBST}


# =====================================================================
# FUNÇÕES DE LIMPEZA
# =====================================================================

def to_str(v):
    """Converte para texto tratando NaN e números lidos como decimal (123.0 -> '123')."""
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    s = str(v).strip()
    return "" if s.lower() in ("nan", "none", "nat") else s


def norm(s):
    """Normaliza nome de coluna/texto para comparação: sem acento, sem símbolo, minúsculo."""
    s = to_str(s).replace('º', '').replace('°', '').replace('ª', '')
    s = unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode()
    return re.sub(r'[^a-z0-9]', '', s.lower())


def apenas_numeros(v):
    return "".join(ch for ch in to_str(v) if ch.isdigit())


def limpar_cnpj_cpf(v):
    num = apenas_numeros(v)
    if not num:
        return ""
    if len(num) > 14:
        return num
    return num.zfill(14) if len(num) > 11 else num.zfill(11)


def limpar_cod(v):
    s = to_str(v)
    if " - " in s:
        s = s.split(" - ")[0].strip()
    return s.split('.')[0].lstrip('0')


def normalizar_num_nf(digitos, servico):
    """Remove zeros à esquerda. Em serviço, remove prefixo de ano SÓ em números longos
    (ex.: 2026000000031 -> 31, 2600000006224 -> 6224). NF 2105 continua 2105."""
    if not digitos:
        return ""
    if servico and len(digitos) >= 11:
        m = re.match(r'^(?:20\d{2}|2\d)0+(\d+)$', digitos)
        if m and m.group(1).lstrip('0'):
            return m.group(1).lstrip('0')
    return digitos.lstrip('0')


_SEP_NFS = re.compile(r'\s*(?:[,;|]|\s+e\s+)\s*', re.IGNORECASE)


def extrair_nfs(v, lado, servico):
    """Extrai uma ou mais NFs de uma célula.
    lado='antes' -> '11280/1' vira 11280 (relatório de NF)
    lado='depois' -> 'NFE /11280' ou 'NFE/114' vira 11280 / 114 (Painel e Títulos)
    Células com várias NFs ('NFE/1, NFE/2') retornam todas."""
    s = to_str(v)
    if not s:
        return []
    saida = []
    for parte in _SEP_NFS.split(s):
        if not parte:
            continue
        if '/' in parte:
            parte = parte.split('/')[0] if lado == 'antes' else parte.split('/')[-1]
        n = normalizar_num_nf(apenas_numeros(parte), servico)
        if n:
            saida.append(n)
    return list(dict.fromkeys(saida))


def parse_valor(v):
    if v is None:
        return np.nan
    if isinstance(v, (int, float, np.number)) and not isinstance(v, bool):
        return float(v) if not pd.isna(v) else np.nan
    s = to_str(v).replace('R$', '').replace(' ', '')
    if not s:
        return np.nan
    if ',' in s:
        s = s.replace('.', '').replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return np.nan


def parse_datas(serie):
    try:
        return pd.to_datetime(serie, dayfirst=True, errors='coerce', format='mixed')
    except (TypeError, ValueError):
        return pd.to_datetime(serie, dayfirst=True, errors='coerce')


def brl(v):
    if pd.isna(v):
        return "-"
    return "R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


_PALAVRAS_GENERICAS = {'ltda', 'eireli', 'comercio', 'servicos', 'servico', 'industria', 'brasil',
                       'engenharia', 'construcoes', 'construtora', 'empresa', 'distribuidora',
                       'transportes', 'solucoes', 'equipamentos', 'materiais'}


def nomes_parecidos(a, b):
    """True se os nomes compartilham alguma palavra relevante (>= 5 letras, não genérica)."""
    def palavras(s):
        s = unicodedata.normalize('NFKD', to_str(s)).encode('ascii', 'ignore').decode().lower()
        return {p for p in re.findall(r'[a-z]+', s) if len(p) >= 5 and p not in _PALAVRAS_GENERICAS}
    return bool(palavras(a) & palavras(b))


def chave(cnpj, nf):
    return f"{cnpj}_{nf}" if cnpj and nf else ""


# =====================================================================
# LEITURA DOS RELATÓRIOS
# =====================================================================

@st.cache_data(show_spinner=False)
def ler_excel(conteudo: bytes, header):
    return pd.read_excel(io.BytesIO(conteudo), header=header)


def montar_tabela(raw, linha_cab):
    cols = []
    for j, c in enumerate(raw.iloc[linha_cab].values):
        nome = to_str(c) or f"_col{j}"
        if nome in cols:
            nome = f"{nome}_{j}"
        cols.append(nome)
    df = raw.iloc[linha_cab + 1:].copy()
    df.columns = cols
    return df.reset_index(drop=True)


def achar_coluna(df, nomes, contem=None, obrig=False, arquivo=""):
    mapa = {norm(c): c for c in df.columns}
    for n in nomes:
        if norm(n) in mapa:
            return mapa[norm(n)]
    if contem:
        alvo = [norm(t) for t in contem]
        for c in df.columns:
            if all(t in norm(c) for t in alvo):
                return c
    if obrig:
        disponiveis = ", ".join(str(c) for c in df.columns if not str(c).startswith('_col'))
        raise ValueError(f"Relatório **{arquivo}**: coluna **{nomes[0]}** não encontrada. "
                         f"Colunas disponíveis: {disponiveis}")
    return None


def estruturar_credor(raw):
    for i in range(min(30, len(raw))):
        vals = [to_str(x) for x in raw.iloc[i].values]
        if 'Credor' in vals and ('CNPJ/CPF' in vals or 'CNPJ' in vals):
            df = montar_tabela(raw, i)
            col_cnpj = 'CNPJ/CPF' if 'CNPJ/CPF' in df.columns else 'CNPJ'
            df['Nome_Credor'] = df['Credor'].map(to_str)
            df['Cod_Forn'] = df['Credor'].apply(limpar_cod)
            df['CNPJ_Clean'] = df[col_cnpj].apply(limpar_cnpj_cpf)
            return df[(df['Cod_Forn'] != "") & (df['CNPJ_Clean'] != "")]
    raise ValueError("Relatório **Credores**: não encontrei o cabeçalho com as colunas "
                     "'Credor' e 'CNPJ/CPF' nas 30 primeiras linhas.")


def estruturar_nf_produto(raw):
    registros, cab, cnpj_dest, proc = [], None, "", False
    for vals in raw.itertuples(index=False):
        vals = list(vals)
        a = to_str(vals[0])
        if "CNPJ do destinatário:" in a:
            cnpj_dest = limpar_cnpj_cpf(vals[3]) if len(vals) > 3 else ""
            proc = False
            continue
        if a == "Emitente":
            cab = [to_str(c) for c in vals]
            proc = True
            continue
        if proc and a:
            registros.append([cnpj_dest] + vals)
    if cab is None:
        raise ValueError("Relatório **NF's (Produto)**: não encontrei a linha de cabeçalho "
                         "iniciada por 'Emitente'.")
    cols = ['CNPJ Destinatário']
    for j, c in enumerate(cab):
        nome = c or f"_col{j}"
        if nome in cols:
            nome = f"{nome}_{j}"
        cols.append(nome)
    df = pd.DataFrame(registros, columns=cols)

    out = pd.DataFrame()
    for nome in ['Núm/Série', 'Emissão', 'CNPJ emitente', 'Emitente', 'Valor']:
        out[nome] = df[achar_coluna(df, [nome], obrig=True, arquivo="NF's (Produto)")]
    out['CNPJ Destinatário'] = df['CNPJ Destinatário']
    c_dest = achar_coluna(df, ['Destinatário'])
    out['Destinatário'] = df[c_dest] if c_dest else ""
    c_sit = achar_coluna(df, ['Situação', 'Situação NF', 'Status'])
    out['Situação NF'] = df[c_sit].map(to_str) if c_sit else ""
    c_av = achar_coluna(df, ['Título/Nota fiscal avulsa'])
    out['_avulsa'] = df[c_av].map(to_str) != "" if c_av else False
    return out


def estruturar_nf_servico(df_raw):
    ultima = max(SERVICO_COLS.values())
    if df_raw.shape[1] <= ultima:
        raise ValueError(f"Relatório **NF's (Serviço)**: esperava ao menos {ultima + 1} colunas "
                         f"(até a coluna K), encontrei {df_raw.shape[1]}.")
    out = pd.DataFrame({nome: df_raw.iloc[:, pos] for nome, pos in SERVICO_COLS.items()})
    out['Situação NF'] = out['Situação NF'].map(to_str)
    out['_avulsa'] = False
    # Validação: coluna D precisa ter cara de CNPJ/CPF
    cnpjs = out['CNPJ emitente'].map(apenas_numeros)
    cnpjs = cnpjs[cnpjs != ""]
    if len(cnpjs) and (cnpjs.str.len().isin([11, 12, 13, 14])).mean() < 0.8:
        raise ValueError("Relatório **NF's (Serviço)**: a coluna D não parece conter CNPJ do "
                         "prestador. Verifique se o layout do relatório mudou.")
    return out


def estruturar_titulos(raw):
    for i in range(min(50, len(raw))):
        if norm(raw.iloc[i, 0]) == "item":
            return montar_tabela(raw, i)
    return pd.DataFrame()


def estruturar_contratos(raw):
    """Lê blocos do relatório de contratos. Captura também Obra e Situação quando existirem."""
    registros, atual = [], None

    def valor_linha(vals, pos=3):
        v = to_str(vals[pos]) if len(vals) > pos else ""
        if v:
            return v
        return next((to_str(x) for x in vals[1:] if to_str(x)), "")

    for vals in raw.itertuples(index=False):
        vals = list(vals)
        rot = norm(vals[0])
        if rot == "contrato":
            if atual and atual.get('CNPJ'):
                registros.append(atual)
            atual = {'Contrato': valor_linha(vals), 'CNPJ': "", 'Obra': "", 'Situacao': ""}
        elif atual is not None and rot == "cnpj":
            atual['CNPJ'] = limpar_cnpj_cpf(valor_linha(vals))
        elif atual is not None and rot == "obra":
            atual['Obra'] = valor_linha(vals)
        elif atual is not None and rot in ("situacao", "status"):
            atual['Situacao'] = valor_linha(vals)
    if atual and atual.get('CNPJ'):
        registros.append(atual)
    return pd.DataFrame(registros, columns=['Contrato', 'CNPJ', 'Obra', 'Situacao'])


# =====================================================================
# PROCESSAMENTO
# =====================================================================

def processar(tipo, cod_obra_in, arqs):
    servico = tipo == "Serviço"
    cod_obra = limpar_cod(cod_obra_in)
    hoje = pd.Timestamp(datetime.date.today())
    info, avisos = [], []

    # ---------- 1. CREDORES ----------
    cred = estruturar_credor(ler_excel(arqs['credor'], None))
    mapa_cnpj = dict(zip(cred['Cod_Forn'], cred['CNPJ_Clean']))
    mapa_nome = dict(zip(cred['Cod_Forn'], cred['Nome_Credor']))
    sem_cadastro = {}

    def cnpj_de(cod, rotulo=""):
        if not cod:
            return ""
        c = mapa_cnpj.get(cod, "")
        if not c:
            sem_cadastro.setdefault(cod, to_str(rotulo) or cod)
        return c

    # ---------- 2. NOTAS FISCAIS ----------
    if servico:
        nf = estruturar_nf_servico(ler_excel(arqs['nf'], 0))
    else:
        nf = estruturar_nf_produto(ler_excel(arqs['nf'], None))
    nf['CNPJ emitente'] = nf['CNPJ emitente'].apply(limpar_cnpj_cpf)
    nf['CNPJ Destinatário'] = nf['CNPJ Destinatário'].apply(limpar_cnpj_cpf)
    nf['Núm/Série'] = nf['Núm/Série'].map(to_str)
    nf['nf_limpa'] = nf['Núm/Série'].apply(lambda v: (extrair_nfs(v, 'antes', servico) or [""])[0])
    nf = nf[(nf['CNPJ emitente'] != "") | (nf['nf_limpa'] != "")].reset_index(drop=True)
    nf['raiz'] = nf['CNPJ emitente'].str[:8]
    nf['chave'] = [chave(c, n) for c, n in zip(nf['CNPJ emitente'], nf['nf_limpa'])]
    nf['chave_raiz'] = [chave(r, n) for r, n in zip(nf['raiz'], nf['nf_limpa'])]
    nf['_valor'] = nf['Valor'].apply(parse_valor)
    nf['_emissao'] = parse_datas(nf['Emissão'])
    if nf['_emissao'].notna().mean() > 0.8:
        nf['Emissão'] = nf['_emissao']
    nf['Valor'] = nf['_valor'].where(nf['_valor'].notna(), nf['Valor'])
    chaves_nf = set(nf['chave']) - {""}
    info.append(f"NFs no relatório: {len(nf)}")

    # ---------- 3. PAINEL ----------
    painel = ler_excel(arqs['painel'], 0).copy()
    A = "Painel"
    c_forn = achar_coluna(painel, ['Fornecedor'], obrig=True, arquivo=A)
    c_pnf = achar_coluna(painel, ['N° da Nota fiscal'], obrig=True, arquivo=A)
    c_obra = achar_coluna(painel, ['Obra'], obrig=True, arquivo=A)
    c_pped = achar_coluna(painel, ['N° do Pedido'], obrig=True, arquivo=A)
    c_psit = achar_coluna(painel, ['Situação do pedido'], obrig=True, arquivo=A)
    c_pdt = achar_coluna(painel, ['Data do pedido'], obrig=True, arquivo=A)
    c_pval = achar_coluna(painel, ['Valor da nota fiscal', 'Valor da NF', 'Valor NF'])

    painel['Cod_Forn'] = painel[c_forn].apply(limpar_cod)
    painel['CNPJ'] = [cnpj_de(c, r) for c, r in zip(painel['Cod_Forn'], painel[c_forn])]
    painel['Obra_Clean'] = painel[c_obra].apply(limpar_cod)
    painel['Ped'] = painel[c_pped].apply(limpar_cod)
    painel['nf_list'] = painel[c_pnf].apply(lambda v: extrair_nfs(v, 'depois', servico))
    pe = painel.explode('nf_list').rename(columns={'nf_list': 'nf'})
    pe = pe[pe['nf'].notna() & (pe['CNPJ'] != "")].copy()
    pe['chave'] = pe['CNPJ'] + "_" + pe['nf']
    pe['chave_raiz'] = pe['CNPJ'].str[:8] + "_" + pe['nf']
    doc_painel = pe.drop_duplicates('chave').set_index('chave')[c_pnf].map(to_str).to_dict()
    painel_obra = painel[painel['Obra_Clean'] == cod_obra]

    # ---------- 4. TÍTULOS ----------
    tit = estruturar_titulos(ler_excel(arqs['titulo'], None))
    te = pd.DataFrame(columns=['chave', 'chave_raiz', 'nf', 'CNPJ'])
    doc_tit, valor_fin, dup_chaves = {}, {}, set()
    pedidos_com_titulo = set()
    df_duplicidade = pd.DataFrame()
    c_tval = c_tnum = None
    if tit.empty:
        avisos.append("Relatório de **Títulos**: cabeçalho 'Item' não encontrado. "
                      "Baixa pelo financeiro e checagem de duplicidade NÃO foram feitas.")
    else:
        T = "Títulos"
        c_cred = achar_coluna(tit, ['Credor'], obrig=True, arquivo=T)
        c_doc = achar_coluna(tit, ['Documento'], obrig=True, arquivo=T)
        c_ctoc = achar_coluna(tit, ['CT/OC'])
        c_tval = achar_coluna(tit, ['Valor', 'Valor original', 'Valor do título', 'Valor bruto',
                                    'Valor total'], contem=['valor'])
        c_tnum = achar_coluna(tit, ['Título', 'Titulo', 'N° do título', 'N° título', 'Num. título'])
        tit = tit[tit[c_cred].map(to_str) != ""].copy()
        tit['Cod_Forn'] = tit[c_cred].apply(limpar_cod)
        tit['CNPJ'] = [cnpj_de(c, r) for c, r in zip(tit['Cod_Forn'], tit[c_cred])]
        tit['nf_list'] = tit[c_doc].apply(lambda v: extrair_nfs(v, 'depois', servico))
        te = tit.explode('nf_list').rename(columns={'nf_list': 'nf'})
        te = te[te['nf'].notna() & (te['CNPJ'] != "")].copy()
        te['chave'] = te['CNPJ'] + "_" + te['nf']
        te['chave_raiz'] = te['CNPJ'].str[:8] + "_" + te['nf']
        doc_tit = te.drop_duplicates('chave').set_index('chave')[c_doc].map(to_str).to_dict()
        if c_ctoc:
            pedidos_com_titulo = set(tit[c_ctoc].apply(limpar_cod)) - {""}

        if c_tval:
            te['_v'] = te[c_tval].apply(parse_valor)
            if c_tnum:
                te['_tnum'] = te[c_tnum].map(to_str)
                valor_fin = te.groupby(['chave', '_tnum'])['_v'].sum().groupby(level=0).max().to_dict()
            else:
                valor_fin = te.groupby('chave')['_v'].sum().to_dict()
            info.append(f"Coluna de valor usada nos Títulos: '{c_tval}'")
        else:
            avisos.append("Títulos sem coluna de valor: comparações por valor ficaram desativadas.")

        if c_tnum:
            n_tit = te.groupby('chave')[c_tnum].apply(lambda s: s.map(to_str).nunique())
            dup_chaves = set(n_tit[n_tit > 1].index)
            if dup_chaves:
                cols_orig = [c for c in tit.columns if not c.startswith('_col')
                             and c not in ('Cod_Forn', 'CNPJ', 'nf_list')]
                df_duplicidade = te[te['chave'].isin(dup_chaves)][['chave'] + cols_orig] \
                    .rename(columns={'chave': 'Chave (CNPJ_NF)'}).sort_values('Chave (CNPJ_NF)')
        else:
            avisos.append("Títulos sem coluna 'Título': checagem de duplicidade não foi feita.")

    lanc_painel, lanc_tit = set(pe['chave']), set(te['chave'])
    lanc_global = lanc_painel | lanc_tit
    raiz_global = set(pe['chave_raiz']) | set(te['chave_raiz'])

    # Índices por valor (lançamentos no financeiro e, se houver, no painel)
    idx_nf_valor, idx_cnpj_valor = defaultdict(list), defaultdict(list)
    lanc_valores = dict(valor_fin)
    if c_pval:
        pv = pe.assign(_v=pe[c_pval].apply(parse_valor)).dropna(subset=['_v'])
        for k, v in pv.groupby('chave')['_v'].first().items():
            lanc_valores.setdefault(k, v)
    for k, v in lanc_valores.items():
        if pd.isna(v) or v == 0:
            continue
        cnpj_k, nf_k = k.split("_", 1)
        doc = doc_tit.get(k) or doc_painel.get(k) or nf_k
        idx_nf_valor[(nf_k, round(v, 2))].append((cnpj_k, doc))
        idx_cnpj_valor[(cnpj_k, round(v, 2))].append((nf_k, doc))

    # ---------- 5. PEDIDOS DA OBRA ----------
    rel = ler_excel(arqs['pedidos'], 0).copy()
    P = "Pedidos"
    c_robra = achar_coluna(rel, ['Cód. obra']) or rel.columns[0]
    c_rforn = achar_coluna(rel, ['Cód. fornecedor'], obrig=True, arquivo=P)
    c_rped = achar_coluna(rel, ['Nº do pedido'], obrig=True, arquivo=P)
    c_rst = achar_coluna(rel, ['Status entrega'], obrig=True, arquivo=P)
    c_rdt = achar_coluna(rel, ['Data pedido'], obrig=True, arquivo=P)
    c_rent = achar_coluna(rel, ['Data entregue'])
    c_rnome = achar_coluna(rel, ['Fornecedor', 'Razão social fornecedor'])
    c_rval = achar_coluna(rel, ['Valor total', 'Valor do pedido', 'Valor total do pedido'],
                          contem=['valor', 'total'])

    rel['Obra_Clean'] = rel[c_robra].apply(limpar_cod)
    rel_obra = rel[rel['Obra_Clean'] == cod_obra].copy()
    rel_obra['Cod_Forn'] = rel_obra[c_rforn].apply(limpar_cod)
    rel_obra['CNPJ'] = [cnpj_de(c, c) for c in rel_obra['Cod_Forn']]
    rel_obra['Ped'] = rel_obra[c_rped].apply(limpar_cod)
    if rel_obra.empty and painel_obra.empty:
        avisos.append(f"Nenhum pedido da obra **{cod_obra}** foi encontrado no Painel nem na "
                      "Relação de Pedidos. Confira o código da obra.")

    cnpjs_hist = (set(rel_obra['CNPJ']) | set(painel_obra['CNPJ'])) - {""}

    # Pedidos da obra por fornecedor (Painel + Relação)
    peds_por_cnpj = defaultdict(set)
    for c, p in zip(painel_obra['CNPJ'], painel_obra['Ped']):
        if c and p:
            peds_por_cnpj[c].add(p)
    for c, p in zip(rel_obra['CNPJ'], rel_obra['Ped']):
        if c and p:
            peds_por_cnpj[c].add(p)
    cnpj_do_pedido = {}
    for c, peds in peds_por_cnpj.items():
        for p in peds:
            cnpj_do_pedido.setdefault(p, c)

    # ---------- 6. ABA 4: PEDIDOS EM ABERTO ----------
    encerrados, abertos = set(), []
    for _, r in painel_obra.iterrows():
        stp = to_str(r[c_psit])
        low = stp.lower()
        if any(t in low for t in ("totalmente", "cancelado", "fechado")):
            encerrados.add(r['Ped'])
            continue
        if to_str(r[c_pnf]) or not r['Ped']:
            continue
        abertos.append({'Pedido': r['Ped'], 'Data Confecção': r[c_pdt],
                        'Fornecedor': to_str(r[c_forn]), 'Status Pedido': stp or "Pendente"})
    for _, r in rel_obra.iterrows():
        stp = to_str(r[c_rst])
        low = stp.lower()
        if any(t in low for t in ("totalmente", "atendido", "cancelado")):
            encerrados.add(r['Ped'])
            continue
        if (c_rent and to_str(r[c_rent])) or not r['Ped']:
            continue
        cod_f = r['Cod_Forn']
        if cod_f in mapa_nome:
            forn = mapa_nome[cod_f]
        else:
            nome_f = to_str(r[c_rnome]) if c_rnome else ""
            forn = f"{cod_f} - {nome_f}" if cod_f and nome_f else (cod_f or nome_f)
        abertos.append({'Pedido': r['Ped'], 'Data Confecção': r[c_rdt],
                        'Fornecedor': forn, 'Status Pedido': stp or "Pendente"})

    cols_a4 = ['Pedido', 'Data Confecção', 'Fornecedor', 'Dias em aberto', 'Status Pedido']
    if abertos:
        a4 = pd.DataFrame(abertos)
        a4 = a4[~a4['Pedido'].isin(encerrados)]  # se QUALQUER fonte diz encerrado, sai
        a4['Data Confecção'] = parse_datas(a4['Data Confecção'])
        a4 = a4.groupby('Pedido', as_index=False).agg(
            {'Data Confecção': 'min', 'Fornecedor': 'first', 'Status Pedido': 'first'})
        a4['Dias em aberto'] = (hoje - a4['Data Confecção']).dt.days.fillna(0).astype(int)
        if c_rval:
            vals = rel_obra.assign(_v=rel_obra[c_rval].apply(parse_valor)).groupby('Ped')['_v'] \
                .agg(lambda s: s.iloc[0] if s.nunique() <= 1 else s.sum())
            a4['Valor Pedido'] = a4['Pedido'].map(vals)
            cols_a4 = cols_a4[:3] + ['Valor Pedido'] + cols_a4[3:]
        aba4 = a4[cols_a4].sort_values('Dias em aberto', ascending=False)
    else:
        aba4 = pd.DataFrame(columns=cols_a4)
    pedidos_abertos = set(aba4['Pedido'])

    # Valor dos pedidos em aberto, por fornecedor (para sugerir pedido)
    abertos_por_cnpj = defaultdict(list)
    if 'Valor Pedido' in aba4.columns:
        for p, v in zip(aba4['Pedido'], aba4['Valor Pedido']):
            c = cnpj_do_pedido.get(p)
            if c and pd.notna(v) and v > 0:
                abertos_por_cnpj[c].append((p, v))
    else:
        avisos.append("Relatório de Pedidos sem coluna de valor total: a sugestão de pedido "
                      "por valor ficou desativada.")

    # ---------- 7. CONTRATOS ----------
    cts = estruturar_contratos(ler_excel(arqs['contrato'], None))
    if not cts.empty:
        if (cts['Obra'] != "").any():
            cts = cts[(cts['Obra'] == "") | (cts['Obra'].apply(limpar_cod) == cod_obra)]
            info.append("Contratos filtrados pela obra informada.")
        if (cts['Situacao'] != "").any():
            enc = cts['Situacao'].str.lower().str.contains('cancel|encerr|rescind|finaliz', na=False)
            cts = cts[~enc]
            info.append("Contratos cancelados/encerrados desconsiderados.")
    contratos_por_cnpj = cts.groupby('CNPJ')['Contrato'] \
        .apply(lambda x: ", ".join(sorted(set(x)))).to_dict() if not cts.empty else {}

    # ---------- 8. STATUS DE CADA NF ----------
    nome_por_cnpj = {}
    for cod, c in mapa_cnpj.items():
        nome_por_cnpj.setdefault(c, mapa_nome.get(cod, cod))

    linhas = []
    for r in nf.to_dict('records'):
        k, cnpj, nfn, v = r['chave'], r['CNPJ emitente'], r['nf_limpa'], r['_valor']
        emissao, avulsa, k_raiz = r['_emissao'], bool(r['_avulsa']), r['chave_raiz']
        sit = norm(r['Situação NF'])
        indicios = []
        lancada = avulsa or k in lanc_global

        if 'cancel' in sit:
            status = ST_CANC
        elif 'substitu' in sit:
            status = ST_SUBST
        elif lancada:
            status = ST_LANCADA
        elif k_raiz and k_raiz in raiz_global:
            status = ST_INCONS
            indicios.append("NF lançada em outra filial (mesma raiz de CNPJ)")
        else:
            # Status SEMPRE decidido por CNPJ + nº da NF.
            status = ST_VERIF if cnpj in cnpjs_hist else ST_SEM_HIST
            # Mesmo nº e valor em OUTRO CNPJ: apenas observação (pode ser coincidência).
            if pd.notna(v) and nfn:
                for c2, d2 in idx_nf_valor.get((nfn, round(v, 2)), []):
                    if c2[:8] == cnpj[:8]:
                        continue
                    nome2 = nome_por_cnpj.get(c2, c2)
                    parecido = nomes_parecidos(r['Emitente'], nome2)
                    indicios.append(
                        f"ℹ️ Mesmo nº e valor lançados em '{d2}' no credor {nome2} (CNPJ {c2})"
                        + (" – NOME PARECIDO, conferir cadastro do credor" if parecido
                           else " – CNPJ diferente, provável coincidência"))
                    break

        if status in (ST_CANC, ST_SUBST) and k in lanc_global:
            indicios.append("🚨 NF cancelada/substituída, mas LANÇADA no Painel/Financeiro")

        if status not in STATUS_RESOLVIDOS and pd.notna(v):
            for nf2, d2 in idx_cnpj_valor.get((cnpj, round(v, 2)), []):
                if nf2 != nfn and chave(cnpj, nf2) not in chaves_nf:
                    indicios.append(f"Mesmo fornecedor e valor lançado como '{d2}': conferir nº da NF")
                    break

        vf = valor_fin.get(k)
        if status == ST_LANCADA and vf is not None and pd.notna(vf) and pd.notna(v):
            if abs(vf - v) > max(TOL_DIF_VALOR_ABS, TOL_DIF_VALOR_PCT * abs(v)):
                indicios.append(f"Valor no financeiro {brl(vf)} ≠ NF {brl(v)} "
                                "(conferir retenções/parcelas)")

        if k in dup_chaves:
            indicios.append("🚨 NF em mais de um título no financeiro (ver aba 5)")

        if k in lanc_painel and k in lanc_tit:
            origem = "Painel + Financeiro"
        elif k in lanc_painel:
            origem = "Painel"
        elif k in lanc_tit:
            origem = "Financeiro"
        elif avulsa:
            origem = "NF avulsa"
        else:
            origem = ""

        # Pedidos da obra para o fornecedor
        peds = sorted(peds_por_cnpj.get(cnpj, set()), key=lambda p: (len(p), p))
        sugerido = ""
        if status not in STATUS_RESOLVIDOS and pd.notna(v) and v > 0:
            cand = [(p, pv) for p, pv in abertos_por_cnpj.get(cnpj, [])]
            if cand:
                p, pv = min(cand, key=lambda x: abs(x[1] - v))
                if abs(pv - v) <= TOL_SUGESTAO_PEDIDO * v:
                    sugerido = f"{p} ({brl(pv)})"

        dias = (hoje - emissao).days if status not in STATUS_RESOLVIDOS and pd.notna(emissao) else None

        linhas.append({
            'Status': status,
            'N° da Nota fiscal': doc_painel.get(k) or doc_tit.get(k, ""),
            'Encontrada em': origem,
            'Dias pendente': dias,
            'Indícios': " | ".join(indicios),
            '_peds': peds,
            'Pedido sugerido (valor)': sugerido,
            'Contrato': contratos_por_cnpj.get(cnpj, ""),
        })
    res = pd.concat([nf.reset_index(drop=True), pd.DataFrame(linhas)], axis=1)
    res['Dias pendente'] = pd.to_numeric(res['Dias pendente'], errors='coerce').astype('Int64')

    # Aba 2: pedidos
    res['Pedido'] = res['_peds'].apply(lambda l: ", ".join(l))
    res['Status_Ped'] = res['Status'].replace({ST_LANCADA: ST_RESOLVIDO})

    # Aba 3: contrato + pedidos sem título no financeiro
    def status_ct(r):
        if r['Status'] in (ST_LANCADA, ST_CANC, ST_SUBST, ST_INCONS):
            return r['Status']
        if r['Contrato']:
            return ST_CONTRATO
        return r['Status']
    res['Status_CT'] = res.apply(status_ct, axis=1)

    def pedidos_fin(r):
        if r['Status_CT'] in STATUS_RESOLVIDOS:
            return r['Pedido']
        em_aberto = [p for p in r['_peds'] if p not in pedidos_com_titulo]
        return ", ".join(em_aberto) if em_aberto else "NECESSÁRIO CONFECCIONAR OC"
    res['Pedido_CT'] = res.apply(pedidos_fin, axis=1)

    # ---------- 9. MONTAGEM DAS ABAS ----------
    base = ['Núm/Série', 'CNPJ emitente', 'Emitente', 'Emissão']
    if servico:
        base.append('Competência')
    base.append('Valor')
    extra = ['CNPJ Destinatário', 'Destinatário']
    comum = ['N° da Nota fiscal', 'Encontrada em']
    final = ['Dias pendente', 'Indícios']

    def ordenar(df, col):
        ordem = {s: i for i, s in enumerate(ORDEM_STATUS)}
        return df.assign(_o=df[col].map(ordem).fillna(99), _d=df['Dias pendente'].fillna(-1)) \
            .sort_values(['_o', '_d'], ascending=[True, False]).drop(columns=['_o', '_d'])

    aba1 = ordenar(res, 'Status')[base + comum + ['Status'] + final + extra]
    aba2 = ordenar(res, 'Status_Ped')[base + comum + ['Pedido', 'Pedido sugerido (valor)',
                                                      'Status_Ped'] + final + extra] \
        .rename(columns={'Status_Ped': 'Status'})
    aba3 = ordenar(res, 'Status_CT')[base + comum + ['Pedido_CT', 'Pedido sugerido (valor)',
                                                     'Contrato', 'Status_CT'] + final + extra] \
        .rename(columns={'Status_CT': 'Status', 'Pedido_CT': 'Pedido'})

    resumo = aba3.assign(_v=pd.to_numeric(aba3['Valor'], errors='coerce')) \
        .groupby('Status').agg(Quantidade=('Status', 'size'), Valor=('_v', 'sum')).reset_index()
    resumo['_o'] = resumo['Status'].map({s: i for i, s in enumerate(ORDEM_STATUS)}).fillna(99)
    resumo = resumo.sort_values('_o').drop(columns='_o')

    if sem_cadastro:
        avisos.append(f"{len(sem_cadastro)} fornecedor(es) citados no Painel/Títulos/Pedidos não "
                      "foram encontrados no relatório de Credores (sem CNPJ, não entram no cruzamento).")
    info.append(f"Pedidos da obra em aberto: {len(aba4)}")
    info.append(f"NFs com indício de duplicidade no financeiro: "
                f"{res['chave'].isin(dup_chaves).sum()}")

    return {
        'tipo': tipo, 'obra': cod_obra,
        'resumo': resumo, 'aba1': aba1, 'aba2': aba2, 'aba3': aba3, 'aba4': aba4,
        'aba5': df_duplicidade, 'info': info, 'avisos': avisos,
        'sem_cadastro': pd.DataFrame(sorted(sem_cadastro.items()),
                                     columns=['Código', 'Como aparece no relatório']),
    }


# =====================================================================
# EXPORTAÇÃO EXCEL
# =====================================================================

CORES_STATUS = [
    ("INCONSISTÊNCIA", '#FFC7CE', '#9C0006'),
    ("Para Verificação", '#FFEB9C', '#7F6000'),
    ("Vínculo Contratual", '#DDEBF7', '#1F4E78'),
    ("Sem Histórico", '#EDEDED', '#404040'),
    ("Substituída", '#E4DFEC', '#5B3A7E'),
    ("Cancelada", '#D9D9D9', '#404040'),
    ("✅", '#C6EFCE', '#006100'),
]


def escrever_aba(writer, df, nome):
    df = df.copy()
    df.to_excel(writer, sheet_name=nome, index=False)
    wb, ws = writer.book, writer.sheets[nome]
    f_cab = wb.add_format({'bold': True, 'bg_color': '#1F4E78', 'font_color': 'white',
                           'text_wrap': True, 'valign': 'vcenter', 'border': 1})
    f_moeda = wb.add_format({'num_format': 'R$ #,##0.00'})
    for j, col in enumerate(df.columns):
        ws.write(0, j, col, f_cab)
        amostra = [len(to_str(x)) for x in df[col].head(300)]
        larg = min(max([len(str(col))] + amostra) + 2, 55)
        fmt = f_moeda if col.startswith('Valor') else None
        ws.set_column(j, j, max(larg, 10), fmt)
    ws.freeze_panes(1, 0)
    if len(df):
        ws.autofilter(0, 0, len(df), len(df.columns) - 1)
    if 'Status' in df.columns and len(df):
        j = df.columns.get_loc('Status')
        for texto, bg, fg in CORES_STATUS:
            ws.conditional_format(1, j, len(df), j, {
                'type': 'text', 'criteria': 'containing', 'value': texto,
                'format': wb.add_format({'bg_color': bg, 'font_color': fg})})


def gerar_excel(res):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='xlsxwriter', datetime_format='dd/mm/yyyy',
                        date_format='dd/mm/yyyy') as w:
        escrever_aba(w, res['resumo'], '0. RESUMO')
        ws = w.sheets['0. RESUMO']
        lin = len(res['resumo']) + 3
        ws.write(lin, 0, f"Auditoria NF {res['tipo']} - Obra {res['obra']} - "
                         f"gerada em {datetime.date.today():%d/%m/%Y}")
        for i, t in enumerate(res['info'] + [re.sub(r'\*\*', '', a) for a in res['avisos']]):
            ws.write(lin + 1 + i, 0, t)
        escrever_aba(w, res['aba1'], '1. PAINEL')
        escrever_aba(w, res['aba2'], '2. PEDIDOS')
        escrever_aba(w, res['aba3'], '3. CONTRATO')
        escrever_aba(w, res['aba4'], '4. EM ABERTO')
        if not res['aba5'].empty:
            escrever_aba(w, res['aba5'], '5. DUPLICIDADE')
        if not res['sem_cadastro'].empty:
            escrever_aba(w, res['sem_cadastro'], '6. SEM CADASTRO')
    return out.getvalue()


# =====================================================================
# INTERFACE
# =====================================================================

def main():
    st.set_page_config(page_title="Auditoria Interna NF", layout="wide")
    st.title("📊 Auditoria Interna NF")

    tipo = st.radio("Tipo de NF", ["Produto", "Serviço"], horizontal=True)
    servico = tipo == "Serviço"

    st.markdown(f"""
### Regra de Baixas Globais:
- **Baixa Automática:** NFs lançadas no **Painel** + **Títulos/Financeiro** (todas as obras).
- **Status Pendentes e Pedidos:** filtrado **exclusivamente pela SUA OBRA**.
- **Status sempre por CNPJ + nº da NF.** Coluna *Indícios* (só informativa): mesmo nº/valor em outro CNPJ, nº possivelmente digitado errado,
  divergência de valor com o financeiro e NF em mais de um título (duplicidade).
- **Aba 4. EM ABERTO:** pedidos ativos da obra sem NF/entrada vinculada (desconsidera cancelados/encerrados).
### Instruções de uso:
1. Relatório de **NF's** – {"fornecido a cada 10 dias no servidor (1 por período)." if servico else "mês vigente, empresa pertinente ao CNPJ."}
2. Relatório de **Credores**.
3. **Painel** e 4. **Pedidos** – no mínimo 90 dias atrás até hoje.
5. **Contratos** – de 01/01/2020 até hoje.
6. **Títulos**.
""")

    codigo_obra = st.text_input("📍 Informe o código numérico da sua obra (Ex: 2):", value="").strip()

    lbl_nf = ("1. Relatório de NF's (Serviço) – Fornecido a cada 10 dias no servidor." if servico else
              "1. Relatório de NF's – Home / Notas Fiscais / Recepção de NF-e / Relatórios / "
              "Notas Fiscais Recebidas.")
    c1, c2 = st.columns(2)
    with c1:
        f_nf = st.file_uploader(lbl_nf, type=['xlsx'], key=f"nf_{tipo}")
        f_cred = st.file_uploader("2. Relatório de Credores – Home / Mais Opções / Apoio / Relatórios / "
                                  "Pessoas / Credores.", type=['xlsx'])
        f_painel = st.file_uploader("3. Relatório Painel – Home / Suprimentos / Compras / "
                                    "Painel de Compras (Novo).", type=['xlsx'])
    with c2:
        f_ped = st.file_uploader("4. Relatório Pedidos – Home / Suprimentos / Compras / Relatórios / "
                                 "Pedidos de compra / Relação de Pedidos de Compra (Novo).", type=['xlsx'])
        f_ct = st.file_uploader("5. Relatório Contrato – Home / Suprimentos / Contratos e Medições / "
                                "Relatórios / Contratos / Emissão de Contratos.", type=['xlsx'])
        f_tit = st.file_uploader("6. Relatório Título – Home / Financeiro / Contas a Pagar / "
                                 "Relatórios / Títulos por Data.", type=['xlsx'])

    if st.button("🚀 Iniciar Auditoria", type="primary"):
        arquivos = {"NF's": f_nf, "Credores": f_cred, "Painel": f_painel,
                    "Pedidos": f_ped, "Contratos": f_ct, "Títulos": f_tit}
        faltando = [n for n, f in arquivos.items() if f is None]
        if not codigo_obra:
            st.error("⚠️ Digite o código numérico da sua obra antes de iniciar.")
        elif faltando:
            st.error("⚠️ Carregue os relatórios que faltam: " + ", ".join(faltando))
        else:
            try:
                with st.spinner("Cruzando relatórios..."):
                    res = processar(tipo, codigo_obra, {
                        'nf': f_nf.getvalue(), 'credor': f_cred.getvalue(),
                        'painel': f_painel.getvalue(), 'pedidos': f_ped.getvalue(),
                        'contrato': f_ct.getvalue(), 'titulo': f_tit.getvalue()})
                    res['excel'] = gerar_excel(res)
                st.session_state['resultado'] = res
            except ValueError as e:
                st.session_state.pop('resultado', None)
                st.error(f"❌ {e}")

    res = st.session_state.get('resultado')
    if not res or res['tipo'] != tipo:
        return

    st.success(f"✅ Auditoria de {res['tipo']} gerada para a Obra {res['obra']}!")
    st.download_button("📥 Baixar Relatório Auditoria", res['excel'],
                       f"AUDITORIA_NF_{res['tipo'].upper().replace('Ç', 'C')}_OBRA_{res['obra']}.xlsx",
                       type="primary")
    for a in res['avisos']:
        st.warning(a)

    a3 = res['aba3']
    pend = a3[~a3['Status'].isin(STATUS_RESOLVIDOS)]
    valor_pend = pd.to_numeric(pend['Valor'], errors='coerce').sum()
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("NFs analisadas", len(a3))
    m2.metric("Pendentes de tratativa", len(pend))
    m3.metric("Valor pendente", brl(valor_pend))
    m4.metric("Com indícios", int((a3['Indícios'] != "").sum()))

    st.subheader("Resumo por status")
    st.dataframe(res['resumo'], hide_index=True,
                 column_config={'Valor': st.column_config.NumberColumn(format="R$ %.2f")})

    st.subheader("NFs para tratativa")
    opcoes = [s for s in ORDEM_STATUS if s in set(a3['Status'])]
    padrao = [s for s in opcoes if s not in STATUS_RESOLVIDOS]
    filtro = st.multiselect("Filtrar status", opcoes, default=padrao)
    so_indicios = st.checkbox("Mostrar só NFs com indícios")
    vis = a3[a3['Status'].isin(filtro)]
    if so_indicios:
        vis = vis[vis['Indícios'] != ""]
    st.dataframe(vis, hide_index=True, width="stretch",
                 column_config={'Valor': st.column_config.NumberColumn(format="R$ %.2f"),
                                'Emissão': st.column_config.DateColumn(format="DD/MM/YYYY")})

    with st.expander(f"Pedidos em aberto da obra ({len(res['aba4'])})"):
        st.dataframe(res['aba4'], hide_index=True, width="stretch")
    if not res['aba5'].empty:
        with st.expander(f"🚨 Possíveis duplicidades no financeiro ({res['aba5'].iloc[:, 0].nunique()} NFs)"):
            st.dataframe(res['aba5'], hide_index=True, width="stretch")
    if not res['sem_cadastro'].empty:
        with st.expander(f"Fornecedores sem cadastro em Credores ({len(res['sem_cadastro'])})"):
            st.dataframe(res['sem_cadastro'], hide_index=True)
    with st.expander("Detalhes do processamento"):
        for i in res['info']:
            st.write("• " + i)


if __name__ == "__main__":
    main()
