# streamlit_app.py
import io
import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go


st.set_page_config(page_title="Dashboard de Frutas", layout="wide")
st.title("CONE: Dashboard do processo logístico interno")


st.text("Este dashboard consolida os principais indicadores logísticos da CONE em uma única plataforma, permitindo acompanhar a operação. Ele foi desenvolvido para apoiar decisões táticas e estratégicas, oferecendo flexibilidade de análise por meio de filtros de fruta, semana, cliente, filial e meio de transporte, além da possibilidade de alternar entre diferentes métricas como peso bruto, peso líquido, caixas ou pallets. Integrado às análises financeiras, o painel fornece uma visão confiável e atualizada da operação, facilitando a identificação de oportunidades de expansão, a otimização da malha logística e a priorização comercial.")
# ---------- CONFIGURAÇÃO ----------
ABA = "EXP"
COLUNAS_DESEJADAS = [
    'MÊS','SEMANA', 'FILIAL', 'CLIENTE','VIA TRANSPORTE','ETD PREVISTO', 'ETA PREVISTO', 'ETD REAL ', 
    'ETA REAL', 'PRODUTO', 'VARIEDADE','MARCA DA EMBALAGEM', 'PRODUTOR', 'POL', 'POD', 'ARMADOR', 'TRANSPORTADORA', 
    'PESO BRUTO (KG)', 'PESO LÍQUIDO (KG)','TOTAL CAIXAS', 'TOTAL PALLETS', 'PRODUTOR FORNECEDOR', 
    'PRODUTOR VALOR','FRETE RODOVIÁRIO FORNECEDOR','FRETE RODOVIÁRIO CTE', 'FRETE RODOVIÁRIO VALOR','CUSTOS'
]
# ---- CONFIG DA MÉTRICA DINÂMICA ----
METRICAS_CFG = {
    'PESO BRUTO (KG)':  {'label_curta': 'Peso bruto',   'sufixo': 'kg',     'fmt': ',.0f'},
    'PESO LÍQUIDO (KG)':{'label_curta': 'Peso líquido', 'sufixo': 'kg',     'fmt': ',.0f'},
    'TOTAL CAIXAS':     {'label_curta': 'Caixas',       'sufixo': '',       'fmt': ',.0f'},
    'TOTAL PALLETS':    {'label_curta': 'Pallets',      'sufixo': '',       'fmt': ',.0f'},
}


# ---------- UPLOAD ----------
uploaded = st.file_uploader(
    "Faça o upload do arquivo Excel (.xlsx ou .xlsm). Lembrando que lemos apenas a aba EXP",
    type=["xlsx", "xlsm"],
    accept_multiple_files=False
)

# Dica: guarda o último arquivo na sessão (útil em reruns)
if uploaded is not None:
    st.session_state["_uploaded_name"] = uploaded.name
    st.session_state["_uploaded_bytes"] = uploaded.getvalue()

if "_uploaded_bytes" not in st.session_state:
    st.info("Envie um arquivo para iniciar as análises.")
    st.stop()

# ---------- FUNÇÕES ----------
@st.cache_data(show_spinner=True)
def carregar_dados(file_bytes: bytes, aba: str) -> pd.DataFrame:
    # Lê com cabeçalho em 2 linhas e "achata" as colunas
    bio = io.BytesIO(file_bytes)
    # engine openpyxl lida com xlsx/xlsm
    try:
        df = pd.read_excel(bio, header=[1, 2], sheet_name=aba, engine="openpyxl")
    except ValueError as e:
        # Aba não encontrada
        raise RuntimeError(f'Não encontrei a aba "{aba}" no arquivo. Abas disponíveis podem estar com outro nome.') from e

    df.columns = [
        c[0] if (isinstance(c[1], str) and 'unnamed' in c[1].lower())
        else ' '.join([str(x) for x in c if str(x) != 'nan']).strip()
        for c in df.columns
    ]

    # Mantém apenas as colunas de interesse que realmente existem
    cols_ok = [c for c in COLUNAS_DESEJADAS if c in df.columns]
    df = df[cols_ok].copy()

    # Remove linhas totalmente vazias
    df = df.dropna(how='all')
    # Normaliza nomes (tira espaços extras e NBSP)
    df.columns = (df.columns.str.strip()
                            .str.replace("\xa0", " ", regex=False))
    # Coerção de tipos (numéricos)
    for c in ['PESO BRUTO (KG)', 'PESO LÍQUIDO (KG)', 'TOTAL CAIXAS', 'TOTAL PALLETS',
              'PRODUTOR VALOR','FRETE RODOVIÁRIO FORNECEDOR','FRETE RODOVIÁRIO CTE',
              'FRETE RODOVIÁRIO VALOR','CUSTOS']:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors='coerce')

    # Datas (previstas; reais deixamos para depois se estiverem bugando)
    for c in ['ETD PREVISTO', 'ETA PREVISTO']:
        if c in df.columns:
            df[c] = pd.to_datetime(df[c], errors='coerce')
    return df

# ---------- CARREGAMENTO ----------
with st.spinner("Carregando dados..."):
    df_tidy = carregar_dados(st.session_state["_uploaded_bytes"], ABA)
df_tidy["SEMANA"] = pd.to_numeric(df_tidy["SEMANA"], errors="coerce").dropna().astype(int)


# ---------- SIDEBAR: COM FILTROS ----------
st.sidebar.header("Filtros")
produtos_disponiveis = sorted(df_tidy['PRODUTO'].dropna().unique()) if 'PRODUTO' in df_tidy.columns else []
selecionados = st.sidebar.multiselect(
    "Produto",
    options=produtos_disponiveis,
    default=[],
    placeholder="Escolha um ou mais produtos"
)

# Aplica filtro (somente se usuário escolher algo)
if selecionados:
    df_view = df_tidy[df_tidy['PRODUTO'].isin(selecionados)].copy()
else:
    df_view = df_tidy.copy()

# --- Filtro Métrica ---
metricas_disponiveis = ['PESO BRUTO (KG)', 'PESO LÍQUIDO (KG)', 'TOTAL CAIXAS', 'TOTAL PALLETS']
metrica_selecionada = st.sidebar.selectbox(
    "Métrica",
    options=metricas_disponiveis,
    index=0
)
cfg = METRICAS_CFG[metrica_selecionada]
col_metrica = metrica_selecionada  # nome da coluna no DF


# ---- Filtro Semana ----
if "SEMANA" in df_tidy.columns:
    semanas = sorted(df_tidy['SEMANA'].dropna().unique())
    
    semanas_selecionadas = st.sidebar.multiselect(
        "Semana",
        options=semanas,
        default=semanas,  # default = todas as semanas
        placeholder="Escolha uma ou mais semanas"
    )
    # aplica filtro
    if semanas_selecionadas and len(semanas_selecionadas) < len(semanas):
        df_view = df_view[df_view['SEMANA'].isin(semanas_selecionadas)].copy()




# ---------- MÉTRICAS RÁPIDAS ----------
col1, col2, col3 = st.columns(3)
with col1:
    st.metric("Registros na tabela", value=f"{len(df_view):,}".replace(",", "."))

with col2:
    total_val = df_view[col_metrica].sum(skipna=True) if col_metrica in df_view.columns else 0
    sufixo = f" {cfg['sufixo']}" if cfg['sufixo'] else ""
    st.metric(f"Total ({cfg['label_curta']})", value=f"{total_val:,.0f}{sufixo}".replace(",", "."))

with col3:
    clientes_unicos = df_view['CLIENTE'].nunique(dropna=True) if 'CLIENTE' in df_view.columns else 0
    st.metric("Clientes únicos", value=f"{clientes_unicos:,}".replace(",", "."))


# ---------- OBS ----------
# with st.expander("Colunas carregadas"):
#     st.write("Arquivo:", st.session_state.get("_uploaded_name", "—"))
#     st.write("Colunas no dataframe:", list(df_tidy.columns))

# ---------- GRÁFICO: Pizza por Filial ----------


if 'FILIAL' in df_view.columns and col_metrica in df_view.columns:
    st.subheader(f"Distribuição por Filial ({cfg['label_curta']})")
    st.text("Este gráfico de pizza apresenta a participação de cada filial nos embarques de acordo com a métrica selecionada. Ele facilita a identificação das unidades mais representativas e a comparação do desempenho relativo entre filiais.")
    df_filial = (
        df_view.groupby('FILIAL', as_index=False)[col_metrica]
        .sum()
        .rename(columns={col_metrica: cfg['label_curta']})
    )
    
    fig = px.pie(
        df_filial,
        names='FILIAL',
        values=cfg['label_curta'],
        #title=f"Participação de cada filial — {cfg['label_curta']}",
        hole=0.3
    )
    fig.update_traces(textinfo='percent+label')
    st.plotly_chart(fig, use_container_width=True)
else:
    st.info("Sem dados para montar o gráfico de pizza com o filtro atual.")



# --- SANKEY (Origem BR -> Destino EU/US) ---

st.subheader("Fluxo por Volume —(Origem BR → Destino)")
st.text("O diagrama de Sankey mostra o fluxo logístico entre os principais portos de origem no Brasil (POL) e os portos de destino internacionais (POD). A espessura das conexões representa o volume movimentado, destacando as rotas mais relevantes e facilitando a identificação de gargalos ou oportunidades de diversificação. A esquerda temos os portos de origem no Brasil e a direita os portos de origem.")
if 'df_edges' not in locals():
    cols_ok = all(c in df_view.columns for c in ['POL', 'POD', col_metrica])
    if cols_ok:
        def norm(s): 
            return None if pd.isna(s) else str(s).strip().upper()
        ORIGENS_BR = ["FORTALEZA","GUARULHOS","SALVADOR","SANTOS"]
        DESTINOS = ["AMSTERDAM","LONDON GATEWAY","LONDON HEATHROW","LOS ANGELES","MADRID","ROTTERDAM","VIGO"]
        df_flow = df_view[['POL','POD', col_metrica]].copy()
        df_flow['POL_N'] = df_flow['POL'].map(norm)
        df_flow['POD_N'] = df_flow['POD'].map(norm)
        def match_key(t, keys):
            if t is None: return None
            t = t.replace("/"," ")
            if t in keys: return t
            for k in keys:
                if k in t: return k
            return None
        df_flow['ORIGEM']  = df_flow['POL_N'].apply(lambda x: match_key(x, set(ORIGENS_BR)))
        df_flow['DESTINO'] = df_flow['POD_N'].apply(lambda x: match_key(x, set(DESTINOS)))
        df_edges = (df_flow.dropna(subset=['ORIGEM','DESTINO', col_metrica])
                    .groupby(['ORIGEM','DESTINO'], as_index=False)[col_metrica].sum())

if 'df_edges' in locals() and not df_edges.empty:
    nodes = sorted(df_edges['ORIGEM'].unique().tolist() + df_edges['DESTINO'].unique().tolist())
    idx = {name:i for i,name in enumerate(nodes)}

    link_source = df_edges['ORIGEM'].map(idx).tolist()
    link_target = df_edges['DESTINO'].map(idx).tolist()
    link_value = df_edges[col_metrica].tolist()


    sankey = go.Figure(data=[go.Sankey(
        node=dict(label=nodes, pad=20, thickness=16),
        link=dict(source=link_source, target=link_target, value=link_value,
                  hovertemplate="%{source.label} → %{target.label}<br>%{value:,.0f} kg")
    )])
    sankey.update_layout(margin=dict(l=0,r=0,t=20,b=0))
    st.plotly_chart(sankey, use_container_width=True)

 
else:
    st.info("Sem dados para montar o Sankey com o filtro atual.")

# =========================
# MEIO DE TRANSPORTE (com %)
# =========================
st.subheader(f"Meio de Transporte — por {cfg['label_curta']} (%)")
st.text("Nesta seção, os dados podem ser analisados em duas perspectivas: top rotas por transporte, evidenciando os principais corredores logísticos e sua representatividade percentual, e participação por modal (aéreo, marítimo, rodoviário, etc.), permitindo avaliar a dependência ou equilíbrio entre diferentes meios de transporte.")

req_cols = ["VIA TRANSPORTE", "POL", "POD", col_metrica]
if all(c in df_view.columns for c in req_cols):
    total_val = df_view[col_metrica].sum(skipna=True)
    if total_val == 0:
        st.info("Sem valores para a métrica selecionada.")
    else:
        tab1, tab2 = st.tabs([
            "Top rotas por transporte",
            "Participação por transporte"
        ])

        # ---------- TAB 1: Top rotas por transporte ----------
        with tab1:
            top_n_rotas = st.slider("Top-N rotas (por %)", 5, 50, 15, 1, key="top_rotas_transp")
            df_rotas = (
                df_view.groupby(["VIA TRANSPORTE", "POL", "POD"], dropna=False)[col_metrica]
                .sum()
                .reset_index()
            )
            df_rotas["Percentual"] = df_rotas[col_metrica] / total_val * 100
            df_rotas["Rota"] = df_rotas.apply(
                lambda r: f"{str(r['POL']).strip()} → {str(r['POD']).strip()}", axis=1
            )

            rotas_ord = (
                df_rotas.groupby("Rota")["Percentual"].sum()
                .sort_values(ascending=False).head(top_n_rotas).index
            )
            df_top = df_rotas[df_rotas["Rota"].isin(rotas_ord)].copy()

            fig_rt = px.bar(
                df_top,
                x="Percentual",
                y="Rota",
                color="VIA TRANSPORTE",
                orientation="h",
                barmode="stack",
                color_discrete_sequence=px.colors.qualitative.Set2,
                text=df_top["Percentual"].map(lambda v: f"{v:.1f}%"),
                title=f"Top {top_n_rotas} rotas (POL → POD) por {cfg['label_curta']} (%)"
            )
            fig_rt.update_traces(textposition="outside")
            fig_rt.update_layout(margin=dict(l=0, r=20, t=50, b=0), xaxis_title="%")
            st.plotly_chart(fig_rt, use_container_width=True)

        # ---------- TAB 3: Participação por transporte ----------
        with tab2:
            df_part = (
                df_view.groupby(["VIA TRANSPORTE"], dropna=False)[col_metrica]
                .sum()
                .reset_index()
            )
            df_part["Percentual"] = df_part[col_metrica] / total_val * 100

            tipo = st.radio("Tipo de gráfico", ["Barras"], horizontal=True, key="tipo_part_transp")
            if tipo == "Barras":
                fig_tb = px.bar(
                    df_part,
                    x="Percentual",
                    y="VIA TRANSPORTE",
                    orientation="h",
                    text=df_part["Percentual"].map(lambda v: f"{v:.1f}%"),
                    color="VIA TRANSPORTE",
                    color_discrete_sequence=px.colors.qualitative.Set2,
                    title=f"Participação por Transporte — {cfg['label_curta']} (%)"
                )
                fig_tb.update_traces(textposition="outside")
                fig_tb.update_layout(margin=dict(l=0, r=20, t=50, b=0), xaxis_title="%")
                st.plotly_chart(fig_tb, use_container_width=True)

else:
    st.info("Para esta seção, preciso das colunas 'VIA TRANSPORTE', 'POL', 'POD' e da métrica selecionada.")

# ---------- GRÁFICO: Fruta por Cliente (Peso Bruto) ----------
por_cliente = df_tidy.groupby('CLIENTE')['PESO BRUTO (KG)'].sum()
total_peso = por_cliente.sum()
df_cliente = ((por_cliente/total_peso)*100).reset_index()
df_cliente.columns = ['Cliente', 'Percentual (%)']

st.subheader(f"Top Clientes por {cfg['label_curta']}")

st.text("O ranking de clientes apresenta os maiores compradores em volume, consolidando sua participação em relação ao total embarcado. Além do ranking principal, há também a agregação de “Outros”, que concentra clientes de menor peso individual, oferecendo uma visão clara de concentração de demanda e do nível de dependência de grandes clientes.")
if 'CLIENTE' in df_tidy.columns and col_metrica in df_tidy.columns:
    por_cliente = df_view.groupby('CLIENTE', as_index=False)[col_metrica].sum()
    por_cliente.rename(columns={col_metrica: cfg['label_curta']}, inplace=True)

    total_val_view = por_cliente[cfg['label_curta']].sum()
    if total_val_view == 0:
        st.info("Sem valores para a métrica selecionada no filtro atual.")
    else:
        por_cliente['Percentual (%)'] = por_cliente[cfg['label_curta']] / total_val_view * 100

        top_n = st.sidebar.slider("Top-N clientes", min_value=5, max_value=30, value=10, step=1)
        dfc_sorted = por_cliente.sort_values(cfg['label_curta'], ascending=False).reset_index(drop=True)

        if len(dfc_sorted) > top_n:
            top = dfc_sorted.iloc[:top_n].copy()
            outros = pd.DataFrame({
                "CLIENTE": ["Outros"],
                cfg['label_curta']: [dfc_sorted.iloc[top_n:][cfg['label_curta']].sum()],
                "Percentual (%)": [dfc_sorted.iloc[top_n:]["Percentual (%)"].sum()]
            })
            dfc_plot = pd.concat([top, outros], ignore_index=True)
        else:
            dfc_plot = dfc_sorted

        # rótulo (valor + % + sufixo)
        sufixo_txt = f" {cfg['sufixo']}" if cfg['sufixo'] else ""
        dfc_plot["label"] = dfc_plot.apply(
            lambda r: f"{r[cfg['label_curta']]:,.0f}{sufixo_txt} ({r['Percentual (%)']:.1f}%)".replace(",", "."),
            axis=1
        )

        fig2 = px.bar(
            dfc_plot.sort_values(cfg['label_curta']),
            x=cfg['label_curta'],
            y="CLIENTE",
            orientation="h",
            text="label",
            labels={cfg['label_curta']: cfg['label_curta'], "CLIENTE": "Cliente"}
        )
        fig2.update_traces(textposition="outside")
        fig2.update_layout(
            yaxis=dict(title=None),
            xaxis=dict(title=cfg['label_curta'], tickformat=","),
            margin=dict(l=0, r=30, t=30, b=0),
        )
        st.plotly_chart(fig2, use_container_width=True)
else:
    st.info("`CLIENTE` ou a métrica selecionada não está disponível no dataframe.")