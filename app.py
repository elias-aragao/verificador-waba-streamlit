import streamlit as st
import pandas as pd
import requests
import time
import io # Necessário para criar o arquivo Excel na memória

# --- Configuração da Página ---
st.set_page_config(page_title="Verificador WABA v6.1", layout="wide")

# --- ESTILO PROFISSIONAL (CSS) ---
st.markdown("""
<style>
/* Fundo */
[data-testid="stAppViewContainer"] {
    background-color: #0D1117;
    background-image: url("data:image/svg+xml,%3Csvg width='20' height='20' viewBox='0 0 100 100' xmlns='http://www.w3.org/2000/svg'%3E%3Ccircle cx='10' cy='10' r='1.5' fill='%23161B22'/%3E%3C/svg%3E");
    background-attachment: fixed;
}
[data-testid="stSidebar"] { background-color: #161B22; }
/* Botões */
button[data-testid="stButton"] > p { color: #FFFFFF; }
/* Ajuste do botão de download para ser verde */
[data-testid="stDownloadButton"] button {
    background-color: #1f77b4;
    color: white;
}
</style>
""", unsafe_allow_html=True)


# --- FUNÇÃO DA API META ---
def verificar_numero_meta(numero_telefone, waba_id, token):
    """
    Consulta a API da Meta e retorna os dados do número.
    """
    url = f"https://graph.facebook.com/v19.0/{waba_id}/phone_numbers"
    headers = {'Authorization': f'Bearer {token}'}
    params = {'access_token': token}
    
    try:
        response = requests.get(url, headers=headers, params=params)
        resultado = response.json()

        if response.status_code == 200:
            numeros_data = resultado.get('data', [])
            if not numeros_data: return None

            for item in numeros_data:
                # Limpeza para comparação (remove caracteres não numéricos)
                num_api = ''.join(filter(str.isdigit, item.get('display_phone_number', '')))
                num_planilha = ''.join(filter(str.isdigit, str(numero_telefone)))

                # Verifica se um termina com o outro (para lidar com DDI faltante)
                if num_api.endswith(num_planilha) or num_planilha.endswith(num_api):
                    return {
                        "Display": item.get('display_phone_number'),
                        "Nome Verificado": item.get('verified_name'),
                        "Status do Selo": item.get('name_status'),
                        "Qualidade": item.get('quality_rating'),
                        "ID do Número": item.get('id')
                    }
            return None
        else:
            return None
    except Exception:
        return None

# --- FUNÇÃO PARA GERAR EXCEL ---
def converter_df_para_excel(df):
    output = io.BytesIO()
    # Usa o engine 'openpyxl' para escrever .xlsx
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Verificados')
    processed_data = output.getvalue()
    return processed_data


# --- TÍTULO ---
st.title("🤖 Verificador WABA (SharePoint/Excel Edition)")

# --- SIDEBAR: CONFIGURAÇÃO ---
with st.sidebar:
    st.header("📂 1. Arquivo")
    
    # Upload com texto convidativo
    uploaded_file = st.file_uploader(
        "📂 Arraste sua planilha do SharePoint aqui", 
        type=["csv", "xls", "xlsx"]
    )

    header_row = st.number_input("Linha do Cabeçalho", min_value=1, value=2)

    # Lógica de Carregamento
    if uploaded_file:
        try:
            idx = header_row - 1
            if uploaded_file.name.endswith('.csv'):
                df_temp = pd.read_csv(uploaded_file, sep=';', header=idx, dtype=str)
            else:
                df_temp = pd.read_excel(uploaded_file, header=idx, dtype=str)
            
            # Limpeza
            df_temp = df_temp.loc[:, ~df_temp.columns.str.contains('^Unnamed')]
            df_temp = df_temp.fillna('')
            st.session_state.df = df_temp
        except Exception as e:
            st.error(f"Erro ao ler arquivo: {e}")
            st.session_state.df = None

    # Lógica de Mapeamento
    if 'df' in st.session_state and st.session_state.df is not None:
        st.header("🗺️ 2. Mapeamento")
        cols = st.session_state.df.columns.tolist()

        # Helper
        def find_col(terms, col_list, default=0):
            for t in terms:
                for i, c in enumerate(col_list):
                    if t in str(c).lower().replace(' ', ''): return i
            return default

        st.subheader("Onde estão os dados?")
        st.session_state.col_num = st.selectbox("Coluna Número:", cols, index=find_col(['número','fone'], cols))
        st.session_state.col_waba = st.selectbox("Coluna Waba ID:", cols, index=find_col(['wabaid'], cols))
        st.session_state.col_tok = st.selectbox("Coluna Token:", cols, index=find_col(['token'], cols))

        st.subheader("Onde preencher?")
        opts = ["Não preencher"] + cols
        st.session_state.col_disp = st.selectbox("Display Name:", opts, index=find_col(['display'], cols, -1)+1)
        st.session_state.col_selo = st.selectbox("Selo OBA:", opts, index=find_col(['selo','oba'], cols, -1)+1)
        st.session_state.col_qual = st.selectbox("Qualidade:", opts, index=find_col(['qualidade','provider'], cols, -1)+1)


# --- ÁREA PRINCIPAL ---
if 'df' not in st.session_state or st.session_state.df is None:
    st.info("⬅️ Arraste sua planilha na barra lateral para começar.")
    st.stop()

# Trabalhamos com uma cópia para não estragar o original até salvar
df = st.session_state.df.copy()

# Recupera nomes das colunas mapeadas
try:
    c_num = st.session_state.col_num
    c_waba = st.session_state.col_waba
    c_tok = st.session_state.col_tok
    c_w_disp = st.session_state.col_disp
    c_w_selo = st.session_state.col_selo
    c_w_qual = st.session_state.col_qual
except AttributeError:
    st.warning("Termine o mapeamento na lateral.")
    st.stop()

# --- FILTROS E EDIÇÃO ---
st.header("🔍 3. Visualizar e Validar")

col1, col2 = st.columns([3, 1])
busca = col1.text_input("Buscar Número:")
apenas_erros = col2.checkbox("Apenas pendentes (Token/Waba vazio)")

df_view = df.copy()
if busca:
    df_view = df_view[df_view[c_num].str.contains(busca, na=False)]
if apenas_erros:
    df_view = df_view[(df_view[c_waba]=='') | (df_view[c_tok]=='')]

st.caption(f"Mostrando {len(df_view)} registros. Você pode editar o Token direto na tabela abaixo antes de verificar.")

edited_df = st.data_editor(
    df_view,
    num_rows="dynamic",
    height=500,
    use_container_width=True,
    key="main_editor"
)

# --- BOTÃO DE AÇÃO ---
st.header("✅ 4. Executar")

if st.button(f"Verificar {len(edited_df)} números e Atualizar"):
    
    if edited_df.empty:
        st.error("Tabela vazia."); st.stop()

    with st.spinner("Conectando à Meta e validando números..."):
        prog = st.progress(0)
        logs = st.container(height=300, border=True)
        
        # DataFrame que vamos iterar (o editado)
        total = len(edited_df)
        
        # Precisamos atualizar o DataFrame PRINCIPAL (df) com os dados novos
        # Para cada linha editada/verificada:
        for i, (idx, row) in enumerate(edited_df.iterrows()):
            prog.progress((i + 1) / total)
            
            num = row[c_num]
            waba = row[c_waba]
            tok = row[c_tok]
            
            # Validação básica
            if not num or not waba or not tok:
                continue # Pula sem erro visual para não poluir, ou use logs

            # Chama API
            res = verificar_numero_meta(num, waba, tok)
            
            if res:
                # Atualiza o DataFrame PRINCIPAL usando o índice original (idx)
                # 1. Primeiro, garante que o token/waba editado seja salvo no principal
                df.at[idx, c_waba] = waba
                df.at[idx, c_tok] = tok
                
                # 2. Preenche os dados retornados
                if c_w_disp != "Não preencher": df.at[idx, c_w_disp] = res['Display']
                if c_w_selo != "Não preencher": df.at[idx, c_w_selo] = res['Status do Selo']
                if c_w_qual != "Não preencher": df.at[idx, c_w_qual] = res['Qualidade']
                
                with logs:
                    st.success(f"{num}: Verificado! ({res['Display']})")
            else:
                with logs:
                    st.warning(f"{num}: Não encontrado ou Token inválido.")

        # Atualiza a sessão com o DF final preenchido
        st.session_state.df = df
        prog.empty()
    
    st.success("Processo concluído! Baixe a planilha atualizada abaixo.")
    st.balloons()
    time.sleep(1)
    st.rerun()

# --- ÁREA DE DOWNLOAD (Sempre visível se tiver dados) ---
st.markdown("---")
st.subheader("📥 Baixar Resultado")

if st.session_state.df is not None:
    excel_data = converter_df_para_excel(st.session_state.df)
    
    col_d1, col_d2 = st.columns([1, 2])
    with col_d1:
        st.download_button(
            label="📄 Baixar Planilha Excel (.xlsx)",
            data=excel_data,
            file_name="Waba_Verificados.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            help="Clique para baixar a planilha com todos os dados preenchidos."
        )
    with col_d2:
        st.info("💡 Após baixar, basta arrastar este arquivo para o seu SharePoint para atualizar a versão online.")