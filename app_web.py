import streamlit as st
import extrair_dados as ED
import os
# Removidos: random, time, send_mail_service

# --- Configurações Básicas ---
st.set_page_config(page_title="Genius Rastreios Web", layout="wide")

# --- Interface Principal do Aplicativo ---
def main_app():
    st.title("📄 Extrator de Pré-Postagem Correios Web (Acesso Rápido)")
    st.write("Bem-vindo! Faça upload dos PDFs e configure a extração.")

    # 1. SELEÇÃO DE ARQUIVOS (PDF)
    uploaded_files = st.file_uploader(
        "Selecione um ou mais PDFs para processar", 
        type=["pdf"], 
        accept_multiple_files=True
    )
    
    # 2. CONFIGURAÇÕES (Mantemos a estrutura das colunas para organização)
    col1, col2, col3, col4 = st.columns(4)

    campos = {}

    with col1:
        st.header("Campos Principais")
        campos["codigo"] = st.checkbox("Código de rastreio", value=True)
        campos["nome"] = st.checkbox("Nome do destinatário", value=True)
        campos["nf"] = st.checkbox("NF (Nota Fiscal)", value=True)

    with col2:
        st.header("Endereço")
        campos["logradouro"] = st.checkbox("Logradouro", value=True)
        campos["complemento"] = st.checkbox("Complemento", value=True)
        campos["bairro"] = st.checkbox("Bairro", value=True)

    with col3:
        st.header("CEP / Local")
        campos["cep"] = st.checkbox("Número do CEP", value=True)
        campos["municipio"] = st.checkbox("Município", value=True)
        campos["uf"] = st.checkbox("UF", value=True)

    with col4:
        st.header("Organização")
        campos["sort"] = st.checkbox("Ordenar por nome (A → Z)", value=True)
        
    # Filtra apenas os campos selecionados
    campos_selecionados = [k for k, v in campos.items() if v and k != "sort"]

    st.markdown("---")
    
    # 3. EXECUTAR
    if st.button("▶️ RODAR EXTRAÇÃO E GERAR EXCEL", type="primary", use_container_width=True):
        if not uploaded_files:
            st.warning("Por favor, selecione pelo menos um arquivo PDF.")
            return
        if not campos_selecionados:
            st.warning("Por favor, selecione pelo menos um campo para extrair.")
            return

        st.info(f"Processando {len(uploaded_files)} PDF(s)...")

        lista_pdfs_temp = []
        temp_xlsx_path = os.path.join("/tmp", "rastreios_exportados.xlsx")

        try:
            # 1. Preparação: Salva arquivos temporariamente em /tmp
            for file in uploaded_files:
                temp_path = os.path.join("/tmp", file.name)
                # Streamlit usa o método getbuffer() para obter os dados em bytes
                with open(temp_path, "wb") as f:
                    f.write(file.getbuffer())
                lista_pdfs_temp.append(temp_path)

            # 2. Processamento: Chamada para sua lógica (extrair_dados.py)
            registros = ED.processar_arquivos(lista_pdfs_temp)

            if campos["sort"] and "nome" in campos_selecionados:
                registros.sort(key=lambda x: x.get("nome", "").lower())
            
            # 3. Exportação: Gera o arquivo Excel
            ED.exportar_xlsx(registros, temp_xlsx_path, campos_selecionados)
            
            st.success(f"Extração finalizada! {len(registros)} registros encontrados.")

            # 4. Download: Oferece o arquivo para o usuário
            with open(temp_xlsx_path, "rb") as f:
                st.download_button(
                    label="⬇️ Baixar Arquivo Excel (rastreios.xlsx)",
                    data=f.read(),
                    file_name="rastreios_exportados.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                
        except Exception as e:
            st.error(f"Ocorreu um erro durante o processamento. Verifique o formato dos PDFs. Detalhe: {e}")
        finally:
            # 5. Limpeza: Remove arquivos temporários
            for path in lista_pdfs_temp:
                if os.path.exists(path):
                    os.remove(path)
            if os.path.exists(temp_xlsx_path):
                os.remove(temp_xlsx_path)

# --- Controle de Fluxo Principal ---
if __name__ == "__main__":
    main_app()