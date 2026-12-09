import streamlit as st
import conversor

st.set_page_config(page_title="Conversor DUIMP Effa", layout="centered")

st.markdown("""
    <style>
        .stButton>button { background-color: #ff2600; color: white; width: 100%; font-weight: bold; }
        .stButton>button:hover { background-color: #cc1e00; color: white; }
    </style>
""", unsafe_allow_html=True)

st.title("Conversor DUIMP/NF-e - EFFA MOTORS")

with st.form("form_conversao"):
    xml_file = st.file_uploader("Upload do Arquivo (.xml) (DUIMP):", type="xml")

    cfop_selecionado = st.selectbox(
        "Selecione o CFOP:",
        options=["3.101 - Insumos", "3.551 - Ativo"],
        index=0
    )

    col1, col2 = st.columns(2)
    with col1:
        num_duimp = st.text_input("Número da DUIMP (opcional, puxa do XML):", placeholder="Ex: 26BR00025321871")
    with col2:
        num_bl = st.text_input("Número do Processo (BL):", placeholder="Ex: BL123456789")

    st.write("Valores de Rateio (Custos DUIMP — impostos ignorados; FOB sempre utilizado):")
    c1, c2 = st.columns(2)
    with c1:
        frete = st.text_input("Frete Nacional")
        armazem = st.text_input("Armazém")
        taxa_siscomex = st.text_input("Taxa Siscomex / TAXA_UTILIZAÇÃO (vazio = usa do XML)")
    with c2:
        seguro = st.text_input("Seguro")
        despachante = st.text_input("Despachante")

    submit = st.form_submit_button("Gerar Dados")

if submit:
    if xml_file is not None:
        cfop_codigo = "3551" if "3.551" in cfop_selecionado else "3101"

        custos_usuario = {
            "armazenagem": armazem if armazem else 0.0,
            "honorarios_despachante": despachante if despachante else 0.0,
            "taxa_siscomex": taxa_siscomex if taxa_siscomex.strip() else None,
            "frete_nacional": frete if frete else 0.0,
            "seguro": seguro if seguro else 0.0,
            "processo": num_bl if num_bl else "SEM_PROCESSO",
            "cfop": cfop_codigo,
        }
        if num_duimp.strip():
            custos_usuario["numero_di"] = num_duimp.strip()

        df_itens = conversor.processar_di_via_web(xml_file, custos_usuario)

        if not df_itens.empty:
            st.success("Conversão da DUIMP concluída com sucesso!")

            conteudo_xml = conversor.gerar_xml_adempiere_teste(xml_file.name, df_itens, custos_usuario)

            st.download_button(
                label="📥 Baixar XML para Adempiere",
                data=conteudo_xml,
                file_name=f"{xml_file.name.replace('.xml', '')}_ADEMPIERE.xml",
                mime="application/xml"
            )

            st.download_button(
                label="📊 Baixar Planilha de Conferência",
                data=df_itens.to_csv(index=False).encode("utf-8"),
                file_name="conferencia_duimp.csv",
                mime="text/csv"
            )
        else:
            st.error("Erro: Nenhum item foi encontrado ou processado no XML da DUIMP.")
    else:
        st.warning("Por favor, faça o upload de um arquivo XML da DUIMP antes de continuar.")