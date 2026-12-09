from pathlib import Path
from datetime import datetime
import pandas as pd
from lxml import etree

# =========================
# CONFIGURAÇÃO DE CAMINHOS (PORTÁTIL)
# =========================
BASE_DIR = Path(__file__).parent
ARQUIVO_CUSTOS = BASE_DIR / "custos_di.xlsx"


def gerar_log_web(nome_di, df_itens, custos):
    print(f"Log gerado para DUIMP {nome_di}")


def salvar_base_pecas(caminho, df):
    df.to_excel(caminho, index=False)


# =========================
# FUNÇÕES BÁSICAS
# =========================
def _ns_map(root):
    if root.nsmap and None in root.nsmap:
        return {"d": root.nsmap[None]}
    return {}


def texto(elemento, xpath, ns=None):
    if elemento is None:
        return ""
    achado = elemento.find(xpath, namespaces=ns) if ns else elemento.find(xpath)
    if achado is None or achado.text is None:
        return ""
    return achado.text.strip()


def numero_xml(valor, padrao=0.0):
    if valor is None or str(valor).strip() == "":
        return padrao
    try:
        limpo = str(valor).strip().replace(",", ".")
        return float(limpo)
    except ValueError:
        return padrao


def dinheiro(valor):
    return f"{float(valor):.2f}"


def _formatar_data_iso(data_str):
    if not data_str:
        return datetime.now().strftime("%Y-%m-%d")
    parte_data = data_str.strip()[:10]
    try:
        datetime.strptime(parte_data, "%Y-%m-%d")
        return parte_data
    except ValueError:
        return datetime.now().strftime("%Y-%m-%d")


# =========================
# BASE DE PEÇAS
# =========================
def carregar_base_pecas(caminho_excel):
    try:
        df_base = pd.read_excel(caminho_excel, sheet_name="BASE_PECAS")
    except Exception:
        df_base = pd.DataFrame(columns=["CODIGO", "DESCRICAO", "NCM"])

    dicionario_pecas = {}
    for _, row in df_base.iterrows():
        chave = (str(row["DESCRICAO"]).strip().upper(), str(row["NCM"]).strip())
        dicionario_pecas[chave] = row["CODIGO"]

    return df_base, dicionario_pecas


def salvar_base_pecas(caminho_excel, df_base):
    if not Path(caminho_excel).exists():
        return
    try:
        with pd.ExcelWriter(caminho_excel, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df_base.to_excel(writer, sheet_name="BASE_PECAS", index=False)
    except PermissionError:
        print("\n" + "=" * 60)
        print("❌ ERRO: O EXCEL ESTÁ ABERTO!")
        print("Feche o arquivo custos_di.xlsx para salvar a base de peças.")
        print("=" * 60 + "\n")


def _extrair_taxa_siscomex_duimp(root, ns):
    p = "d:" if ns else ""
    # Busca TAXA_UTILIZACAO em TotaisTributos/Tributo ou tributosCalculados/tributoCalculado
    for trib in root.findall(f".//{p}TotaisTributos/{p}Tributo", namespaces=ns):
        if trib.attrib.get("tipo") == "TAXA_UTILIZACAO":
            val = texto(trib, f"{p}ARecolher", ns) or texto(trib, f"{p}Recolhido", ns)
            if val:
                return numero_xml(val)

    for trib in root.findall(f".//{p}tributoCalculado", namespaces=ns):
        if texto(trib, f"{p}tipo", ns) == "TAXA_UTILIZACAO":
            val = texto(trib, f"{p}valoresBRL/{p}aRecolher", ns) or texto(trib, f"{p}valoresBRL/{p}recolhido", ns)
            if val:
                return numero_xml(val)

    # Soma por item caso não exista no resumo
    soma_itens = 0.0
    for item in root.findall(f".//{p}Itens/{p}Item", namespaces=ns):
        soma_itens += numero_xml(texto(item, f"{p}tributos/{p}mercadoria/{p}taxaUtilizacao", ns))
    return soma_itens


def _txt_local(elem, *tags):
    if elem is None:
        return ""
    for tag in tags:
        res = elem.xpath(f".//*[local-name()='{tag}']/text()")
        if res and str(res[0]).strip():
            return str(res[0]).strip()
    return ""


def ler_di(caminho_xml, df_base, dicionario_pecas):
    try:
        if hasattr(caminho_xml, "read"):
            caminho_xml.seek(0)
            tree = etree.parse(caminho_xml)
        else:
            tree = etree.parse(str(caminho_xml))

        root = tree.getroot()

        numero_duimp = _txt_local(root, "NumeroDuimp", "numero")
        data_raw = _txt_local(root, "DataRegistro", "dataRegistro", "GeradoEm")
        data_duimp = _formatar_data_iso(data_raw)

        # Taxa Siscomex (TAXA_UTILIZACAO)
        taxa_siscomex_duimp = 0.0
        for trib in root.xpath(".//*[local-name()='Tributo'][@tipo='TAXA_UTILIZACAO']"):
            val = _txt_local(trib, "ARecolher", "Recolhido")
            if val:
                taxa_siscomex_duimp = numero_xml(val)
                break
        if taxa_siscomex_duimp == 0.0:
            for trib in root.xpath(".//*[local-name()='tributoCalculado']"):
                if _txt_local(trib, "tipo") == "TAXA_UTILIZACAO":
                    val = _txt_local(trib, "aRecolher", "recolhido")
                    if val:
                        taxa_siscomex_duimp = numero_xml(val)
                        break

        itens = []
        elementos_item = root.xpath(".//*[local-name()='Itens']/*[local-name()='Item']")

        for idx, item_node in enumerate(elementos_item, start=1):
            num_item = _txt_local(item_node, "numeroItem") or item_node.attrib.get("numero", str(idx))
            cod_prod_duimp = _txt_local(item_node, "codigo")
            ncm_xml = _txt_local(item_node, "ncm")

            descricao_xml = (
                _txt_local(item_node, "descricao")
                .replace("\n", " ")
                .replace("\r", " ")
                .strip()
            )
            unidade = _txt_local(item_node, "unidadeComercial") or "UN"
            quantidade = numero_xml(_txt_local(item_node, "quantidadeComercial"))
            peso = numero_xml(_txt_local(item_node, "pesoLiquido"))

            # Sempre valor FOB (valorLocalEmbarqueBRL / valorBRL)
            valor_fob = numero_xml(_txt_local(item_node, "valorLocalEmbarqueBRL", "valorBRL"))

            chave_busca = (descricao_xml.upper(), ncm_xml)
            if chave_busca in dicionario_pecas:
                codigo_produto = dicionario_pecas[chave_busca]
            elif cod_prod_duimp:
                codigo_produto = cod_prod_duimp
                dicionario_pecas[chave_busca] = codigo_produto
                nova_linha = pd.DataFrame([{"CODIGO": codigo_produto, "DESCRICAO": descricao_xml.upper(), "NCM": ncm_xml}])
                df_base = pd.concat([df_base, nova_linha], ignore_index=True)
            else:
                codigo_produto = (df_base["CODIGO"].max() + 1) if not df_base.empty else 25001
                dicionario_pecas[chave_busca] = codigo_produto
                nova_linha = pd.DataFrame([{"CODIGO": codigo_produto, "DESCRICAO": descricao_xml.upper(), "NCM": ncm_xml}])
                df_base = pd.concat([df_base, nova_linha], ignore_index=True)

            v_un_fob = (valor_fob / quantidade) if quantidade > 0 else 0.0

            itens.append({
                "numero_di": numero_duimp,
                "data_duimp": data_duimp,
                "taxa_siscomex_duimp": taxa_siscomex_duimp,
                "adicao": "1",
                "item_sequencia": str(num_item),
                "codigo_produto": codigo_produto,
                "ncm": ncm_xml,
                "descricao": descricao_xml,
                "quantidade": quantidade,
                "unidade": unidade,
                "valor_unitario": v_un_fob,
                "peso": peso,
                "cif": valor_fob,
                "frete_internacional": 0.0,
                "taxa_siscomex": 0.0,
                "ii": 0.0,
                "ipi": 0.0,
                "pis": 0.0,
                "cofins": 0.0,
            })

        return pd.DataFrame(itens), df_base, dicionario_pecas

    except Exception as e:
        import traceback
        print("ERRO AO LER DUIMP:", e)
        traceback.print_exc()
        return pd.DataFrame(), df_base, dicionario_pecas


# =========================
# LER PLANILHA DE CUSTOS E APLICAR RATEIO
# =========================
def ler_custos(numero_di):
    if not ARQUIVO_CUSTOS.exists():
        raise Exception("Arquivo custos_di.xlsx não encontrado na pasta principal.")
    df = pd.read_excel(ARQUIVO_CUSTOS, sheet_name="DESPESAS_DI")
    df["numero_di"] = df["numero_di"].astype(str)
    linha = df[df["numero_di"] == str(numero_di)]
    if linha.empty:
        raise Exception(f"DUIMP {numero_di} não encontrada na planilha DESPESAS_DI.")
    return linha.iloc[0].to_dict()


def aplicar_rateio(df_itens, custos):
    custos = dict(custos) if isinstance(custos, dict) else {}

    peso_total = df_itens["peso"].sum()
    if peso_total <= 0:
        raise Exception("Peso total do XML da DUIMP está zerado.")

    # Se taxa_siscomex não foi informada explicitamente, usa a TAXA_UTILIZACAO da DUIMP
    if "taxa_siscomex" not in custos or custos["taxa_siscomex"] in ("", None):
        if "taxa_siscomex_duimp" in df_itens.columns and not df_itens.empty:
            custos["taxa_siscomex"] = float(df_itens["taxa_siscomex_duimp"].iloc[0])
        else:
            custos["taxa_siscomex"] = 0.0

    # Inclui taxa_siscomex (TAXA_UTILIZACAO) no rateio por peso; impostos permanecem zerados
    despesas_por_peso = [
        "armazenagem",
        "honorarios_despachante",
        "liberacao_bl",
        "afrmm",
        "frete_nacional",
        "taxa_siscomex",
    ]

    for despesa in despesas_por_peso:
        valor_total = numero_xml(custos.get(despesa, 0.0))
        if valor_total > 0:
            df_itens[f"{despesa}_rateado"] = (df_itens["peso"] / peso_total) * valor_total
        else:
            df_itens[f"{despesa}_rateado"] = 0.0

    df_itens["frete_internacional_rateado"] = 0.0

    df_itens["custo_extra_rateado"] = (
        df_itens["armazenagem_rateado"]
        + df_itens["honorarios_despachante_rateado"]
        + df_itens["liberacao_bl_rateado"]
        + df_itens["afrmm_rateado"]
        + df_itens["frete_nacional_rateado"]
        + df_itens["taxa_siscomex_rateado"]
    )

    # Base FOB + despesas rateadas (impostos ignorados por enquanto)
    df_itens["custo_total_estimado"] = df_itens["cif"] + df_itens["custo_extra_rateado"]
    return df_itens


# =========================
# GERAR XML PARA ADEMPIERE
# =========================
def gerar_xml_adempiere_teste(nome_arquivo, df_itens, custos):
    custos = dict(custos) if isinstance(custos, dict) else {}

    numero_duimp = str(custos.get("numero_di") or df_itens["numero_di"].iloc[0])
    digitos_duimp = "".join(ch for ch in numero_duimp if ch.isdigit()) or "0000000000"
    n_di_xml = digitos_duimp[-10:]

    data_duimp = str(
        custos.get("data_duimp")
        or (df_itens["data_duimp"].iloc[0] if "data_duimp" in df_itens.columns else datetime.now().strftime("%Y-%m-%d"))
    )
    processo = str(custos.get("processo", ""))
    cfop_informado = str(custos.get("cfop", "3101"))

    ns = "http://www.portalfiscal.inf.br/nfe"
    NSMAP = {None: ns}

    nfeProc = etree.Element("nfeProc", nsmap=NSMAP, versao="4.00")
    NFe = etree.SubElement(nfeProc, "NFe")
    infNFe = etree.SubElement(NFe, "infNFe", Id=f"NFeTESTE{digitos_duimp[-12:]}", versao="4.00")

    # Ide
    ide = etree.SubElement(infNFe, "ide")
    etree.SubElement(ide, "cUF").text = "13"
    etree.SubElement(ide, "cNF").text = digitos_duimp[-8:].zfill(8)
    etree.SubElement(ide, "natOp").text = "IMPORTACAO"
    etree.SubElement(ide, "mod").text = "55"
    etree.SubElement(ide, "serie").text = "7"
    etree.SubElement(ide, "nNF").text = digitos_duimp[-6:].zfill(6)
    etree.SubElement(ide, "dhEmi").text = datetime.now().strftime("%Y-%m-%dT%H:%M:%S-04:00")
    etree.SubElement(ide, "dhSaiEnt").text = datetime.now().strftime("%Y-%m-%dT%H:%M:%S-04:00")
    etree.SubElement(ide, "tpNF").text = "0"
    etree.SubElement(ide, "idDest").text = "3"
    etree.SubElement(ide, "cMunFG").text = "1302603"
    etree.SubElement(ide, "tpImp").text = "2"
    etree.SubElement(ide, "tpEmis").text = "1"
    etree.SubElement(ide, "cDV").text = "0"
    etree.SubElement(ide, "tpAmb").text = "1"
    etree.SubElement(ide, "finNFe").text = "1"
    etree.SubElement(ide, "indFinal").text = "0"
    etree.SubElement(ide, "indPres").text = "3"
    etree.SubElement(ide, "indIntermed").text = "0"
    etree.SubElement(ide, "procEmi").text = "0"
    etree.SubElement(ide, "verProc").text = "4.00"

    # Emitente
    emit = etree.SubElement(infNFe, "emit")
    etree.SubElement(emit, "CNPJ").text = "06194010000191"
    etree.SubElement(emit, "xNome").text = "EVER ELETRIC APPLIANCES INDUSTRIA E COMERCIO DE VEICULOS LTD"
    enderEmit = etree.SubElement(emit, "enderEmit")
    etree.SubElement(enderEmit, "xLgr").text = "R AZALEIA"
    etree.SubElement(enderEmit, "nro").text = "273"
    etree.SubElement(enderEmit, "xCpl").text = "BL 3"
    etree.SubElement(enderEmit, "xBairro").text = "DISTRITO INDUSTRIAL II"
    etree.SubElement(enderEmit, "cMun").text = "1302603"
    etree.SubElement(enderEmit, "xMun").text = "MANAUS"
    etree.SubElement(enderEmit, "UF").text = "AM"
    etree.SubElement(enderEmit, "CEP").text = "69007800"
    etree.SubElement(enderEmit, "cPais").text = "1058"
    etree.SubElement(enderEmit, "xPais").text = "BRASIL"
    etree.SubElement(emit, "IE").text = "062004140"
    etree.SubElement(emit, "CRT").text = "3"

    # Destinatário
    dest = etree.SubElement(infNFe, "dest")
    etree.SubElement(dest, "idEstrangeiro")
    etree.SubElement(dest, "xNome").text = "FORNECEDOR EXTERIOR"
    enderDest = etree.SubElement(dest, "enderDest")
    etree.SubElement(enderDest, "xLgr").text = "EXTERIOR"
    etree.SubElement(enderDest, "nro").text = "S/N"
    etree.SubElement(enderDest, "xBairro").text = "EXTERIOR"
    etree.SubElement(enderDest, "cMun").text = "9999999"
    etree.SubElement(enderDest, "xMun").text = "EXTERIOR"
    etree.SubElement(enderDest, "UF").text = "EX"
    etree.SubElement(enderDest, "cPais").text = "1600"
    etree.SubElement(enderDest, "xPais").text = "CHINA"
    etree.SubElement(dest, "indIEDest").text = "9"

    total_produtos = 0.0

    for index, linha in df_itens.iterrows():
        det = etree.SubElement(infNFe, "det", nItem=str(index + 1))
        prod = etree.SubElement(det, "prod")

        # Sempre valor FOB
        valor_produto = round(float(linha["cif"]), 2)
        total_produtos += valor_produto

        codigo_produto = str(linha.get("codigo_produto", f"{linha['adicao']}-{linha['item_sequencia']}"))
        etree.SubElement(prod, "cProd").text = codigo_produto
        etree.SubElement(prod, "cEAN").text = "SEM GTIN"
        etree.SubElement(prod, "xProd").text = str(linha["descricao"])[:120]
        etree.SubElement(prod, "NCM").text = str(linha["ncm"])
        etree.SubElement(prod, "CFOP").text = cfop_informado
        etree.SubElement(prod, "uCom").text = str(linha["unidade"]).strip() or "UN"
        etree.SubElement(prod, "qCom").text = f"{float(linha['quantidade']):.4f}"

        quantidade = float(linha["quantidade"])
        v_unitario_corrigido = (valor_produto / quantidade) if quantidade > 0 else 0.0

        v_un_str = f"{v_unitario_corrigido:.10f}".rstrip("0")
        if v_un_str.endswith("."):
            v_un_str += "00"

        etree.SubElement(prod, "vUnCom").text = v_un_str
        etree.SubElement(prod, "vProd").text = dinheiro(valor_produto)
        etree.SubElement(prod, "cEANTrib").text = "SEM GTIN"
        etree.SubElement(prod, "uTrib").text = str(linha["unidade"]).strip() or "UN"
        etree.SubElement(prod, "qTrib").text = f"{float(linha['quantidade']):.4f}"
        etree.SubElement(prod, "vUnTrib").text = v_un_str

        etree.SubElement(prod, "vOutro").text = dinheiro(linha["custo_extra_rateado"])
        etree.SubElement(prod, "indTot").text = "1"

        # Tag DI preenchida com número e data da DUIMP
        DI = etree.SubElement(prod, "DI")
        etree.SubElement(DI, "nDI").text = n_di_xml
        etree.SubElement(DI, "dDI").text = data_duimp
        etree.SubElement(DI, "xLocDesemb").text = "MANAUS"
        etree.SubElement(DI, "UFDesemb").text = "AM"
        etree.SubElement(DI, "dDesemb").text = data_duimp
        etree.SubElement(DI, "tpViaTransp").text = "1"
        etree.SubElement(DI, "vAFRMM").text = dinheiro(linha.get("afrmm_rateado", 0.0))
        etree.SubElement(DI, "tpIntermedio").text = "1"
        etree.SubElement(DI, "cExportador").text = "FORNECEDOR"

        adi = etree.SubElement(DI, "adi")
        etree.SubElement(adi, "nAdicao").text = str(linha["adicao"]).zfill(3)
        etree.SubElement(adi, "nSeqAdic").text = str(linha["item_sequencia"])
        etree.SubElement(adi, "cFabricante").text = "FORNECEDOR"

        # Impostos zerados por enquanto
        imposto = etree.SubElement(det, "imposto")
        ICMS = etree.SubElement(imposto, "ICMS")
        ICMS40 = etree.SubElement(ICMS, "ICMS40")
        etree.SubElement(ICMS40, "orig").text = "1"
        etree.SubElement(ICMS40, "CST").text = "41"

        imposto_ii = etree.SubElement(imposto, "II")
        etree.SubElement(imposto_ii, "vBC").text = "0.00"
        etree.SubElement(imposto_ii, "vDespAdu").text = "0.00"
        etree.SubElement(imposto_ii, "vII").text = "0.00"
        etree.SubElement(imposto_ii, "vIOF").text = "0.00"

        IPI = etree.SubElement(imposto, "IPI")
        etree.SubElement(IPI, "cEnq").text = "999"
        IPINT = etree.SubElement(IPI, "IPINT")
        etree.SubElement(IPINT, "CST").text = "05"

        PIS = etree.SubElement(imposto, "PIS")
        PISAliq = etree.SubElement(PIS, "PISAliq")
        etree.SubElement(PISAliq, "CST").text = "01"
        etree.SubElement(PISAliq, "vBC").text = "0.00"
        etree.SubElement(PISAliq, "pPIS").text = "0.0000"
        etree.SubElement(PISAliq, "vPIS").text = "0.00"

        COFINS = etree.SubElement(imposto, "COFINS")
        COFINSAliq = etree.SubElement(COFINS, "COFINSAliq")
        etree.SubElement(COFINSAliq, "CST").text = "01"
        etree.SubElement(COFINSAliq, "vBC").text = "0.00"
        etree.SubElement(COFINSAliq, "pCOFINS").text = "0.0000"
        etree.SubElement(COFINSAliq, "vCOFINS").text = "0.00"

    # Totais
    total = etree.SubElement(infNFe, "total")
    ICMSTot = etree.SubElement(total, "ICMSTot")
    etree.SubElement(ICMSTot, "vBC").text = "0.00"
    etree.SubElement(ICMSTot, "vICMS").text = "0.00"
    etree.SubElement(ICMSTot, "vICMSDeson").text = "0.00"
    etree.SubElement(ICMSTot, "vFCPUFDest").text = "0.00"
    etree.SubElement(ICMSTot, "vICMSUFDest").text = "0.00"
    etree.SubElement(ICMSTot, "vICMSUFRemet").text = "0.00"
    etree.SubElement(ICMSTot, "vFCP").text = "0.00"
    etree.SubElement(ICMSTot, "vBCST").text = "0.00"
    etree.SubElement(ICMSTot, "vST").text = "0.00"
    etree.SubElement(ICMSTot, "vFCPST").text = "0.00"
    etree.SubElement(ICMSTot, "vFCPSTRet").text = "0.00"
    etree.SubElement(ICMSTot, "vProd").text = dinheiro(total_produtos)
    etree.SubElement(ICMSTot, "vFrete").text = "0.00"
    etree.SubElement(ICMSTot, "vSeg").text = "0.00"
    etree.SubElement(ICMSTot, "vDesc").text = "0.00"
    etree.SubElement(ICMSTot, "vII").text = "0.00"
    etree.SubElement(ICMSTot, "vIPI").text = "0.00"
    etree.SubElement(ICMSTot, "vIPIDevol").text = "0.00"
    etree.SubElement(ICMSTot, "vPIS").text = "0.00"
    etree.SubElement(ICMSTot, "vCOFINS").text = "0.00"

    total_extra = float(df_itens["custo_extra_rateado"].sum())
    etree.SubElement(ICMSTot, "vOutro").text = dinheiro(total_extra)
    etree.SubElement(ICMSTot, "vNF").text = dinheiro(total_produtos + total_extra)

    transp = etree.SubElement(infNFe, "transp")
    etree.SubElement(transp, "modFrete").text = "0"

    infAdic = etree.SubElement(infNFe, "infAdic")
    etree.SubElement(infAdic, "infCpl").text = (
        f"XML teste gerado via Python. DUIMP {numero_duimp} ({data_duimp}). Processo {processo}."
    )

    return etree.tostring(nfeProc, pretty_print=True, xml_declaration=True, encoding="utf-8")


def processar_di_via_web(uploaded_file, dados_formulario):
    df_base, dicionario_pecas = carregar_base_pecas(ARQUIVO_CUSTOS)
    df_itens, df_base, dicionario_pecas = ler_di(uploaded_file, df_base, dicionario_pecas)

    if df_itens.empty:
        return pd.DataFrame()

    custos = dict(dados_formulario) if isinstance(dados_formulario, dict) else {}
    df_itens = aplicar_rateio(df_itens, custos)
    salvar_base_pecas(ARQUIVO_CUSTOS, df_base)
    return df_itens