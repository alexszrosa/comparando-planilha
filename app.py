import streamlit as st
import pdfplumber
import pandas as pd
import re
from io import BytesIO

st.title("Conversor PDF Comissão → Excel")

uploaded_file = st.file_uploader("Envie o PDF", type=["pdf"])


def limpar_moeda_regex(texto):
    """
    Extrai valor monetário mesmo com muitos espaços:
    Ex: '262,41R$' ou 'R$           262,41'
    """
    match = re.search(r"(\d{1,3}(?:\.\d{3})*,\d{2})", texto)
    if match:
        valor = match.group(1)
        valor = valor.replace(".", "").replace(",", ".")
        return float(valor)
    return 0.0


if uploaded_file:

    dados = []

    with pdfplumber.open(uploaded_file) as pdf:
        for page in pdf.pages:
            texto = page.extract_text()
            linhas = texto.split("\n")

            for linha in linhas:

                if "VEN_COD" in linha or linha.strip() == "":
                    continue

                if not re.search(r"\d{2}/\d{2}/\d{4}", linha):
                    continue

                partes = linha.split()

                try:
                    VEN_COD = partes[0] + " " + partes[1]
                    NFS_EMISSAO = partes[2]
                    NFS_DOC = partes[3]

                    # =============================
                    # CORREÇÃO CLI_COD (4 dígitos)
                    # =============================
                    cli_cod_bruto = partes[4]
                    CLI_COD = cli_cod_bruto[:4]

                    # resto vai para CLI_RAZ
                    resto_cli = cli_cod_bruto[4:]

                    idx_pro_outro = 5

                    # localizar código produto (formato 000000-0 ou similar)
                    while not re.match(r"\d{6}-\d", partes[idx_pro_outro]):
                        idx_pro_outro += 1

                    CLI_RAZ = resto_cli + " " + " ".join(partes[5:idx_pro_outro])
                    CLI_RAZ = CLI_RAZ.strip()

                    PRO_OUTRO = partes[idx_pro_outro]

                    # localizar quantidade (inteiro)
                    idx_qtd = idx_pro_outro + 1
                    while not re.match(r"-?\d+$", partes[idx_qtd]):
                        idx_qtd += 1

                    PRO_DESC = " ".join(partes[idx_pro_outro + 1:idx_qtd])

                    QTD_VENDIDA = int(partes[idx_qtd])

                    # =============================
                    # CORREÇÃO ACUMULADO
                    # =============================
                    acumulado_raw = partes[idx_qtd + 1]
                    ACUMULADO = limpar_moeda_regex(acumulado_raw)

                    # comissão percentual
                    NFS_COMISSAO = float(partes[idx_qtd + 2].replace(",", "."))

                    # =============================
                    # CORREÇÃO COMISSAO
                    # =============================
                    comissao_raw = partes[idx_qtd + 3]
                    COMISSAO = limpar_moeda_regex(comissao_raw)

                    INSCRICAO = partes[idx_qtd + 4]

                    # Vlr Abertura opcional
                    if len(partes) > idx_qtd + 5:
                        VLR_ABERTURA = limpar_moeda_regex(partes[idx_qtd + 5])
                    else:
                        VLR_ABERTURA = 0.0

                    dados.append([
                        VEN_COD,
                        NFS_EMISSAO,
                        NFS_DOC,
                        CLI_COD,
                        CLI_RAZ,
                        PRO_OUTRO,
                        PRO_DESC,
                        QTD_VENDIDA,
                        ACUMULADO,
                        NFS_COMISSAO,
                        COMISSAO,
                        INSCRICAO,
                        VLR_ABERTURA
                    ])

                except:
                    continue

    colunas = [
        "VEN_COD",
        "NFS_EMISSAO",
        "NFS_DOC",
        "CLI_COD",
        "CLI_RAZ",
        "PRO_OUTRO",
        "PRO_DESC",
        "QTD_VENDIDA",
        "ACUMULADO",
        "NFS_COMISSAO",
        "COMISSAO",
        "Inscrição",
        "Vlr Abertura"
    ]

    df = pd.DataFrame(dados, columns=colunas)

    st.success(f"{len(df)} registros processados com sucesso!")
    st.dataframe(df)

    output = BytesIO()
    df.to_excel(output, index=False)
    output.seek(0)

    nome_excel = uploaded_file.name.replace(".pdf", ".xlsx")

    st.download_button(
        "Baixar Excel",
        data=output,
        file_name=nome_excel,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )