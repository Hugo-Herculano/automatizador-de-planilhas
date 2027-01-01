
import pandas as pd

from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter


# Arquivos utilizados pelo programa
ARQUIVO_CSV = "vendas_exemplo.csv"
ARQUIVO_EXCEL = "relatorio.xlsx"

# Formato monetário do Excel
FORMATO_MOEDA_EXCEL = '"R$" #,##0.00'


def limpar_dados(dados):
    """
    Limpa e padroniza os dados de vendas.
    """

    dados = dados.copy()

    # Remove linhas completamente vazias
    dados = dados.dropna(how="all")

    # Padroniza os nomes dos produtos
    dados["produto"] = (
        dados["produto"]
        .astype("string")
        .str.strip()
        .str.title()
    )

    # Converte as datas
    dados["data"] = pd.to_datetime(
        dados["data"],
        errors="coerce"
    )

    # Converte as quantidades para números
    dados["quantidade"] = pd.to_numeric(
        dados["quantidade"],
        errors="coerce"
    )

    # Converte os preços brasileiros para números
    precos = (
        dados["preco"]
        .astype("string")
        .str.replace("R$", "", regex=False)
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
        .str.strip()
    )

    dados["preco"] = pd.to_numeric(
        precos,
        errors="coerce"
    )

    # Remove registros com informações inválidas
    dados = dados.dropna(
        subset=["data", "produto", "quantidade", "preco"]
    )

    # Remove produtos vazios, quantidades inválidas
    # e preços negativos
    dados = dados.loc[
        (dados["produto"] != "")
        & (dados["quantidade"] > 0)
        & (dados["preco"] >= 0)
    ]

    # Converte quantidades inteiras para o tipo inteiro
    if dados["quantidade"].mod(1).eq(0).all():
        dados["quantidade"] = dados["quantidade"].astype("int64")

    # Remove registros duplicados
    dados = dados.drop_duplicates()

    # Organiza os índices
    dados = dados.reset_index(drop=True)

    return dados


def formatar_moeda(valor):
    """
    Formata um número no padrão monetário brasileiro.
    """

    valor_formatado = f"{valor:,.2f}"

    valor_formatado = (
        valor_formatado
        .replace(",", "#")
        .replace(".", ",")
        .replace("#", ".")
    )

    return f"R$ {valor_formatado}"


def calcular_analises(dados_limpos):
    """
    Calcula o faturamento e as estatísticas das vendas.
    """

    dados = dados_limpos.copy()

    # Calcula o valor total de cada venda
    dados["total_venda"] = (
        dados["quantidade"] * dados["preco"]
    ).round(2)

    # Calcula o faturamento total
    faturamento_total = round(
        dados["total_venda"].sum(), 2
    )

    # Calcula o faturamento por produto
    faturamento_por_produto = (
        dados.groupby("produto", as_index=False)["total_venda"]
        .sum()
        .rename(columns={"total_venda": "faturamento"})
        .sort_values("faturamento", ascending=False)
        .reset_index(drop=True)
    )

    faturamento_por_produto["faturamento"] = (
        faturamento_por_produto["faturamento"].round(2)
    )

    # Calcula o faturamento por mês
    dados_para_mes = dados.copy()

    dados_para_mes["mes"] = (
        dados_para_mes["data"].dt.strftime("%Y-%m")
    )

    faturamento_por_mes = (
        dados_para_mes.groupby("mes", as_index=False)["total_venda"]
        .sum()
        .rename(columns={"total_venda": "faturamento"})
        .sort_values("mes")
        .reset_index(drop=True)
    )

    faturamento_por_mes["faturamento"] = (
        faturamento_por_mes["faturamento"].round(2)
    )

    # Calcula as unidades vendidas por produto
    quantidade_por_produto = (
        dados.groupby("produto", as_index=False)["quantidade"]
        .sum()
        .rename(columns={"quantidade": "unidades_vendidas"})
    )

    # Descobre a maior quantidade vendida
    maior_quantidade = (
        quantidade_por_produto["unidades_vendidas"].max()
    )

    # Identifica todos os produtos que atingiram essa quantidade
    produtos_mais_vendidos = quantidade_por_produto.loc[
        quantidade_por_produto["unidades_vendidas"] == maior_quantidade
    ]

    produtos_mais_vendidos = (
        produtos_mais_vendidos
        .sort_values("produto")
        .reset_index(drop=True)
    )

    return (
        dados,
        faturamento_total,
        faturamento_por_produto,
        faturamento_por_mes,
        produtos_mais_vendidos
    )


def ajustar_largura_colunas(planilha):
    """
    Ajusta automaticamente a largura das colunas.
    """

    for coluna in planilha.columns:

        maior_comprimento = 0

        letra_coluna = get_column_letter(
            coluna[0].column
        )

        for celula in coluna:

            if celula.value is not None:

                comprimento = len(str(celula.value))

                maior_comprimento = max(
                    maior_comprimento,
                    comprimento
                )

        planilha.column_dimensions[letra_coluna].width = min(
            max(maior_comprimento + 2, 12),
            40
        )


def criar_relatorio_excel(
    dados_limpos,
    faturamento_total,
    faturamento_por_produto,
    faturamento_por_mes,
    produtos_mais_vendidos
):
    """
    Cria e formata o relatório Excel com duas abas.
    """

    with pd.ExcelWriter(
        ARQUIVO_EXCEL,
        engine="openpyxl"
    ) as escritor:

        # Cria a aba com os dados limpos
        dados_limpos.to_excel(
            escritor,
            sheet_name="Dados limpos",
            index=False
        )

        # Cria a aba Resumo como primeira aba
        resumo = escritor.book.create_sheet(
            "Resumo",
            0
        )

        # Título do relatório
        resumo["A1"] = "RELATÓRIO DE VENDAS"

        # Faturamento total
        resumo["A3"] = "Faturamento total"
        resumo["B3"] = float(faturamento_total)

        # ==================================
        # FATURAMENTO POR PRODUTO
        # ==================================

        linha_produtos = 5

        resumo.cell(
            row=linha_produtos,
            column=1,
            value="Faturamento por produto"
        )

        resumo.cell(
            row=linha_produtos + 1,
            column=1,
            value="Produto"
        )

        resumo.cell(
            row=linha_produtos + 1,
            column=2,
            value="Faturamento"
        )

        inicio_produtos = linha_produtos + 2

        for numero, (produto, valor) in enumerate(
            faturamento_por_produto[
                ["produto", "faturamento"]
            ].itertuples(index=False, name=None),
            start=inicio_produtos
        ):

            resumo.cell(
                row=numero,
                column=1,
                value=str(produto)
            )

            resumo.cell(
                row=numero,
                column=2,
                value=float(valor)
            )

            resumo.cell(
                row=numero,
                column=2
            ).number_format = FORMATO_MOEDA_EXCEL

        # ==================================
        # FATURAMENTO POR MÊS
        # ==================================

        linha_meses = (
            inicio_produtos
            + len(faturamento_por_produto)
            + 1
        )

        resumo.cell(
            row=linha_meses,
            column=1,
            value="Faturamento por mês"
        )

        resumo.cell(
            row=linha_meses + 1,
            column=1,
            value="Mês"
        )

        resumo.cell(
            row=linha_meses + 1,
            column=2,
            value="Faturamento"
        )

        inicio_meses = linha_meses + 2

        for numero, (mes, valor) in enumerate(
            faturamento_por_mes[
                ["mes", "faturamento"]
            ].itertuples(index=False, name=None),
            start=inicio_meses
        ):

            resumo.cell(
                row=numero,
                column=1,
                value=str(mes)
            )

            resumo.cell(
                row=numero,
                column=2,
                value=float(valor)
            )

            resumo.cell(
                row=numero,
                column=2
            ).number_format = FORMATO_MOEDA_EXCEL

        # ==================================
        # PRODUTO MAIS VENDIDO
        # ==================================

        linha_mais_vendidos = (
            inicio_meses
            + len(faturamento_por_mes)
            + 1
        )

        resumo.cell(
            row=linha_mais_vendidos,
            column=1,
            value="Produtos mais vendidos"
        )

        resumo.cell(
            row=linha_mais_vendidos + 1,
            column=1,
            value="Produto"
        )

        resumo.cell(
            row=linha_mais_vendidos + 1,
            column=2,
            value="Unidades vendidas"
        )

        inicio_mais_vendidos = linha_mais_vendidos + 2

        for numero, (produto, quantidade) in enumerate(
            produtos_mais_vendidos[
                ["produto", "unidades_vendidas"]
            ].itertuples(index=False, name=None),
            start=inicio_mais_vendidos
        ):

            resumo.cell(
                row=numero,
                column=1,
                value=str(produto)
            )

            resumo.cell(
                row=numero,
                column=2,
                value=float(quantidade)
            )

            resumo.cell(
                row=numero,
                column=2
            ).number_format = "0.##"

        # ==================================
        # FORMATAÇÃO DO RESUMO
        # ==================================

        # Título principal em negrito e maior
        resumo["A1"].font = Font(
            bold=True,
            size=16
        )

        # Destaque para o faturamento total
        resumo["A3"].font = Font(bold=True)

        resumo["B3"].number_format = FORMATO_MOEDA_EXCEL

        # Títulos das seções
        linhas_titulos = [
            linha_produtos,
            linha_meses,
            linha_mais_vendidos
        ]

        for linha in linhas_titulos:

            resumo.cell(
                row=linha,
                column=1
            ).font = Font(
                bold=True,
                size=12
            )

        # Cabeçalhos das tabelas em negrito
        linhas_cabecalhos = [
            linha_produtos + 1,
            linha_meses + 1,
            linha_mais_vendidos + 1
        ]

        for linha in linhas_cabecalhos:

            for celula in resumo[linha]:

                if celula.value is not None:

                    celula.font = Font(bold=True)

                    celula.alignment = Alignment(
                        horizontal="center"
                    )

        # ==================================
        # FORMATAÇÃO DOS DADOS LIMPOS
        # ==================================

        dados_excel = escritor.book["Dados limpos"]

        # Deixa o cabeçalho em negrito
        for celula in dados_excel[1]:

            celula.font = Font(bold=True)

            celula.alignment = Alignment(
                horizontal="center"
            )

        # Descobre a posição de cada coluna
        colunas = {
            celula.value: celula.column
            for celula in dados_excel[1]
        }

        # Formata datas, quantidades e preços
        for linha in range(2, dados_excel.max_row + 1):

            dados_excel.cell(
                row=linha,
                column=colunas["data"]
            ).number_format = "dd/mm/yyyy"

            dados_excel.cell(
                row=linha,
                column=colunas["preco"]
            ).number_format = FORMATO_MOEDA_EXCEL

            dados_excel.cell(
                row=linha,
                column=colunas["quantidade"]
            ).number_format = "0.##"

        # Congela o cabeçalho dos dados limpos
        dados_excel.freeze_panes = "A2"

        # ==================================
        # AJUSTE AUTOMÁTICO DAS COLUNAS
        # ==================================

        for planilha in escritor.book.worksheets:

            ajustar_largura_colunas(planilha)


def main():

    # Lê o arquivo CSV
    dados = pd.read_csv(ARQUIVO_CSV)

    # Limpa os dados
    dados_limpos = limpar_dados(dados)

    print("\n========== RESUMO DA LIMPEZA ==========")

    print(f"Linhas originais: {len(dados)}")
    print(f"Linhas válidas: {len(dados_limpos)}")
    print(f"Linhas removidas: {len(dados) - len(dados_limpos)}")

    if dados_limpos.empty:

        print("\nNenhuma venda válida encontrada.")
        return

    # Executa as análises
    (
        dados_analisados,
        faturamento_total,
        faturamento_por_produto,
        faturamento_por_mes,
        produtos_mais_vendidos
    ) = calcular_analises(dados_limpos)

    # Exibe as vendas analisadas
    print("\n========== VENDAS ANALISADAS ==========\n")

    dados_exibicao = dados_analisados.copy()

    dados_exibicao["data"] = (
        dados_exibicao["data"].dt.strftime("%d/%m/%Y")
    )

    dados_exibicao["preco"] = (
        dados_exibicao["preco"].map(formatar_moeda)
    )

    dados_exibicao["total_venda"] = (
        dados_exibicao["total_venda"].map(formatar_moeda)
    )

    print(dados_exibicao.to_string(index=False))

    # Exibe o faturamento total
    print("\n========== FATURAMENTO TOTAL ==========")

    print(formatar_moeda(faturamento_total))

    # Exibe o faturamento por produto
    print("\n========== FATURAMENTO POR PRODUTO ==========")

    produtos_exibicao = faturamento_por_produto.copy()

    produtos_exibicao["faturamento"] = (
        produtos_exibicao["faturamento"].map(formatar_moeda)
    )

    print(produtos_exibicao.to_string(index=False))

    # Exibe o faturamento por mês
    print("\n========== FATURAMENTO POR MÊS ==========")

    meses_exibicao = faturamento_por_mes.copy()

    meses_exibicao["faturamento"] = (
        meses_exibicao["faturamento"].map(formatar_moeda)
    )

    print(meses_exibicao.to_string(index=False))

    # Exibe o produto mais vendido
    print("\n========== PRODUTOS MAIS VENDIDOS ==========")

    print(produtos_mais_vendidos.to_string(index=False))

    # ==================================
    # GERAÇÃO DO RELATÓRIO EXCEL
    # ==================================

    criar_relatorio_excel(
        dados_limpos,
        faturamento_total,
        faturamento_por_produto,
        faturamento_por_mes,
        produtos_mais_vendidos
    )

    print("\n========== RELATÓRIO EXCEL ==========")

    print(f"Arquivo gerado com sucesso: {ARQUIVO_EXCEL}")


if __name__ == "__main__":
    main()
