# Automatizador de planilhas

Projeto que fiz para praticar automação com Python: ele pega uma planilha de
vendas meio bagunçada — linha duplicada, preço escrito como texto, produto com
espaço sobrando e maiúscula fora do lugar — limpa tudo e devolve um relatório
pronto em Excel.

## O que ele faz

- Lê um arquivo CSV com as colunas `data`, `produto`, `quantidade` e `preco`
- Remove linhas duplicadas e registros inválidos
- Padroniza os nomes dos produtos e converte preços no formato `R$ 1.234,56`
  para número
- Calcula o faturamento total, por produto e por mês, e descobre o produto
  mais vendido
- Gera o `relatorio.xlsx` com uma aba de resumo e outra com os dados limpos,
  já formatado em reais

## Como rodar

```bash
pip install pandas openpyxl
python main.py
```

É só deixar o `vendas_exemplo.csv` na mesma pasta do `main.py`. No final ele
imprime o resumo no terminal e cria o `relatorio.xlsx`.

## Por que fiz

Estou no 2º semestre de Engenharia da Computação e queria um projeto com cara
de problema real, daqueles que aparecem em trabalho freelancer: alguém com uma
planilha desorganizada precisando de um relatório confiável sem fazer conta na
mão. Aprendi bastante sobre tratamento de dados com pandas no caminho,
principalmente com preço em formato brasileiro, que é mais chato do que parece.
