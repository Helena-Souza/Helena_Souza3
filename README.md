### Preparação do script usando bibliotecas 

# 1. Ler os dados do excel
    try:
        df = pd.read_excel("vendas.xlsx")
    except FileNotFoundError:
        print("Erro: O arquivo 'vendas.xlsx' não foi encontrado.")
        return

    # 2. PROCESSAR DADOS (Ex: Calcular total de cada linha)
    df['Total'] = df['Quantidade'] * df['Preço']
    valor_final = df['Total'].sum()

    # 3. CRIAR O PDF
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Arial", "B", 16)

    # Título
    pdf.cell(190, 10, "Relatório de Vendas Mensal", ln=True, align='C')
    pdf.ln(10) # Quebra de linha

    # Cabeçalho da Tabela
    pdf.set_font("Arial", "B", 12)
    pdf.cell(60, 10, "Produto", 1)
    pdf.cell(40, 10, "Qtd", 1)
    pdf.cell(40, 10, "Preço Unit.", 1)
    pdf.cell(50, 10, "Total Item", 1, ln=True)

    # Dados da Tabela
    pdf.set_font("Arial", "", 12)
    for index, row in df.iterrows():
        pdf.cell(60, 10, str(row['Produto']), 1)
        pdf.cell(40, 10, str(row['Quantidade']), 1)
        pdf.cell(40, 10, f"R$ {row['Preço']:.2f}", 1)
        pdf.cell(50, 10, f"R$ {row['Total']:.2f}", 1, ln=True)

    # Total Geral
    pdf.ln(10)
    pdf.set_font("Arial", "B", 14)
    pdf.cell(190, 10, f"Valor Total do Relatório: R$ {valor_final:.2f}", align='R')

    # 4. SALVAR O ARQUIVO
    pdf.output("Relatorio_Final.pdf")
    print("✅ PDF gerado com sucesso!")

if __name__ == "__main__":
    gerar_relatorio_pdf()
