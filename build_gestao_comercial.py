import os
import datetime
import xlsxwriter

# Output path
OUTPUT_XLSX = "/workspace/Gestao_Comercial.xlsx"

# Configurable sizes
NUM_CLIENTES = 500
NUM_PRODUTOS = 500
NUM_VENDAS = 5000
NUM_DESPESAS = 2000
NUM_CONTAS = 100
NUM_VENDEDORES = 100
NUM_CATEGORIAS_DESPESA = 20
NUM_MESES_DASH = 12

# Utility helpers

def a1(row_idx_zero_based: int, col_idx_zero_based: int) -> str:
    """Convert row/col (0-based) to A1 notation."""
    col = col_idx_zero_based
    s = ""
    while True:
        s = chr(col % 26 + ord('A')) + s
        col = col // 26 - 1
        if col < 0:
            break
    return f"{s}{row_idx_zero_based + 1}"


def range_a1(r1: int, c1: int, r2: int, c2: int) -> str:
    return f"{a1(r1, c1)}:{a1(r2, c2)}"


def main():
    if os.path.exists(OUTPUT_XLSX):
        os.remove(OUTPUT_XLSX)

    wb = xlsxwriter.Workbook(OUTPUT_XLSX)

    # Formats
    fmt_header = wb.add_format({
        'bold': True,
        'bg_color': '#F2F2F2',
        'border': 1,
        'align': 'center',
        'valign': 'vcenter'
    })
    fmt_money = wb.add_format({'num_format': 'R$ #,##0.00'})
    fmt_percent = wb.add_format({'num_format': '0.00%'})
    fmt_date = wb.add_format({'num_format': 'dd/mm/yyyy'})
    fmt_int = wb.add_format({'num_format': '0'})
    fmt_text = wb.add_format({'text_wrap': False})
    fmt_title = wb.add_format({'bold': True, 'font_size': 14})

    # ===================== Listas =====================
    ws_listas = wb.add_worksheet('Listas')
    ws_listas.freeze_panes(1, 0)

    ws_listas.write(0, 0, 'Vendedores', fmt_header)
    for i in range(1, NUM_VENDEDORES + 1):
        ws_listas.write(i, 0, '')

    formas_pagamento = [
        'Dinheiro', 'Cartão Débito', 'Cartão Crédito', 'PIX', 'Boleto',
        'Transferência', 'Cheque', 'Outros'
    ]
    ws_listas.write(0, 1, 'FormasPagamento', fmt_header)
    for i, v in enumerate(formas_pagamento, start=1):
        ws_listas.write(i, 1, v)

    categorias_despesa = [
        'Aluguel', 'Salários', 'Impostos', 'Marketing', 'Transporte',
        'Serviços', 'Suprimentos', 'Manutenção', 'Tarifas', 'Outros'
    ]
    # Preenche até NUM_CATEGORIAS_DESPESA com vazios
    ws_listas.write(0, 2, 'CategoriasDespesa', fmt_header)
    for i in range(1, NUM_CATEGORIAS_DESPESA + 1):
        ws_listas.write(i, 2, categorias_despesa[i-1] if i-1 < len(categorias_despesa) else '')

    tipos_conta = ['Caixa', 'Conta Corrente', 'Poupança', 'Cartão', 'Carteira Digital', 'Outros']
    ws_listas.write(0, 3, 'TiposConta', fmt_header)
    for i, v in enumerate(tipos_conta, start=1):
        ws_listas.write(i, 3, v)

    status_cliente = ['Ativo', 'Inativo']
    ws_listas.write(0, 4, 'StatusCliente', fmt_header)
    for i, v in enumerate(status_cliente, start=1):
        ws_listas.write(i, 4, v)

    ufs = ['AC','AL','AP','AM','BA','CE','DF','ES','GO','MA','MT','MS','MG','PA','PB','PR','PE','PI','RJ','RN','RS','RO','RR','SC','SP','SE','TO']
    ws_listas.write(0, 5, 'UF', fmt_header)
    for i, v in enumerate(ufs, start=1):
        ws_listas.write(i, 5, v)

    sim_nao = ['Sim', 'Não']
    ws_listas.write(0, 6, 'SimNao', fmt_header)
    for i, v in enumerate(sim_nao, start=1):
        ws_listas.write(i, 6, v)

    # Named ranges for validations
    wb.define_name('ListaVendedores', f"=Listas!{range_a1(1,0,NUM_VENDEDORES,0)}")
    wb.define_name('ListaFormasPagamento', f"=Listas!{range_a1(1,1,len(formas_pagamento),1)}")
    wb.define_name('ListaCategoriasDespesa', f"=Listas!{range_a1(1,2,NUM_CATEGORIAS_DESPESA,2)}")
    wb.define_name('ListaTiposConta', f"=Listas!{range_a1(1,3,len(tipos_conta),3)}")
    wb.define_name('ListaStatusCliente', f"=Listas!{range_a1(1,4,len(status_cliente),4)}")
    wb.define_name('ListaUF', f"=Listas!{range_a1(1,5,len(ufs),5)}")
    wb.define_name('ListaSimNao', f"=Listas!{range_a1(1,6,len(sim_nao),6)}")

    # ===================== Clientes =====================
    ws_clientes = wb.add_worksheet('Clientes')
    ws_clientes.freeze_panes(1, 0)
    ws_clientes.set_column('A:A', 10)
    ws_clientes.set_column('B:B', 28)
    ws_clientes.set_column('C:C', 16)
    ws_clientes.set_column('D:D', 14)
    ws_clientes.set_column('E:E', 28)
    ws_clientes.set_column('F:F', 28)
    ws_clientes.set_column('G:G', 18)
    ws_clientes.set_column('H:H', 6)
    ws_clientes.set_column('I:I', 12)
    ws_clientes.set_column('J:J', 12)
    ws_clientes.set_column('K:K', 24)
    ws_clientes.set_column('L:L', 12)
    ws_clientes.set_column('M:M', 30)

    clientes_headers = [
        'ClienteID','Nome','CPF/CNPJ','Telefone','Email','Endereço','Cidade','Estado','CEP','Data Cadastro','Vendedor Responsável','Status','Observações'
    ]
    ws_clientes.add_table(0, 0, NUM_CLIENTES, len(clientes_headers)-1, {
        'name': 'Clientes',
        'style': 'Table Style Medium 2',
        'columns': [{'header': h} for h in clientes_headers]
    })

    # Data validations
    ws_clientes.data_validation(1, 7, NUM_CLIENTES, 7, {'validate': 'list', 'source': '=ListaUF'})
    ws_clientes.data_validation(1, 10, NUM_CLIENTES, 10, {'validate': 'list', 'source': '=ListaVendedores'})
    ws_clientes.data_validation(1, 11, NUM_CLIENTES, 11, {'validate': 'list', 'source': '=ListaStatusCliente'})
    ws_clientes.data_validation(1, 9, NUM_CLIENTES, 9, {'validate': 'date', 'criteria': 'between', 'minimum': datetime.date(2000,1,1), 'maximum': datetime.date(2100,12,31)})
    wb.define_name('ListaClientes', f"=Clientes!{range_a1(1,1,NUM_CLIENTES,1)}")

    # ===================== Produtos =====================
    ws_prod = wb.add_worksheet('Produtos')
    ws_prod.freeze_panes(1, 0)
    ws_prod.set_column('A:A', 16)
    ws_prod.set_column('B:B', 28)
    ws_prod.set_column('C:C', 18)
    ws_prod.set_column('D:D', 14)
    ws_prod.set_column('E:E', 14)
    ws_prod.set_column('F:F', 16)
    ws_prod.set_column('G:G', 16)
    ws_prod.set_column('H:H', 10)

    produtos_headers = [
        'SKU','Produto','Categoria','Custo Unitário','Preço Venda','Estoque Inicial','Estoque Atual','Ativo'
    ]

    # Predefine formulas for computed columns within the table
    produtos_columns = [
        {'header': 'SKU'},
        {'header': 'Produto'},
        {'header': 'Categoria'},
        {'header': 'Custo Unitário', 'format': fmt_money},
        {'header': 'Preço Venda', 'format': fmt_money},
        {'header': 'Estoque Inicial', 'format': fmt_int},
        {
            'header': 'Estoque Atual',
            'formula': '=IFERROR([@[Estoque Inicial]] - SUMIFS(Vendas[Quantidade], Vendas[SKU], [@SKU]), [@[Estoque Inicial]])',
            'format': fmt_int
        },
        {'header': 'Ativo'}
    ]

    ws_prod.add_table(0, 0, NUM_PRODUTOS, len(produtos_headers)-1, {
        'name': 'Produtos',
        'style': 'Table Style Medium 2',
        'columns': produtos_columns
    })

    ws_prod.data_validation(1, 7, NUM_PRODUTOS, 7, {'validate': 'list', 'source': '=ListaSimNao'})
    wb.define_name('ListaSKUs', f"=Produtos!{range_a1(1,0,NUM_PRODUTOS,0)}")

    # ===================== Contas =====================
    ws_contas = wb.add_worksheet('Contas')
    ws_contas.freeze_panes(1, 0)
    ws_contas.set_column('A:A', 24)
    ws_contas.set_column('B:B', 18)
    ws_contas.set_column('C:C', 16)
    ws_contas.set_column('D:D', 16)
    ws_contas.set_column('E:E', 16)
    ws_contas.set_column('F:F', 16)

    contas_headers = ['Conta','Tipo','Saldo Inicial','Entradas','Saídas','Saldo Atual']

    contas_columns = [
        {'header': 'Conta'},
        {'header': 'Tipo'},
        {'header': 'Saldo Inicial', 'format': fmt_money},
        {
            'header': 'Entradas',
            'formula': '=IFERROR(SUMIFS(Vendas[Total Líquido], Vendas[Conta], [@Conta]), 0)',
            'format': fmt_money
        },
        {
            'header': 'Saídas',
            'formula': '=IFERROR(SUMIFS(Despesas[Valor], Despesas[Conta], [@Conta]), 0)',
            'format': fmt_money
        },
        {
            'header': 'Saldo Atual',
            'formula': '=[@[Saldo Inicial]]+[@Entradas]-[@Saídas]',
            'format': fmt_money
        }
    ]

    ws_contas.add_table(0, 0, NUM_CONTAS, len(contas_headers)-1, {
        'name': 'Contas',
        'style': 'Table Style Medium 2',
        'columns': contas_columns
    })

    ws_contas.data_validation(1, 1, NUM_CONTAS, 1, {'validate': 'list', 'source': '=ListaTiposConta'})
    wb.define_name('ListaContas', f"=Contas!{range_a1(1,0,NUM_CONTAS,0)}")

    # ===================== Vendas =====================
    ws_vendas = wb.add_worksheet('Vendas')
    ws_vendas.freeze_panes(1, 0)
    ws_vendas.set_column('A:A', 10)
    ws_vendas.set_column('B:B', 12)
    ws_vendas.set_column('C:C', 28)
    ws_vendas.set_column('D:D', 20)
    ws_vendas.set_column('E:E', 16)
    ws_vendas.set_column('F:F', 28)
    ws_vendas.set_column('G:G', 12)
    ws_vendas.set_column('H:H', 14)
    ws_vendas.set_column('I:I', 12)
    ws_vendas.set_column('J:J', 14)
    ws_vendas.set_column('K:K', 14)
    ws_vendas.set_column('L:L', 14)
    ws_vendas.set_column('M:M', 14)
    ws_vendas.set_column('N:N', 14)
    ws_vendas.set_column('O:O', 14)
    ws_vendas.set_column('P:P', 14)
    ws_vendas.set_column('Q:Q', 20)
    ws_vendas.set_column('R:R', 20)
    ws_vendas.set_column('S:S', 30)

    vendas_headers = [
        'VendaID','Data','Cliente','Vendedor','SKU','Produto','Quantidade','Preço Unitário','Desconto %','Desconto R$','Total Bruto','Total Desconto','Total Líquido','Custo Unitário','Custo Total','Lucro','Conta','Forma Pagamento','Observações'
    ]

    vendas_columns = [
        {'header': 'VendaID'},
        {'header': 'Data'},
        {'header': 'Cliente'},
        {'header': 'Vendedor'},
        {'header': 'SKU'},
        {
            'header': 'Produto',
            'formula': '=IFERROR(VLOOKUP([@SKU], Produtos[[SKU]:[Produto]], 2, FALSE), "")'
        },
        {'header': 'Quantidade', 'format': fmt_int},
        {
            'header': 'Preço Unitário',
            'formula': '=IFERROR(VLOOKUP([@SKU], Produtos[[SKU]:[Preço Venda]], 5, FALSE), 0)',
            'format': fmt_money
        },
        {'header': 'Desconto %', 'format': fmt_percent},
        {'header': 'Desconto R$', 'format': fmt_money},
        {
            'header': 'Total Bruto',
            'formula': '=[@Quantidade]*[@[Preço Unitário]]',
            'format': fmt_money
        },
        {
            'header': 'Total Desconto',
            'formula': '=IF(NOT(ISBLANK([@[Desconto R$]])), [@[Desconto R$]], N(@[Desconto %]) * [@[Total Bruto]])',
            'format': fmt_money
        },
        {
            'header': 'Total Líquido',
            'formula': '=[@[Total Bruto]]-[@[Total Desconto]]',
            'format': fmt_money
        },
        {
            'header': 'Custo Unitário',
            'formula': '=IFERROR(VLOOKUP([@SKU], Produtos[[SKU]:[Custo Unitário]], 4, FALSE), 0)',
            'format': fmt_money
        },
        {
            'header': 'Custo Total',
            'formula': '=[@Quantidade]*[@[Custo Unitário]]',
            'format': fmt_money
        },
        {
            'header': 'Lucro',
            'formula': '=[@[Total Líquido]]-[@[Custo Total]]',
            'format': fmt_money
        },
        {'header': 'Conta'},
        {'header': 'Forma Pagamento'},
        {'header': 'Observações'}
    ]

    ws_vendas.add_table(0, 0, NUM_VENDAS, len(vendas_headers)-1, {
        'name': 'Vendas',
        'style': 'Table Style Medium 2',
        'columns': vendas_columns
    })

    # Validations for Vendas
    ws_vendas.data_validation(1, 1, NUM_VENDAS, 1, {'validate': 'date', 'criteria': 'between', 'minimum': datetime.date(2000,1,1), 'maximum': datetime.date(2100,12,31)})
    ws_vendas.data_validation(1, 2, NUM_VENDAS, 2, {'validate': 'list', 'source': '=ListaClientes'})
    ws_vendas.data_validation(1, 3, NUM_VENDAS, 3, {'validate': 'list', 'source': '=ListaVendedores'})
    ws_vendas.data_validation(1, 4, NUM_VENDAS, 4, {'validate': 'list', 'source': '=ListaSKUs'})
    ws_vendas.data_validation(1, 6, NUM_VENDAS, 6, {'validate': 'integer', 'criteria': '>=', 'value': 0})
    ws_vendas.data_validation(1, 8, NUM_VENDAS, 8, {'validate': 'decimal', 'criteria': 'between', 'minimum': 0, 'maximum': 1})
    ws_vendas.data_validation(1, 16, NUM_VENDAS, 16, {'validate': 'list', 'source': '=ListaContas'})
    ws_vendas.data_validation(1, 17, NUM_VENDAS, 17, {'validate': 'list', 'source': '=ListaFormasPagamento'})

    # ===================== Despesas =====================
    ws_desp = wb.add_worksheet('Despesas')
    ws_desp.freeze_panes(1, 0)
    ws_desp.set_column('A:A', 12)
    ws_desp.set_column('B:B', 22)
    ws_desp.set_column('C:C', 22)
    ws_desp.set_column('D:D', 32)
    ws_desp.set_column('E:E', 24)
    ws_desp.set_column('F:F', 20)
    ws_desp.set_column('G:G', 16)
    ws_desp.set_column('H:H', 30)

    despesas_headers = ['Data','Categoria','Subcategoria','Descrição','Fornecedor','Conta','Valor','Observações']

    despesas_columns = [
        {'header': 'Data'},
        {'header': 'Categoria'},
        {'header': 'Subcategoria'},
        {'header': 'Descrição'},
        {'header': 'Fornecedor'},
        {'header': 'Conta'},
        {'header': 'Valor', 'format': fmt_money},
        {'header': 'Observações'}
    ]

    ws_desp.add_table(0, 0, NUM_DESPESAS, len(despesas_headers)-1, {
        'name': 'Despesas',
        'style': 'Table Style Medium 2',
        'columns': despesas_columns
    })

    ws_desp.data_validation(1, 0, NUM_DESPESAS, 0, {'validate': 'date', 'criteria': 'between', 'minimum': datetime.date(2000,1,1), 'maximum': datetime.date(2100,12,31)})
    ws_desp.data_validation(1, 1, NUM_DESPESAS, 1, {'validate': 'list', 'source': '=ListaCategoriasDespesa'})
    ws_desp.data_validation(1, 5, NUM_DESPESAS, 5, {'validate': 'list', 'source': '=ListaContas'})

    # ===================== Parâmetros =====================
    ws_param = wb.add_worksheet('Parametros')
    ws_param.set_column('A:A', 24)
    ws_param.set_column('B:B', 18)

    ws_param.write(0, 0, 'Parâmetro', fmt_header)
    ws_param.write(0, 1, 'Valor', fmt_header)
    ws_param.write(1, 0, 'Data Início (período)')
    ws_param.write(2, 0, 'Data Fim (período)')

    ws_param.write_formula(1, 1, '=DATE(YEAR(TODAY()),1,1)', fmt_date)
    ws_param.write_formula(2, 1, '=TODAY()', fmt_date)

    wb.define_name('DataInicio', '=Parametros!$B$2')
    wb.define_name('DataFim', '=Parametros!$B$3')

    # ===================== Resumo =====================
    ws_resumo = wb.add_worksheet('Resumo')
    ws_resumo.set_column('A:A', 28)
    ws_resumo.set_column('B:B', 20)
    ws_resumo.write(0, 0, 'Indicador', fmt_header)
    ws_resumo.write(0, 1, 'Valor', fmt_header)

    indicadores = [
        ('Receita (período)', '=IFERROR(SUMIFS(Vendas[Total Líquido], Vendas[Data], ">="&DataInicio, Vendas[Data], "<="&DataFim), 0)'),
        ('Custo (período)', '=IFERROR(SUMIFS(Vendas[Custo Total], Vendas[Data], ">="&DataInicio, Vendas[Data], "<="&DataFim), 0)'),
        ('Lucro Vendas (período)', '=IFERROR(SUMIFS(Vendas[Lucro], Vendas[Data], ">="&DataInicio, Vendas[Data], "<="&DataFim), 0)'),
        ('Despesas (período)', '=IFERROR(SUMIFS(Despesas[Valor], Despesas[Data], ">="&DataInicio, Despesas[Data], "<="&DataFim), 0)'),
        ('Lucro Líquido (período)', '=B4-B5'),
        ('Vendas (Qtd no período)', '=IFERROR(COUNTIFS(Vendas[Data], ">="&DataInicio, Vendas[Data], "<="&DataFim), 0)'),
        ('Ticket Médio (período)', '=IFERROR(B2/B7, 0)')
    ]
    for i, (label, formula) in enumerate(indicadores, start=1):
        ws_resumo.write(i, 0, label)
        ws_resumo.write_formula(i, 1, formula, fmt_money if i in [1,2,3,4,5,7] else None)

    # ===================== DashboardData =====================
    ws_dd = wb.add_worksheet('DashboardData')
    ws_dd.hide_gridlines(2)

    # Meses e Séries
    ws_dd.write(0, 0, 'Mês', fmt_header)
    ws_dd.write(0, 1, 'Receita', fmt_header)
    ws_dd.write(0, 2, 'Lucro', fmt_header)
    ws_dd.write(0, 3, 'Despesas', fmt_header)
    ws_dd.write(0, 4, 'Saldo Total', fmt_header)

    # A2: primeiro dia do mês da DataInicio
    ws_dd.write_formula(1, 0, '=EOMONTH(DataInicio,-1)+1', fmt_date)
    for i in range(2, NUM_MESES_DASH+1):
        ws_dd.write_formula(i, 0, f'=EDATE({a1(2,0)},{i-1})', fmt_date)

    # Séries por mês (linhas 2..NUM_MESES_DASH+1)
    for r in range(1, NUM_MESES_DASH+1):
        row = r + 0
        mes_cell = a1(row, 0)
        end_mes_cell = f"=EOMONTH({mes_cell},0)"
        next_mes_cell = f"=EOMONTH({mes_cell},0)+1"
        # Receita
        ws_dd.write_formula(row, 1, f'=IFERROR(SUMIFS(Vendas[Total Líquido], Vendas[Data], ">="&{mes_cell}, Vendas[Data], "<"&{next_mes_cell}), 0)', fmt_money)
        # Lucro
        ws_dd.write_formula(row, 2, f'=IFERROR(SUMIFS(Vendas[Lucro], Vendas[Data], ">="&{mes_cell}, Vendas[Data], "<"&{next_mes_cell}), 0)', fmt_money)
        # Despesas
        ws_dd.write_formula(row, 3, f'=IFERROR(SUMIFS(Despesas[Valor], Despesas[Data], ">="&{mes_cell}, Despesas[Data], "<"&{next_mes_cell}), 0)', fmt_money)
        # Saldo Total acumulado até fim do mês
        ws_dd.write_formula(row, 4, f'=SUM(Contas[Saldo Inicial]) + IFERROR(SUMIFS(Vendas[Total Líquido], Vendas[Data], "<="&EOMONTH({mes_cell},0)), 0) - IFERROR(SUMIFS(Despesas[Valor], Despesas[Data], "<="&EOMONTH({mes_cell},0)), 0)', fmt_money)

    # Receita por Produto (área oculta auxiliar)
    base_row_pp = 0
    base_col_pp = 7  # H
    ws_dd.write(base_row_pp, base_col_pp + 0, 'Produto', fmt_header)
    ws_dd.write(base_row_pp, base_col_pp + 1, 'Receita', fmt_header)
    ws_dd.write(base_row_pp, base_col_pp + 2, 'Lucro', fmt_header)
    for i in range(1, NUM_PRODUTOS + 1):
        # Produto nome
        ws_dd.write_formula(base_row_pp + i, base_col_pp + 0, f'=INDEX(Produtos[Produto], {i})')
        # Receita por SKU no período
        ws_dd.write_formula(base_row_pp + i, base_col_pp + 1, f'=IFERROR(SUMIFS(Vendas[Total Líquido], Vendas[SKU], INDEX(Produtos[SKU], {i}), Vendas[Data], ">="&DataInicio, Vendas[Data], "<="&DataFim), 0)', fmt_money)
        # Lucro por SKU no período
        ws_dd.write_formula(base_row_pp + i, base_col_pp + 2, f'=IFERROR(SUMIFS(Vendas[Lucro], Vendas[SKU], INDEX(Produtos[SKU], {i}), Vendas[Data], ">="&DataInicio, Vendas[Data], "<="&DataFim), 0)', fmt_money)

    # Top 10 Produtos (K,L)
    base_row_tp = 0
    base_col_tp = 10  # K
    ws_dd.write(base_row_tp, base_col_tp + 0, 'Receita Top', fmt_header)
    ws_dd.write(base_row_tp, base_col_tp + 1, 'Produto (Top)', fmt_header)
    receitas_range = f"{a1(base_row_pp+1, base_col_pp+1)}:{a1(base_row_pp+NUM_PRODUTOS, base_col_pp+1)}"
    produtos_range = f"{a1(base_row_pp+1, base_col_pp+0)}:{a1(base_row_pp+NUM_PRODUTOS, base_col_pp+0)}"
    for i in range(1, 11):
        ws_dd.write_formula(base_row_tp + i, base_col_tp + 0, f'=IFERROR(LARGE({receitas_range}, {i}), 0)', fmt_money)
        ws_dd.write_formula(base_row_tp + i, base_col_tp + 1, f'=IF({a1(base_row_tp+i, base_col_tp)}=0, "", INDEX({produtos_range}, MATCH({a1(base_row_tp+i, base_col_tp)}, {receitas_range}, 0)))')

    # Vendas por Cliente (N,O) e Top 10 (P,Q)
    base_col_pc = 13  # N
    ws_dd.write(0, base_col_pc + 0, 'Cliente', fmt_header)
    ws_dd.write(0, base_col_pc + 1, 'Receita Cliente', fmt_header)
    for i in range(1, NUM_CLIENTES + 1):
        ws_dd.write_formula(i, base_col_pc + 0, f'=INDEX(Clientes[Nome], {i})')
        ws_dd.write_formula(i, base_col_pc + 1, f'=IFERROR(SUMIFS(Vendas[Total Líquido], Vendas[Cliente], INDEX(Clientes[Nome], {i}), Vendas[Data], ">="&DataInicio, Vendas[Data], "<="&DataFim), 0)', fmt_money)

    base_col_tc = 15  # P
    ws_dd.write(0, base_col_tc + 0, 'Receita Top Clientes', fmt_header)
    ws_dd.write(0, base_col_tc + 1, 'Cliente (Top)', fmt_header)
    receitas_cli_range = f"{a1(1, base_col_pc+1)}:{a1(NUM_CLIENTES, base_col_pc+1)}"
    clientes_range = f"{a1(1, base_col_pc+0)}:{a1(NUM_CLIENTES, base_col_pc+0)}"
    for i in range(1, 11):
        ws_dd.write_formula(i, base_col_tc + 0, f'=IFERROR(LARGE({receitas_cli_range}, {i}), 0)', fmt_money)
        ws_dd.write_formula(i, base_col_tc + 1, f'=IF({a1(i, base_col_tc)}=0, "", INDEX({clientes_range}, MATCH({a1(i, base_col_tc)}, {receitas_cli_range}, 0)))')

    # Vendas por Vendedor (R,S) e Top 10 (T,U)
    base_col_pv = 17  # R
    ws_dd.write(0, base_col_pv + 0, 'Vendedor', fmt_header)
    ws_dd.write(0, base_col_pv + 1, 'Receita Vendedor', fmt_header)
    for i in range(1, NUM_VENDEDORES + 1):
        ws_dd.write_formula(i, base_col_pv + 0, f'=INDEX(ListaVendedores, {i})')
        ws_dd.write_formula(i, base_col_pv + 1, f'=IFERROR(SUMIFS(Vendas[Total Líquido], Vendas[Vendedor], INDEX(ListaVendedores, {i}), Vendas[Data], ">="&DataInicio, Vendas[Data], "<="&DataFim), 0)', fmt_money)

    base_col_tv = 19  # T
    ws_dd.write(0, base_col_tv + 0, 'Receita Top Vendedores', fmt_header)
    ws_dd.write(0, base_col_tv + 1, 'Vendedor (Top)', fmt_header)
    receitas_vend_range = f"{a1(1, base_col_pv+1)}:{a1(NUM_VENDEDORES, base_col_pv+1)}"
    vendedores_range = f"{a1(1, base_col_pv+0)}:{a1(NUM_VENDEDORES, base_col_pv+0)}"
    for i in range(1, 11):
        ws_dd.write_formula(i, base_col_tv + 0, f'=IFERROR(LARGE({receitas_vend_range}, {i}), 0)', fmt_money)
        ws_dd.write_formula(i, base_col_tv + 1, f'=IF({a1(i, base_col_tv)}=0, "", INDEX({vendedores_range}, MATCH({a1(i, base_col_tv)}, {receitas_vend_range}, 0)))')

    # Despesas por Categoria (V,W)
    base_col_dc = 21  # V
    ws_dd.write(0, base_col_dc + 0, 'Categoria', fmt_header)
    ws_dd.write(0, base_col_dc + 1, 'Valor', fmt_header)
    for i in range(1, NUM_CATEGORIAS_DESPESA + 1):
        ws_dd.write_formula(i, base_col_dc + 0, f'=INDEX(ListaCategoriasDespesa, {i})')
        ws_dd.write_formula(i, base_col_dc + 1, f'=IFERROR(SUMIFS(Despesas[Valor], Despesas[Categoria], INDEX(ListaCategoriasDespesa, {i}), Despesas[Data], ">="&DataInicio, Despesas[Data], "<="&DataFim), 0)', fmt_money)

    # ===================== Dashboard =====================
    ws_dash = wb.add_worksheet('Dashboard')
    ws_dash.hide_gridlines(2)
    ws_dash.set_column('A:A', 2)
    ws_dash.set_column('B:B', 42)
    ws_dash.set_column('C:C', 2)
    ws_dash.set_column('D:D', 42)
    ws_dash.set_column('E:E', 2)

    ws_dash.write(0, 1, 'Dashboard - Gestão Comercial', fmt_title)
    ws_dash.write(1, 1, 'Período:', fmt_header)
    ws_dash.write(1, 2, '')
    ws_dash.write_formula(1, 1 + 1, '=Parametros!$B$2', fmt_date)
    ws_dash.write(1, 3, 'até', fmt_header)
    ws_dash.write_formula(1, 3 + 1, '=Parametros!$B$3', fmt_date)

    # Receita mensal (col chart) + Lucro (line)
    chart_mensal = wb.add_chart({'type': 'column'})
    chart_mensal.set_title({'name': 'Receita Mensal'})
    chart_mensal.set_x_axis({'date_axis': True})
    chart_mensal.set_y_axis({'name': 'R$'})
    chart_mensal.add_series({
        'name': 'Receita',
        'categories': ['DashboardData', 1, 0, NUM_MESES_DASH, 0],
        'values':     ['DashboardData', 1, 1, NUM_MESES_DASH, 1]
    })
    chart_lucro_line = wb.add_chart({'type': 'line'})
    chart_lucro_line.add_series({
        'name': 'Lucro',
        'categories': ['DashboardData', 1, 0, NUM_MESES_DASH, 0],
        'values':     ['DashboardData', 1, 2, NUM_MESES_DASH, 2]
    })
    chart_mensal.combine(chart_lucro_line)
    ws_dash.insert_chart(3, 1, chart_mensal, {'x_scale': 1.1, 'y_scale': 1.1})

    # Faturamento por Produto (Top 10)
    chart_top_prod = wb.add_chart({'type': 'bar'})
    chart_top_prod.set_title({'name': 'Faturamento por Produto (Top 10)'})
    chart_top_prod.set_y_axis({'name': 'Produto'})
    chart_top_prod.set_x_axis({'name': 'R$'})
    chart_top_prod.add_series({
        'name': 'Receita',
        'categories': ['DashboardData', 1, 11, 10, 11],  # L2:L11
        'values':     ['DashboardData', 1, 10, 10, 10]   # K2:K11
    })
    ws_dash.insert_chart(3, 3, chart_top_prod, {'x_scale': 1.1, 'y_scale': 1.1})

    # Despesas por Categoria (pizza)
    chart_desp_cat = wb.add_chart({'type': 'pie'})
    chart_desp_cat.set_title({'name': 'Despesas por Categoria'})
    chart_desp_cat.add_series({
        'name': 'Despesas',
        'categories': ['DashboardData', 1, 21, NUM_CATEGORIAS_DESPESA, 21],  # V2:Vn
        'values':     ['DashboardData', 1, 22, NUM_CATEGORIAS_DESPESA, 22]   # W2:Wn
    })
    ws_dash.insert_chart(20, 1, chart_desp_cat, {'x_scale': 1.0, 'y_scale': 1.0})

    # Vendas por Cliente (Top 10)
    chart_top_cli = wb.add_chart({'type': 'bar'})
    chart_top_cli.set_title({'name': 'Vendas por Cliente (Top 10)'})
    chart_top_cli.add_series({
        'name': 'Receita',
        'categories': ['DashboardData', 1, 16, 10, 16],  # Q2:Q11 (Cliente Top)
        'values':     ['DashboardData', 1, 15, 10, 15]   # P2:P11 (Receita Top)
    })
    ws_dash.insert_chart(20, 3, chart_top_cli, {'x_scale': 1.1, 'y_scale': 1.1})

    # Vendas por Vendedor (Top 10)
    chart_top_vend = wb.add_chart({'type': 'bar'})
    chart_top_vend.set_title({'name': 'Vendas por Vendedor (Top 10)'})
    chart_top_vend.add_series({
        'name': 'Receita',
        'categories': ['DashboardData', 1, 20, 10, 20],  # U2:U11
        'values':     ['DashboardData', 1, 19, 10, 19]   # T2:T11
    })
    ws_dash.insert_chart(37, 1, chart_top_vend, {'x_scale': 1.1, 'y_scale': 1.1})

    # Saldo total ao longo do tempo (line)
    chart_saldo = wb.add_chart({'type': 'line'})
    chart_saldo.set_title({'name': 'Saldo Total ao longo do tempo'})
    chart_saldo.add_series({
        'name': 'Saldo Total',
        'categories': ['DashboardData', 1, 0, NUM_MESES_DASH, 0],
        'values':     ['DashboardData', 1, 4, NUM_MESES_DASH, 4]
    })
    ws_dash.insert_chart(37, 3, chart_saldo, {'x_scale': 1.1, 'y_scale': 1.1})

    # ===================== Guia =====================
    ws_help = wb.add_worksheet('Guia')
    ws_help.set_column('A:A', 120)
    guia = [
        'Como usar:',
        '1) Preencha primeiro as abas Listas (vendedores), Contas, Clientes e Produtos.',
        '2) Lance Vendas informando Data, Cliente, Vendedor, SKU, Quantidade, Conta e Forma de Pagamento. Os valores de Produto, Preço, Custo e totais são automáticos.',
        '3) Lance Despesas com Data, Categoria e Conta.',
        '4) Ajuste as datas do período na aba Parametros para atualizar Resumo e Dashboard.',
        '5) Estoque Atual é calculado com base nas vendas por SKU.',
        '6) Saldo Atual das Contas considera Entradas (vendas) e Saídas (despesas).',
        '7) Desconto pode ser porcentagem (0 a 1) ou valor. Se preencher valor, ele prevalece.',
        '8) O Dashboard mostra: Receita mensal, Faturamento por produto (Top 10), Lucro, Despesas por categoria, Saldo total, Vendas por cliente e vendedor.'
    ]
    for i, line in enumerate(guia):
        if i == 0:
            ws_help.write(i, 0, line, fmt_title)
        else:
            ws_help.write(i, 0, line)

    wb.close()

if __name__ == '__main__':
    main()