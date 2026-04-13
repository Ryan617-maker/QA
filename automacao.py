from docx import Document
from docx.shared import Inches


document = Document()

tipo_de_teste = input("Qual é o tipo de teste que você irá executar?") #Tipo de teste/testes
escopo_do_projeto = input("Qual o escopo do projeto?") #ESCOPO É A DESCRIÇÃO/FINALIDADE DO PROJETO

document.add_heading('Caso de Teste', 0)

document.add_heading('1. Introdução', level=1) #Titulo - 1
document.add_paragraph(f'Este documento detalha um caso de teste {tipo_de_teste}')

document.add_heading('2. Escopo', level=1) #Titulo - 2
document.add_paragraph(f"{escopo_do_projeto}")

document.add_heading('3. Casos de teste', level=1) #Titulo - 2

gravacoes = [("CT01", "login invalido", "Cadastrado", "Inserir senha", "Dados inválidos", "login inválido", "Não executado", "Ryan"), 
              ("CT02", "login valido", "Cadastrado", "Inserir senha", "Dados válidos", "login válido", "Não executado", "Ryan"),
              ("CT03", "cadastro invalido", "Não cadastrado", "Inserir dados", "Dados inválidos", "cadastro inválido", "Não executado", "Ryan"),]

table = document.add_table(rows=1, cols=8)
hdr_cells = table.rows[0].cells
hdr_cells[0].text = 'ID'
hdr_cells[1].text = 'Cenário'
hdr_cells[2].text = 'Pré-condição'
hdr_cells[3].text = 'Passos'
hdr_cells[4].text = 'Entrada'
hdr_cells[5].text = 'Resultado Esperado'
hdr_cells[6].text = 'Status'
hdr_cells[7].text = 'Autor do teste'

for id, cenario, precondicao, passos, entrada, resultado, status, autor in gravacoes:
    row_cells = table.add_row().cells
    row_cells[0].text = id
    row_cells[1].text = cenario
    row_cells[2].text = precondicao
    row_cells[3].text = passos
    row_cells[4].text = entrada
    row_cells[5].text = resultado
    row_cells[6].text = status
    row_cells[7].text = autor


document.add_page_break()

document.save('demo.docx')