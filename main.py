# Sistema de Controle de Estoque - Projeto Portfólio
# Estudante de Análise e Desenvolvimento de Sistemas

estoque = []

def cadastrar_peca():
    nome = input("Nome da peça: ")
    codigo = input("Código da peça: ")
    quantidade = int(input("Quantidade: "))
    peca = {"nome": nome, "codigo": codigo, "quantidade": quantidade}
    estoque.append(peca)
    print(f"Peça {nome} cadastrada com sucesso!")

def listar_pecas():
    print("\n--- ESTOQUE ATUAL ---")
    if not estoque:
        print("Estoque vazio.")
        return
    for peca in estoque:
        print(f"Código: {peca['codigo']} | Peça: {peca['nome']} | Qtd: {peca['quantidade']}")
        if peca['quantidade'] < 5:
            print("  -> ATENÇÃO: Estoque baixo!")

def dar_baixa():
    codigo = input("Código da peça para dar baixa: ")
    for peca in estoque:
        if peca['codigo'] == codigo:
            qtd = int(input("Quantidade para retirar: "))
            if qtd <= peca['quantidade']:
                peca['quantidade'] -= qtd
                print("Baixa realizada!")
            else:
                print("Quantidade maior que o estoque!")
            return
    print("Peça não encontrada.")

while True:
    print("\n1 - Cadastrar Peça")
    print("2 - Listar Estoque")
    print("3 - Dar Baixa")
    print("0 - Sair")
    opcao = input("Escolha: ")

    if opcao == "1":
        cadastrar_peca()
    elif opcao == "2":
        listar_pecas()
    elif opcao == "3":
        dar_baixa()
    elif opcao == "0":
        print("Saindo...")
        break
    else:
        print("Opção inválida!")
