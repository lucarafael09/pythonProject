import json
import os

import pandas as pd


# Dicionários principais
livros = {}
emprestados = {}


# --- Persistência com JSON ---
def salvar_dados():
    with open("dados_livros.json", "w", encoding="utf-8") as f:
        json.dump({"livros": livros, "emprestados": emprestados}, f, ensure_ascii=False, indent=4)


def carregar_dados():
    global livros, emprestados
    if os.path.exists("dados_livros.json"):
        with open("dados_livros.json", "r", encoding="utf-8") as f:
            dados = json.load(f)
            livros = dados.get("livros", {})
            emprestados = dados.get("emprestados", {})

# --- Geração de código para livros ---
def gerar_codigo_livro():
    codigos_existentes = [cod for cod in livros.keys() if cod.startswith("LIVRO")]
    
    if not codigos_existentes:
        return "LIVRO001"
    
    numeros = [int(cod.replace("LIVRO", "")) for cod in codigos_existentes]
    proximo_numero = max(numeros) + 1
    return f"LIVRO{proximo_numero:03d}"

# --- Cadastro de livros ---
def cadastrar_livro():
    codigo = gerar_codigo_livro()
    titulo = input("Título do livro: ").strip()
    autor = input("Autor do livro: ").strip()

    livros[codigo] = {"titulo": titulo, "autor": autor}
    print(f"✅ Livro cadastrado com sucesso. Código gerado: {codigo}")
    salvar_dados()
    exportar_para_excel()



# --- Listagem dos livros com formatação ---
def listar_livros():
    if not livros:
        print("📭 Nenhum livro cadastrado.")
    else:
        print(f"\n{'Código'.ljust(10)}{'Título'.ljust(30)}{'Autor'.ljust(20)}{'Status'}")
        print("-" * 70)
        for codigo, info in livros.items():
            status = "Emprestado" if codigo in emprestados else "Disponível"
            print(f"{codigo.ljust(10)}{info['titulo'].ljust(30)}{info['autor'].ljust(20)}{status}")



def exportar_para_excel(excluir_codigo=None):
    if not livros and not excluir_codigo:
        print("📭 Nenhum livro para exportar.")
        return

    lista = []
    for codigo, info in livros.items():
        lista.append({
            "Código": codigo,
            "Título": info["titulo"],
            "Autor": info["autor"],
            "Status": "Emprestado" if codigo in emprestados else "Disponível",
            "Emprestado para": emprestados.get(codigo, ""),
            "Excluído": ""  # vazio para os livros existentes
        })

    # Caso tenha um livro excluído, adiciona uma linha para registrar exclusão
    if excluir_codigo:
        lista.append({
            "Código": excluir_codigo,
            "Título": "",
            "Autor": "",
            "Status": "Excluído",
            "Emprestado para": "",
            "Excluído": "Livro excluído por estar inutilizável"
        })

    df = pd.DataFrame(lista)

    try:
        df.to_excel("livros.xlsx", index=False)
        print("✅ Dados exportados para 'livros.xlsx'.")
    except PermissionError:
        print("❌ Não foi possível salvar 'livros.xlsx'. Feche o arquivo se ele estiver aberto e tente novamente ou realize a alteração manualmente.")


# --- Empréstimo ---
def emprestar_livro():
    identificador = input("Código ou título do livro a emprestar: ").strip()

    if identificador in livros:
        codigo = identificador
    else:
        encontrados = [cod for cod, info in livros.items() if info["titulo"].lower() == identificador.lower()]
        if len(encontrados) == 1:
            codigo = encontrados[0]
        elif len(encontrados) > 1:
            print("⚠️ Há mais de um livro com esse título. Use o código:")
            for cod in encontrados:
                print(f"{cod} - {livros[cod]['titulo']} ({livros[cod]['autor']})")
            return
        else:
            print("❌ Livro não encontrado.")
            return

    if codigo in emprestados:
        print("⚠️ Livro já está emprestado.")
    else:
        nome = input("Nome do usuário: ").strip()
        emprestados[codigo] = nome
        print("📚 Livro emprestado com sucesso.")
        salvar_dados()
        exportar_para_excel()  

# --- Devolução ---
def devolver_livro():
    identificador = input("Código ou título do livro a devolver: ").strip()

    if identificador in emprestados:
        codigo = identificador
    else:
        encontrados = [cod for cod in emprestados if livros[cod]["titulo"].lower() == identificador.lower()]
        if len(encontrados) == 1:
            codigo = encontrados[0]
        elif len(encontrados) > 1:
            print("⚠️ Há mais de um livro emprestado com esse título. Use o código:")
            for cod in encontrados:
                print(f"{cod} - {livros[cod]['titulo']} ({livros[cod]['autor']})")
            return
        else:
            print("❌ Livro não encontrado ou não está emprestado.")
            return

    # Remover do emprestados (devolução)
    del emprestados[codigo]
    print("✅ Livro devolvido com sucesso.")

    # Perguntar se o livro veio com alguma rasura
    while True:
        rasura = input("O livro veio com alguma rasura? (1 - Sim / 2 - Não): ").strip()
        if rasura in ("1", "2"):
            break
        print("❌ Opção inválida. Digite 1 para Sim ou 2 para Não.")

    # Caso tenha rasura, verificar se ainda pode ser utilizado
    if rasura == "1":
        while True:
            pode_usar = input("O livro ainda pode ser utilizado? (1 - Sim / 2 - Não): ").strip()
            if pode_usar in ("1", "2"):
                break
            print("❌ Opção inválida. Digite 1 para Sim ou 2 para Não.")

        if pode_usar == "2":
            # Excluir livro automaticamente
            livro = livros.pop(codigo, None)
            # Remover emprestado (já removido acima, mas garantir)
            emprestados.pop(codigo, None)

            print(f"🗑️ O livro '{livro['titulo']}' foi excluído por estar inutilizável.")
            # Salvar e exportar já com exclusão
            salvar_dados()
            exportar_para_excel(excluir_codigo=codigo)  # Passa código excluído para marcar no excel
            return

    # Salvar normalmente se não excluiu
    salvar_dados()
    exportar_para_excel()

# --- Exclusão de livros ---

def excluir_livro():
    identificador = input("Digite o código ou título do livro que deseja excluir: ").strip()

    if identificador in livros:
        codigo = identificador
    else:
        encontrados = [cod for cod, info in livros.items() if info["titulo"].lower() == identificador.lower()]
        if len(encontrados) == 1:
            codigo = encontrados[0]
        elif len(encontrados) > 1:
            print("⚠️ Há mais de um livro com esse título. Use o código:")
            for cod in encontrados:
                print(f"{cod} - {livros[cod]['titulo']} ({livros[cod]['autor']})")
            return
        else:
            print("❌ Livro não encontrado.")
            return

    # Aqui você pode verificar se o código ainda existe (extra proteção)
    if codigo not in livros:
        print("❌ Livro não encontrado para exclusão.")
        return

    livro = livros[codigo]
    print(f"\n🗑️ Você está prestes a excluir: {livro['titulo']} ({livro['autor']}) [Código: {codigo}]")
    confirmacao = input("Tem certeza? Digite 1 para SIM ou 2 para NÃO: ").strip()

    if confirmacao == "1":
        livros.pop(codigo, None)       # Remove o livro, evita KeyError se não existir
        emprestados.pop(codigo, None)  # Remove o empréstimo, evita KeyError se não existir
        salvar_dados()
        exportar_para_excel()          # Atualiza o arquivo Excel automaticamente
        print("✅ Livro excluído com sucesso.")
    else:
        print("❌ Exclusão cancelada.")


# --- Menu principal ---
def menu():
    carregar_dados()
    while True:
        print("\n📘 Menu:")
        print("1. Cadastrar Livro")
        print("2. Listar Livros")
        print("3. Emprestar Livro")
        print("4. Devolver Livro")
        print("5. Excluir Livro")
        print("6. Sair")

        opcao = input("Escolha uma opção: ").strip()

        if opcao == "1":
            cadastrar_livro()
        elif opcao == "2":
            listar_livros()
        elif opcao == "3":
            emprestar_livro()
        elif opcao == "4":
            devolver_livro()
        elif opcao == "5":
            excluir_livro()
        elif opcao == "6":
            print("📤 Saindo... Dados salvos.")
            break
        else:
            print("❌ Opção inválida.")

menu()
