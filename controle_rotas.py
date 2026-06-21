import unicodedata
import pandas as pd
from datetime import datetime
import os  # Para abrir o Excel automaticamente no Windows

# Função para normalizar o input do usuário
def normalizar(texto):
    texto = texto.strip().lower()
    texto = ''.join(
        c for c in unicodedata.normalize('NFD', texto)
        if unicodedata.category(c) != 'Mn'
    )
    return texto

# ===== TABELA DE TARIFAS =====
tarifas = {
    1: {"B2C": 7.67, "B2B": 30.40, "peso": 0.16},
    2: {"B2C": 9.70, "B2B": 38.43, "peso": 0.20},
    3: {"B2C": 11.47, "B2B": 44.85, "peso": 0.21},
}

# ===== ROTAS =====
grupos = {
    1: ["garanhuns","sao joao","angelim","canhotinho","palmerina","lagoa do ouro",
        "correntes","capoeiras","caetes","lajedo","jupi","jucati","calçado","saloa",
        "paranatama","brejão","terezinha"],
    2: ["cachoeirinha","sao bento do una","belo jardim","aguas belas","iati","bom conselho"],
    3: ["tacaimbo"]
}

rotas = {}
for grupo, cidades in grupos.items():
    for cidade in cidades:
        rotas[normalizar(cidade)] = grupo

# Lista para salvar dados
dados_lancados = []

total_b2b = 0
total_b2c = 0
faturamento_total = 0

print("===== SISTEMA DE CONTROLE DE ROTAS =====")
print("Digite 'sair' a qualquer momento para finalizar.\n")

while True:
    entrada = input("Digite a rota: ")
    rota = normalizar(entrada)

    if rota == "sair":
        break

    if rota not in rotas:
        print(f"Rota '{entrada}' não encontrada. Verifique a lista de cidades.\n")
        continue

    grupo = rotas[rota]

    try:
        b2b = int(input("Quantidade B2B: "))
        b2c = int(input("Quantidade B2C: "))
        peso_total = float(input("Peso total da rota (kg): "))
    except ValueError:
        print("Digite apenas números.\n")
        continue

    valor_b2b = b2b * tarifas[grupo]["B2B"]
    valor_b2c = b2c * tarifas[grupo]["B2C"]
    valor_peso = peso_total * tarifas[grupo]["peso"]
    total_rota = valor_b2b + valor_b2c + valor_peso

    total_b2b += b2b
    total_b2c += b2c
    faturamento_total += total_rota

    # Salvar na lista com data e hora
    dados_lancados.append({
        "Data/Hora": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Rota": entrada.title(),
        "B2B": b2b,
        "B2C": b2c,
        "Peso (kg)": peso_total,
        "Valor B2B": valor_b2b,
        "Valor B2C": valor_b2c,
        "Valor Peso": valor_peso,
        "Total Rota": total_rota
    })

    print(f"\nValor da rota '{entrada.title()}': R$ {total_rota:.2f}\n")

# Resumo
total_entregas = total_b2b + total_b2c

print("\n===== RESUMO GERAL =====")
print(f"Total B2B: {total_b2b}")
print(f"Total B2C: {total_b2c}")
print(f"Total Entregas: {total_entregas}")
print(f"Faturamento Total: R$ {faturamento_total:.2f}")

# Exportar para Excel
df = pd.DataFrame(dados_lancados)
arquivo_excel = "controle_rotas_historico.xlsx"
df.to_excel(arquivo_excel, index=False)
print(f"\n✅ Dados exportados para '{arquivo_excel}'")

# Abrir automaticamente no Excel (Windows)
try:
    os.startfile(arquivo_excel)
    print("✅ Excel aberto automaticamente.")
except Exception as e:
    print("⚠️ Não foi possível abrir o Excel automaticamente:", e)
