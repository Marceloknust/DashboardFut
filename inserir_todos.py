"""
Reconstrói a planilha com TODOS os jogos históricos.
SEM coluna Posição. Colunas: Data, Time, Jogador, Gols, Contra, Gols Pro, Gols Sofridos, Base, Status, Pontos
"""
import openpyxl
from datetime import datetime
import shutil

FILE = "dados_fut_copia.xlsx"
ORIGINAL = r"c:\Users\PC_KNUST\OneDrive\Documentos\dados fut.xlsx"

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Planilha1"

# Cabeçalho SEM Posição
ws.append(["Data", "Time", "Jogador", "Gols", "Contra", "Gols Pro (Time)", "Gols Sofridos (time)", "Base", "Status", "Pontos"])

# Goleiros conhecidos
GOLEIROS = {"Dudu", "Rodrigo", "Kevin", "Gilson", "Ramon", "Bill"}

def base_for(nome):
    return "Goleiro" if nome in GOLEIROS else "Linha"

def status_pts(gols_pro, gols_sofridos):
    if gols_pro > gols_sofridos:
        return "Vitoria", 3
    elif gols_pro < gols_sofridos:
        return "Derrota", 0
    else:
        return "Empate", 1

def add_match(dt, time_name, players, gols_pro, gols_sofridos):
    """players: list of (nome, gols, contra)"""
    st, pts = status_pts(gols_pro, gols_sofridos)
    for nome, gols, contra in players:
        ws.append([
            dt, time_name, nome,
            gols if gols else None,
            contra if contra else None,
            gols_pro, gols_sofridos,
            base_for(nome), st, pts
        ])

# =====================================================
# JOGO 08/01/2026 — Branco 4 x 5 Preto
# =====================================================
d = datetime(2026, 1, 8)
add_match(d, "Branco", [
    ("Dudu", 0, 0), ("Fil", 2, 0), ("Dico", 0, 1),
    ("Ed", 0, 0), ("Guto", 1, 0), ("Natal", 1, 0),
    ("Gualb", 0, 0), ("Azeita", 0, 0),
], 4, 5)

add_match(d, "Preto", [
    ("Rodrigo", 0, 0), ("Vitor", 0, 0), ("Tadeu", 1, 0),
    ("Thiagão", 1, 0), ("Hugo", 1, 0), ("Gustavo", 0, 0),
    ("Marcelinho", 0, 0), ("Danilo", 1, 0),
], 5, 4)

# =====================================================
# JOGO 15/01/2026 — Preto 2 x 6 Branco
# =====================================================
d = datetime(2026, 1, 15)
add_match(d, "Preto", [
    ("Fil", 0, 0), ("Ed", 0, 0), ("JP", 0, 0),
    ("Hugo", 1, 0), ("Jorge", 1, 0), ("Gualb", 0, 0),
    ("Victor R", 0, 0),
], 2, 6)

add_match(d, "Branco", [
    ("André", 1, 0), ("Dico", 2, 0), ("Tadeu", 0, 0),
    ("Natal", 0, 0), ("Gustavo", 3, 0), ("Marcelinho", 0, 0),
    ("Azeita", 0, 0),
], 6, 2)

# =====================================================
# JOGO 22/01/2026 — Preto 8 x 3 Branco
# =====================================================
d = datetime(2026, 1, 22)
add_match(d, "Preto", [
    ("Bill", 0, 0), ("Dico", 0, 0), ("JP", 2, 0),
    ("Fil", 3, 0), ("Hugo", 0, 0), ("Danilo", 1, 0),
    ("Gustavo", 2, 0),
], 8, 3)

add_match(d, "Branco", [
    ("Vitor", 0, 0), ("Ed", 0, 0), ("Tadeu", 0, 0),
    ("Natal", 0, 0), ("Gualb", 0, 0), ("Augusto", 1, 0),
    ("Azeita", 2, 0),
], 3, 8)

# =====================================================
# JOGO 29/01/2026 — Branco 7 x 5 Preto
# =====================================================
d = datetime(2026, 1, 29)
add_match(d, "Branco", [
    ("Fil", 2, 0), ("Dico", 1, 0), ("JP", 0, 0),
    ("Hugo", 2, 0), ("Danilo", 1, 0), ("Gualb", 1, 0),
    ("Azeita", 0, 0),
], 7, 5)

add_match(d, "Preto", [
    ("Vitor", 1, 0), ("Ed", 0, 0), ("Gian", 1, 0),
    ("André", 0, 0), ("Natal", 1, 0), ("Gustavo", 1, 0),
    ("Victor R", 1, 0),
], 5, 7)

# =====================================================
# JOGO 05/02/2026 — Preto 6 x 5 Branco
# =====================================================
d = datetime(2026, 2, 5)
add_match(d, "Preto", [
    ("Vitor", 1, 0), ("Fil", 2, 0), ("Ed", 0, 0),
    ("Guto", 0, 0), ("Tadeu", 1, 0), ("Danilo", 1, 0),
    ("Cadinho", 1, 0),
], 6, 5)

add_match(d, "Branco", [
    ("Bill", 0, 0), ("Dico", 0, 0), ("Thiagão", 0, 0),
    ("JP", 0, 0), ("Natal", 1, 0), ("Hugo", 2, 0),
    ("Gualb", 2, 0),
], 5, 6)

# =====================================================
# JOGO 12/02/2026 (Jogo 1) — Preto 6 x 6 Branco
# =====================================================
d = datetime(2026, 2, 12)
add_match(d, "Preto", [
    ("Kevin", 0, 0), ("André", 0, 0), ("Ed", 0, 0),
    ("Dico", 1, 0), ("Gualb", 0, 0), ("Danilo", 3, 0),
    ("Natal", 1, 0), ("Victor R", 1, 0),
], 6, 6)

add_match(d, "Branco", [
    ("Gilson", 0, 0), ("Vitor", 2, 0), ("Wilner", 0, 0),
    ("Luiz Guilherme", 1, 0), ("Hugo", 1, 0), ("Marcelinho", 0, 0),
    ("JP", 0, 0), ("Fil", 2, 0),
], 6, 6)

# =====================================================
# JOGO 12/02/2026 (Jogo 2) — Preto 6 x 2 Branco
# =====================================================
d2 = datetime(2026, 2, 12, 1, 0)
add_match(d2, "Preto", [
    ("Bill", 0, 0), ("Marcelinho", 1, 0), ("Gian", 0, 0),
    ("Poeys", 1, 0), ("Danilo", 0, 0), ("Hugo", 2, 0),
    ("Fil", 2, 0),
], 6, 2)

add_match(d2, "Branco", [
    ("Ramon", 0, 0), ("Dico", 0, 0), ("Vitor G", 0, 0),
    ("Dude", 0, 0), ("Gustavo", 0, 0), ("Guto", 1, 0),
    ("Gualb", 1, 0),
], 2, 6)

# =====================================================
# JOGO 19/02/2026 — Preto 4 x 7 Branco
# =====================================================
d = datetime(2026, 2, 19)
add_match(d, "Preto", [
    ("André", 0, 0), ("Vitor G", 0, 0), ("Thiagão", 0, 0),
    ("Cadinho", 1, 0), ("Guto", 1, 0), ("JP", 0, 0),
    ("Gustavo", 2, 0),
], 4, 7)

add_match(d, "Branco", [
    ("Vitor", 0, 0), ("Dico", 0, 0), ("Ed", 0, 0),
    ("Natal", 3, 0), ("Danilo", 2, 0), ("Marcelinho", 0, 0),
    ("Fil", 2, 0),
], 7, 4)

# =====================================================
# JOGO 26/02/2026 — Preto 5 x 4 Branco
# =====================================================
d = datetime(2026, 2, 26)
add_match(d, "Preto", [
    ("Bill", 1, 0), ("Joel", 0, 0), ("Vitor G", 0, 0),
    ("Fil", 3, 0), ("Danilo", 0, 0), ("Natal", 0, 0),
    ("Victor R", 1, 0),
], 5, 4)

add_match(d, "Branco", [
    ("JP", 0, 0), ("Gian", 1, 0), ("Ed", 0, 0),
    ("Hugo", 1, 0), ("Marcelinho", 0, 0), ("Gustavo", 1, 0),
    ("Gualb", 1, 0),
], 4, 5)

# =====================================================
# JOGO 05/03/2026 — Preto 6 x 5 Branco
# =====================================================
d = datetime(2026, 3, 5)
add_match(d, "Preto", [
    ("Bill", 0, 0), ("Gian", 0, 0), ("Dico", 0, 0),
    ("Danilo", 4, 0), ("Gustavo", 0, 0), ("Hugo", 0, 0),
    ("Victor R", 2, 0),
], 6, 5)

add_match(d, "Branco", [
    ("Vitor", 0, 0), ("Ed", 0, 0), ("Tadeu", 0, 0),
    ("JP", 1, 0), ("Natal", 1, 0), ("Gualb", 0, 0),
    ("Fil", 3, 0),
], 5, 6)

# Salvar
wb.save(FILE)
print(f"Planilha reconstruída: {ws.max_row - 1} linhas de dados")

# Verificar contagem por jogo
from collections import Counter
dates = []
for row in ws.iter_rows(min_row=2, values_only=True):
    if row[0]:
        dates.append(row[0].strftime("%Y-%m-%d %H:%M"))
c = Counter(dates)
for dt, n in sorted(c.items()):
    print(f"  {dt}: {n} jogadores")

# Copiar para original
try:
    shutil.copy2(FILE, ORIGINAL)
    print("Arquivo original atualizado!")
except PermissionError:
    print("AVISO: Arquivo original aberto no Excel. Feche e copie manualmente.")
