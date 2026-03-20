"""
Dashboard Futebol 6x6 — Streamlit Web App
Substitui a versão HTML estática por uma aplicação web interativa.
"""

import streamlit as st
import openpyxl
import plotly.graph_objects as go
import pandas as pd
from collections import defaultdict
from pathlib import Path

# === Configuração da Página ===
st.set_page_config(
    page_title="Dashboard Futebol 6x6",
    page_icon="⚽",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# === CSS customizado ===
st.markdown("""
<style>
    .main .block-container { padding-top: 1rem; }
    h1.titulo-dashboard {
        text-align: center;
        font-size: 2.2rem;
        background: linear-gradient(90deg, #00e676, #00b0ff);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin-bottom: 0;
    }
    .subtitulo {
        text-align: center;
        color: #90a4ae;
        font-size: 0.95rem;
        margin-bottom: 1.5rem;
    }
    .match-card {
        background: rgba(0,0,0,0.25);
        border-radius: 10px;
        padding: 16px;
        margin-bottom: 12px;
        border: 1px solid #263238;
    }
    .match-score {
        font-size: 1.8rem;
        font-weight: 700;
        text-align: center;
    }
    .team-name { font-weight: 700; font-size: 1rem; margin-bottom: 4px; }
    .scorer { color: #90a4ae; font-size: 0.85rem; }
    .scorer span { color: #00e676; }
    .badge-win { background: rgba(0,230,118,0.15); color: #00e676; padding: 3px 10px; border-radius: 12px; font-size: 0.8rem; font-weight: 600; }
    .badge-loss { background: rgba(255,82,82,0.15); color: #ff5252; padding: 3px 10px; border-radius: 12px; font-size: 0.8rem; font-weight: 600; }
    .badge-draw { background: rgba(255,193,7,0.15); color: #ffc107; padding: 3px 10px; border-radius: 12px; font-size: 0.8rem; font-weight: 600; }
    .team-card {
        background: rgba(0,0,0,0.2);
        border-radius: 12px;
        padding: 20px;
        border: 1px solid #263238;
    }
    .team-card h3 { margin-top: 0; }
    .player-row {
        display: flex;
        justify-content: space-between;
        padding: 6px 0;
        border-bottom: 1px solid #263238;
        font-size: 0.9rem;
    }
    .player-row:last-child { border-bottom: none; }
    .team-total {
        margin-top: 12px;
        padding-top: 10px;
        border-top: 2px solid #00e676;
        display: flex;
        justify-content: space-between;
        font-weight: 700;
    }
    .kpi-box {
        background: rgba(0,0,0,0.2);
        border-radius: 10px;
        padding: 14px;
        text-align: center;
        border: 1px solid #263238;
    }
    .kpi-box .val { font-size: 1.5rem; font-weight: 700; color: #00e676; }
    .kpi-box .lbl { color: #90a4ae; font-size: 0.75rem; text-transform: uppercase; letter-spacing: 1px; margin-top: 4px; }

    /* Wrapper para tabela scrollável no mobile */
    .table-scroll-wrapper {
        overflow-x: auto;
        -webkit-overflow-scrolling: touch;
        width: 100%;
    }
    .table-scroll-wrapper table {
        min-width: 700px;
    }

    /* Match card layout responsivo */
    .match-grid {
        display: grid;
        grid-template-columns: 1fr auto 1fr;
        gap: 16px;
        align-items: center;
    }

    /* ====== MOBILE ====== */
    @media (max-width: 768px) {
        .main .block-container { padding: 0.5rem 0.5rem; }
        h1.titulo-dashboard { font-size: 1.4rem; }
        .subtitulo { font-size: 0.8rem; margin-bottom: 0.8rem; }

        /* Tabs — texto menor */
        button[data-baseweb="tab"] { font-size: 0.7rem !important; padding: 6px 8px !important; }

        /* KPIs — empilhar em grid 2x3 */
        [data-testid="stHorizontalBlock"] {
            flex-wrap: wrap !important;
        }
        [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
            min-width: 45% !important;
            flex: 0 0 45% !important;
        }

        /* Tabela ranking — fonte menor */
        .table-scroll-wrapper table { font-size: 0.75rem; min-width: 600px; }
        .table-scroll-wrapper th, .table-scroll-wrapper td { padding: 6px 3px !important; }
        .table-scroll-wrapper .aprov-badge { padding: 2px 6px !important; font-size: 0.7rem !important; }
        .table-scroll-wrapper .rank-num { font-size: 0.9rem !important; margin-right: 6px !important; }

        /* Match cards — empilhar verticalmente */
        .match-grid {
            grid-template-columns: 1fr !important;
            gap: 8px !important;
            text-align: center !important;
        }
        .match-grid > div:last-child { text-align: center !important; }
        .match-score { font-size: 1.4rem; }
        .match-card { padding: 12px; }
        .team-name { font-size: 0.9rem; }
        .scorer { font-size: 0.75rem; }

        /* Team cards — full width */
        .team-card { padding: 12px; }
        .player-row { font-size: 0.8rem; }

        /* KPI boxes */
        .kpi-box { padding: 10px; }
        .kpi-box .val { font-size: 1.2rem; }
        .kpi-box .lbl { font-size: 0.65rem; }

        /* Grupo partidas juntos */
        .grupo-partida-row {
            flex-direction: column !important;
            align-items: flex-start !important;
            gap: 4px !important;
        }
    }
</style>
""", unsafe_allow_html=True)

# === Posições conhecidas (para Team Builder) ===
POSICOES = {
    'Dudu': ('Goleiro','Goleiro'), 'Fil': ('Atacante','Zagueiro'), 'Dico': ('Lateral','Zagueiro'),
    'Ed': ('Lateral','Lateral'), 'Guto': ('Meia','Atacante'), 'Natal': ('Meia','Zagueiro'),
    'Gualb': ('Meia','Atacante'), 'Azeita': ('Atacante','Atacante'), 'Rodrigo': ('Goleiro','Goleiro'),
    'Vitor': ('Zagueiro','Lateral'), 'Tadeu': ('Lateral','Meia'), 'Thiagão': ('Lateral','Zagueiro'),
    'Hugo': ('Meia','Zagueiro'), 'Gustavo': ('Meia','Atacante'), 'Marcelinho': ('Meia','Zagueiro'),
    'Danilo': ('Atacante','Meia'), 'JP': ('Meia','Zagueiro'), 'Jorge': ('Meia','Lateral'),
    'Victor R': ('Atacante','Lateral'), 'André': ('Zagueiro','Meia'), 'Bill': ('Zagueiro','Zagueiro'),
    'Augusto': ('Meia','Lateral'), 'Gian': ('Lateral','Lateral'), 'Cadinho': ('Meia','Atacante'),
    'Kevin': ('Goleiro','Goleiro'), 'Gilson': ('Goleiro','Goleiro'), 'Wilner': ('Lateral','Zagueiro'),
    'Luiz Guilherme': ('Lateral','Zagueiro'), 'Poeys': ('Meia','Lateral'), 'Ramon': ('Zagueiro','Zagueiro'),
    'Vitor G': ('Lateral','Zagueiro'), 'Dude': ('Meia','Atacante'), 'Joel': ('Lateral','Lateral'),
}

EXCEL_PATH = Path(__file__).parent / "dados_fut_copia.xlsx"


# === Carregamento de dados ===
@st.cache_data
def load_data(_mtime=None):
    """_mtime é usado apenas para invalidar o cache quando o arquivo muda."""
    wb = openpyxl.load_workbook(str(EXCEL_PATH), data_only=True)
    ws = wb["Planilha1"]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            continue
        rows.append({
            "data": row[0].strftime("%Y-%m-%d") if row[0] else "",
            "time": row[1] or "",
            "jogador": (row[2] or "").strip(),
            "gols": row[3] or 0,
            "contra": row[4] or 0,
            "golsPro": row[5] or 0,
            "golsSofridos": row[6] or 0,
            "base": row[7] or "",
            "status": row[8] or "",
            "pontos": row[9] or 0,
        })
    return rows


def compute_stats(data):
    datas = sorted(set(r["data"] for r in data))

    jogadores = defaultdict(lambda: {
        "gols": 0, "contra": 0, "jogos": 0, "vitorias": 0, "derrotas": 0,
        "empates": 0, "pontos": 0, "golsPro": 0, "golsSofridos": 0,
        "historico": [],
    })

    for r in data:
        j = jogadores[r["jogador"]]
        j["gols"] += r["gols"]
        j["contra"] += r["contra"]
        j["jogos"] += 1
        j["pontos"] += r["pontos"]
        j["golsPro"] += r["golsPro"]
        j["golsSofridos"] += r["golsSofridos"]
        status = r["status"].lower()
        if "vitoria" in status or "vitória" in status:
            j["vitorias"] += 1
            j["historico"].append("V")
        elif "derrota" in status:
            j["derrotas"] += 1
            j["historico"].append("D")
        else:
            j["empates"] += 1
            j["historico"].append("E")

    jogadores_list = []
    for nome, s in jogadores.items():
        saldo = s["golsPro"] - s["golsSofridos"]
        jogadores_list.append({
            "nome": nome,
            "gols": s["gols"],
            "contra": s["contra"],
            "jogos": s["jogos"],
            "vitorias": s["vitorias"],
            "derrotas": s["derrotas"],
            "empates": s["empates"],
            "pontos": s["pontos"],
            "golsPro": s["golsPro"],
            "golsSofridos": s["golsSofridos"],
            "saldo": saldo,
            "aproveitamento": round(s["vitorias"] / s["jogos"] * 100, 1) if s["jogos"] else 0,
            "mediagols": round(s["gols"] / s["jogos"], 2) if s["jogos"] else 0,
            "ultimos5": s["historico"][-5:],
        })

    jogadores_list.sort(key=lambda x: (-x["pontos"], -x["gols"]))

    # Total de partidas = máximo de jogos de qualquer jogador
    total_partidas = max((j["jogos"] for j in jogadores_list), default=0)

    partidas = []
    for dt in datas:
        rows_dt = [r for r in data if r["data"] == dt]
        times = defaultdict(lambda: {"gols": 0, "sofridos": 0, "jogadores": []})
        for r in rows_dt:
            t = times[r["time"]]
            t["gols"] = r["golsPro"]
            t["sofridos"] = r["golsSofridos"]
            t["jogadores"].append({"nome": r["jogador"], "gols": r["gols"]})
        partidas.append({"data": dt, "times": dict(times)})

    total_gols = sum(r["gols"] for r in data)

    return {
        "total_partidas": total_partidas,
        "total_jogadores": len(jogadores),
        "total_gols": total_gols,
        "total_gols_contra": sum(r["contra"] for r in data),
        "jogadores": jogadores_list,
        "partidas": partidas,
        "datas": datas,
    }


def player_rating(j):
    if j["jogos"] == 0:
        return 0
    pts_por_jogo = j["pontos"] / j["jogos"]
    gols_por_jogo = j["gols"] / j["jogos"]
    win_rate = j["aproveitamento"] / 100
    return pts_por_jogo * 0.40 + gols_por_jogo * 0.35 + win_rate * 0.25


# === Carregar dados ===
raw_data = load_data(_mtime=EXCEL_PATH.stat().st_mtime)
stats = compute_stats(raw_data)

# === Título ===
st.markdown('<h1 class="titulo-dashboard">⚽ Dashboard Futebol 6x6</h1>', unsafe_allow_html=True)
ultima_data = stats['datas'][-1] if stats['datas'] else 'N/A'
st.markdown(f'<p class="subtitulo">Estatísticas das partidas • Atualizado com dados até {ultima_data}</p>', unsafe_allow_html=True)

# === KPIs ===
kpi_cols = st.columns(5)
media_gols = round(stats['total_gols'] / stats['total_partidas'], 1) if stats['total_partidas'] else 0
kpis = [
    ("⚽ Partidas", stats['total_partidas']),
    ("👥 Jogadores", stats['total_jogadores']),
    ("🥅 Gols Marcados", stats['total_gols']),
    ("🔴 Gols Contra", stats['total_gols_contra']),
    ("📊 Média Gols/Partida", media_gols),
]
for col, (label, value) in zip(kpi_cols, kpis):
    col.metric(label, value)

st.divider()

# === Abas ===
tab_ranking, tab_stats, tab_partidas, tab_grupo, tab_times = st.tabs([
    "📊 Tabela",
    "📈 Estatísticas",
    "📅 Partidas",
    "🤝 Grupo",
    "⚖️ Times",
])


def aprov_color(pct):
    """Retorna cor CSS em gradiente: verde (>=55), amarelo (40-55), vermelho (<40)."""
    if pct >= 55:
        # verde puro a 100%, um pouco menos intenso a 55%
        intensity = 0.6 + 0.4 * ((pct - 55) / 45)  # 0.6..1.0
        return f"rgba(0,230,118,{intensity:.2f})"
    elif pct >= 40:
        # amarelo
        intensity = 0.5 + 0.5 * ((pct - 40) / 15)  # 0.5..1.0
        return f"rgba(255,193,7,{intensity:.2f})"
    else:
        # vermelho — mais forte perto de 0
        intensity = 0.4 + 0.6 * ((40 - pct) / 40)  # 0.4..1.0
        return f"rgba(255,82,82,{intensity:.2f})"


def render_dots(ultimos5):
    """Gera HTML de bolinhas coloridas para os últimos jogos."""
    colors = {"V": "#00e676", "D": "#ff5252", "E": "#9e9e9e"}
    dots = ""
    for r in ultimos5:
        c = colors.get(r, "#9e9e9e")
        dots += f'<span style="display:inline-block;width:12px;height:12px;border-radius:50%;background:{c};margin:0 2px"></span>'
    return dots


# =============================================
# TAB 1: Tabela (Ranking)
# =============================================
with tab_ranking:
    st.subheader("🏆 TABELA")

    # Construir tabela HTML completa (scrollável no mobile)
    header = """<div class="table-scroll-wrapper"><table style="width:100%;border-collapse:collapse;font-size:0.9rem">
    <thead><tr style="border-bottom:2px solid #263238">
        <th style="text-align:left;padding:10px 8px;color:#90a4ae;font-size:0.75rem;text-transform:uppercase">CLASSIFICAÇÃO</th>
        <th style="text-align:center;padding:10px 4px;color:#90a4ae;font-size:0.75rem">P</th>
        <th style="text-align:center;padding:10px 4px;color:#90a4ae;font-size:0.75rem">J</th>
        <th style="text-align:center;padding:10px 4px;color:#90a4ae;font-size:0.75rem">V</th>
        <th style="text-align:center;padding:10px 4px;color:#90a4ae;font-size:0.75rem">E</th>
        <th style="text-align:center;padding:10px 4px;color:#90a4ae;font-size:0.75rem">D</th>
        <th style="text-align:center;padding:10px 4px;color:#90a4ae;font-size:0.75rem">GP</th>
        <th style="text-align:center;padding:10px 4px;color:#90a4ae;font-size:0.75rem">GC</th>
        <th style="text-align:center;padding:10px 4px;color:#90a4ae;font-size:0.75rem">SG</th>
        <th style="text-align:center;padding:10px 4px;color:#90a4ae;font-size:0.75rem">%</th>
        <th style="text-align:center;padding:10px 4px;color:#90a4ae;font-size:0.75rem">ÚLT. JOGOS</th>
    </tr></thead><tbody>\n"""

    rows_html = ""
    for i, j in enumerate(stats["jogadores"], 1):
        pct = j["aproveitamento"]
        cor_aprov = aprov_color(pct)
        dots = render_dots(j["ultimos5"])
        sg = j["saldo"]
        sg_color = "#00e676" if sg > 0 else ("#ff5252" if sg < 0 else "#e0e0e0")
        sg_text = f"+{sg}" if sg > 0 else str(sg)

        rows_html += f"""<tr style="border-bottom:1px solid #263238">
            <td style="padding:10px 8px;white-space:nowrap"><span class="rank-num" style="color:#00e676;font-weight:700;font-size:1.1rem;margin-right:10px">{i}</span> {j['nome']}</td>
            <td style="text-align:center;padding:10px 4px;font-weight:700">{j['pontos']}</td>
            <td style="text-align:center;padding:10px 4px">{j['jogos']}</td>
            <td style="text-align:center;padding:10px 4px;color:#00e676">{j['vitorias']}</td>
            <td style="text-align:center;padding:10px 4px;color:#ffc107">{j['empates']}</td>
            <td style="text-align:center;padding:10px 4px;color:#ff5252">{j['derrotas']}</td>
            <td style="text-align:center;padding:10px 4px">{j['golsPro']}</td>
            <td style="text-align:center;padding:10px 4px">{j['golsSofridos']}</td>
            <td style="text-align:center;padding:10px 4px;color:{sg_color}">{sg_text}</td>
            <td style="text-align:center;padding:10px 4px"><span class="aprov-badge" style="background:{cor_aprov};padding:3px 10px;border-radius:10px;font-weight:600;font-size:0.85rem">{pct}%</span></td>
            <td style="text-align:center;padding:10px 4px">{dots}</td>
        </tr>\n"""

    table_html = header + rows_html + "</tbody></table></div>"
    st.markdown(table_html, unsafe_allow_html=True)

    # V/D/E Pie + Artilheiros Visual
    st.divider()
    col_pie, col_bars = st.columns(2)

    with col_pie:
        st.subheader("📊 Distribuição V/D/E")
        total_v = sum(j["vitorias"] for j in stats["jogadores"])
        total_d = sum(j["derrotas"] for j in stats["jogadores"])
        total_e = sum(j["empates"] for j in stats["jogadores"])
        fig_vde = go.Figure(go.Pie(
            labels=["Vitórias", "Derrotas", "Empates"],
            values=[total_v, total_d, total_e],
            marker_colors=["#00e676", "#ff5252", "#ffc107"],
            hole=0.4,
            textinfo="label+percent",
            textfont_size=13,
        ))
        fig_vde.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            font_color="#90a4ae",
            margin=dict(l=20, r=20, t=20, b=20),
            height=350,
            legend=dict(font_color="#90a4ae"),
            dragmode=False,
        )
        st.plotly_chart(fig_vde, use_container_width=True, config={"scrollZoom": False, "displayModeBar": False})

    with col_bars:
        st.subheader("🏅 Artilheiros")
        all_artilheiros = sorted(
            [j for j in stats["jogadores"] if j["gols"] > 0],
            key=lambda x: -x["gols"]
        )
        fig_hbar = go.Figure(go.Bar(
            y=[j["nome"] for j in reversed(all_artilheiros)],
            x=[j["gols"] for j in reversed(all_artilheiros)],
            orientation='h',
            marker_color="rgba(0,230,118,0.7)",
            text=[j["gols"] for j in reversed(all_artilheiros)],
            textposition="auto",
        ))
        fig_hbar.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            font_color="#90a4ae",
            xaxis=dict(gridcolor="rgba(255,255,255,0.05)", fixedrange=True),
            yaxis=dict(fixedrange=True),
            margin=dict(l=20, r=20, t=10, b=20),
            height=max(300, len(all_artilheiros) * 30),
            dragmode=False,
        )
        st.plotly_chart(fig_hbar, use_container_width=True, config={"scrollZoom": False, "displayModeBar": False})


# =============================================
# TAB 2: Estatísticas Individuais
# =============================================
with tab_stats:
    st.subheader("📋 Estatísticas Individuais Detalhadas")

    df_full = pd.DataFrame(stats["jogadores"])
    df_full.index = range(1, len(df_full) + 1)
    df_full.index.name = "#"

    # Add status column
    def status_badge(row):
        if row["vitorias"] > row["derrotas"]:
            return "✅ Positivo"
        elif row["vitorias"] < row["derrotas"]:
            return "❌ Negativo"
        return "➖ Neutro"

    df_full["status"] = df_full.apply(status_badge, axis=1)

    df_show = df_full[["nome", "jogos", "gols", "contra", "mediagols", "vitorias", "derrotas", "empates", "pontos", "aproveitamento", "status"]].copy()
    df_show.columns = ["Jogador", "Jogos", "Gols", "Contra", "Média Gols", "V", "D", "E", "Pontos", "Aprov. %", "Status"]

    st.dataframe(
        df_show,
        use_container_width=True,
        height=600,
        column_config={
            "Aprov. %": st.column_config.ProgressColumn(
                "Aprov. %",
                min_value=0,
                max_value=100,
                format="%.1f%%",
            ),
        },
    )

    # Gráfico de evolução de pontos por jogador
    st.divider()
    st.subheader("📈 Comparar Jogadores")
    all_names = sorted(set(r["jogador"] for r in raw_data))
    selected_players = st.multiselect(
        "Selecione jogadores para comparar:",
        all_names,
        default=all_names[:3] if len(all_names) >= 3 else all_names,
        key="compare_players",
    )

    if selected_players:
        # Build cumulative points per player over time
        datas_sorted = sorted(set(r["data"] for r in raw_data))
        fig_evo = go.Figure()
        colors = ["#00e676", "#00b0ff", "#ff6d00", "#ab47bc", "#ffc107", "#ff5252",
                  "#26c6da", "#ec407a", "#66bb6a", "#42a5f5"]

        for idx, player in enumerate(selected_players):
            cum_pts = []
            total = 0
            for dt in datas_sorted:
                rows_dt = [r for r in raw_data if r["data"] == dt and r["jogador"] == player]
                for r in rows_dt:
                    total += r["pontos"]
                cum_pts.append(total)

            fig_evo.add_trace(go.Scatter(
                x=datas_sorted,
                y=cum_pts,
                mode='lines+markers',
                name=player,
                line=dict(color=colors[idx % len(colors)], width=2),
                marker=dict(size=6),
            ))

        fig_evo.update_layout(
            title="Evolução de Pontos Acumulados",
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            font_color="#90a4ae",
            xaxis=dict(gridcolor="rgba(255,255,255,0.05)", title="Data", fixedrange=True),
            yaxis=dict(gridcolor="rgba(255,255,255,0.05)", title="Pontos Acumulados", fixedrange=True),
            margin=dict(l=40, r=20, t=40, b=40),
            height=400,
            legend=dict(font_color="#e0e0e0"),
            dragmode=False,
        )
        st.plotly_chart(fig_evo, use_container_width=True, config={"scrollZoom": False, "displayModeBar": False})


# =============================================
# TAB 3: Partidas
# =============================================
with tab_partidas:
    st.subheader("📅 Resumo das Partidas")

    for p in reversed(stats["partidas"]):
        times = list(p["times"].items())
        if len(times) == 2:
            t1_name, t1 = times[0]
            t2_name, t2 = times[1]
            scorers1 = ", ".join(
                f"{j['nome']} ({j['gols']})" for j in t1["jogadores"] if j["gols"] > 0
            ) or "Sem gols"
            scorers2 = ", ".join(
                f"{j['nome']} ({j['gols']})" for j in t2["jogadores"] if j["gols"] > 0
            ) or "Sem gols"

            st.markdown(f"""
            <div class="match-card">
                <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px">
                    <span style="color:#90a4ae; font-size:0.85rem">📅 {p['data']}</span>
                </div>
                <div class="match-grid">
                    <div>
                        <div class="team-name">Time {t1_name}</div>
                        <div class="scorer">⚽ {scorers1}</div>
                    </div>
                    <div class="match-score">{t1['gols']} <span style="color:#90a4ae; font-size:0.9rem">x</span> {t2['gols']}</div>
                    <div style="text-align:right">
                        <div class="team-name">Time {t2_name}</div>
                        <div class="scorer">⚽ {scorers2}</div>
                    </div>
                </div>
            </div>
            """, unsafe_allow_html=True)


# =============================================
# TAB 4: Grupo de Jogadores
# =============================================
with tab_grupo:
    st.subheader("🤝 Grupo de Jogadores")
    st.caption("Selecione de 2 a 6 jogadores para ver as estatísticas de quando jogaram juntos no mesmo time.")

    all_names = sorted(set(r["jogador"] for r in raw_data))
    grupo_selecionado = st.multiselect(
        "Jogadores do grupo:",
        all_names,
        max_selections=6,
        key="grupo_jogadores",
    )

    if len(grupo_selecionado) >= 2:
        # Encontrar partidas em que TODOS jogaram juntos no mesmo time
        datas = sorted(set(r["data"] for r in raw_data))
        together = []

        for dt in datas:
            rows_dt = [r for r in raw_data if r["data"] == dt]
            player_rows = []
            for p in grupo_selecionado:
                pr = next((r for r in rows_dt if r["jogador"] == p), None)
                player_rows.append(pr)

            if all(pr is not None for pr in player_rows):
                teams = set(pr["time"] for pr in player_rows)
                if len(teams) == 1:
                    together.append({
                        "data": dt,
                        "time": player_rows[0]["time"],
                        "players": player_rows,
                        "golsPro": player_rows[0]["golsPro"],
                        "golsSofridos": player_rows[0]["golsSofridos"],
                        "status": player_rows[0]["status"],
                    })

        if not together:
            st.warning("Esses jogadores nunca jogaram todos juntos no mesmo time.")
        else:
            total_jogos = len(together)
            vitorias = sum(1 for m in together if "vitoria" in m["status"].lower() or "vitória" in m["status"].lower())
            derrotas = sum(1 for m in together if "derrota" in m["status"].lower())
            empates = total_jogos - vitorias - derrotas
            aproveitamento = round(vitorias / total_jogos * 100, 1) if total_jogos else 0
            gols_pro_total = sum(m["golsPro"] for m in together)
            gols_sofridos_total = sum(m["golsSofridos"] for m in together)
            saldo = gols_pro_total - gols_sofridos_total

            # KPIs do grupo
            g_cols1 = st.columns(4)
            g_cols1[0].metric("Jogos Juntos", total_jogos)
            g_cols1[1].metric("Vitórias", vitorias)
            g_cols1[2].metric("Derrotas", derrotas)
            g_cols1[3].metric("Empates", empates)
            g_cols2 = st.columns(3)
            g_cols2[0].metric("Aproveitamento", f"{aproveitamento}%")
            gols_grupo = sum(
                sum(pr["gols"] for pr in m["players"])
                for m in together
            )
            g_cols2[1].metric("Gols do Grupo", gols_grupo)
            saldo_prefix = "+" if saldo >= 0 else ""
            g_cols2[2].metric("Saldo de Gols", f"{saldo_prefix}{saldo}")

            st.divider()

            # Stats por jogador no grupo
            st.markdown("#### Desempenho Individual no Grupo")
            p_cols = st.columns(min(len(grupo_selecionado), 3))
            for idx, nome in enumerate(grupo_selecionado):
                with p_cols[idx % min(len(grupo_selecionado), 3)]:
                    gols_j = sum(
                        next((pr["gols"] for pr in m["players"] if pr["jogador"] == nome), 0)
                        for m in together
                    )
                    pontos_j = sum(
                        next((pr["pontos"] for pr in m["players"] if pr["jogador"] == nome), 0)
                        for m in together
                    )
                    media_j = round(gols_j / total_jogos, 2) if total_jogos else 0
                    st.markdown(f"""
                    <div class="kpi-box">
                        <div style="color:#00b0ff; font-weight:700; margin-bottom:8px">{nome}</div>
                        <div class="val">{gols_j}</div><div class="lbl">Gols juntos</div>
                        <div style="margin-top:6px"><span style="color:#e0e0e0">{media_j}</span> <span class="lbl">média/jogo</span></div>
                        <div style="margin-top:4px"><span style="color:#e0e0e0">{pontos_j}</span> <span class="lbl">pontos</span></div>
                    </div>
                    """, unsafe_allow_html=True)

            # Gráfico do grupo
            st.divider()
            labels_chart = grupo_selecionado + ["Grupo"]
            gols_data = []
            media_data = []
            for nome in grupo_selecionado:
                gols_j = sum(
                    next((pr["gols"] for pr in m["players"] if pr["jogador"] == nome), 0)
                    for m in together
                )
                gols_data.append(gols_j)
                media_data.append(round(gols_j / total_jogos, 2) if total_jogos else 0)
            gols_data.append(gols_grupo)
            media_data.append(round(gols_grupo / total_jogos, 2) if total_jogos else 0)

            bar_colors = ["rgba(0,230,118,0.6)", "rgba(0,176,255,0.6)", "rgba(255,109,0,0.6)",
                         "rgba(171,71,188,0.6)", "rgba(255,193,7,0.6)", "rgba(255,82,82,0.6)",
                         "rgba(255,255,255,0.3)"]

            fig_grupo = go.Figure()
            fig_grupo.add_trace(go.Bar(
                name="Gols", x=labels_chart, y=gols_data,
                marker_color=bar_colors[:len(labels_chart)],
            ))
            fig_grupo.add_trace(go.Bar(
                name="Média/Jogo", x=labels_chart, y=media_data,
                marker_color=[c.replace("0.6", "0.25") for c in bar_colors[:len(labels_chart)]],
            ))
            fig_grupo.update_layout(
                barmode='group',
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                font_color="#90a4ae",
                xaxis=dict(fixedrange=True),
                yaxis=dict(gridcolor="rgba(255,255,255,0.05)", fixedrange=True),
                margin=dict(l=20, r=20, t=20, b=40),
                height=300,
                legend=dict(font_color="#e0e0e0"),
                dragmode=False,
            )
            st.plotly_chart(fig_grupo, use_container_width=True, config={"scrollZoom": False, "displayModeBar": False})

            # Partidas juntos
            st.markdown("#### 📅 Partidas Juntos")
            for m in together:
                is_win = "vitoria" in m["status"].lower() or "vitória" in m["status"].lower()
                is_loss = "derrota" in m["status"].lower()
                badge_class = "badge-win" if is_win else ("badge-loss" if is_loss else "badge-draw")
                gols_info = " • ".join(f"{pr['jogador']}: {pr['gols']}" for pr in m["players"])
                st.markdown(f"""
                <div class="grupo-partida-row" style="display:flex; justify-content:space-between; align-items:center; padding:10px 14px;
                     background:rgba(0,0,0,0.15); border-radius:8px; margin-bottom:6px; font-size:0.85rem;
                     border:1px solid #263238; flex-wrap:wrap; gap:8px">
                    <span>{m['data']}</span>
                    <span>Time {m['time']}</span>
                    <span style="font-weight:700">{m['golsPro']} x {m['golsSofridos']}</span>
                    <span style="color:#90a4ae">{gols_info}</span>
                    <span class="{badge_class}">{m['status']}</span>
                </div>
                """, unsafe_allow_html=True)

    elif len(grupo_selecionado) == 1:
        st.info("Selecione pelo menos 2 jogadores para analisar o grupo.")


# =============================================
# TAB 5: Montar Times
# =============================================
with tab_times:
    st.subheader("⚖️ Montar Times Equilibrados (6x6 + Reserva)")
    st.caption("Selecione 14 jogadores (6 titulares + 1 reserva por time). O algoritmo equilibra por rating e posição.")

    # Agrupar jogadores por posição
    all_jogadores = stats["jogadores"]
    pos_groups = defaultdict(list)
    for j in all_jogadores:
        pos1 = POSICOES.get(j["nome"], ("Linha", "Linha"))[0]
        pos_groups[pos1].append(j["nome"])

    pos_order = ["Goleiro", "Zagueiro", "Lateral", "Meia", "Atacante"]
    pos_icons = {"Goleiro": "🧤", "Zagueiro": "🛡️", "Lateral": "⏪", "Meia": "🎯", "Atacante": "⚽"}
    pos_ideal = {"Zagueiro": 1, "Lateral": 2, "Meia": 2, "Atacante": 1}

    # Inicializar estado de seleção
    if "tb_selected" not in st.session_state:
        st.session_state.tb_selected = set()
        for pos in pos_order:
            for name in pos_groups.get(pos, []):
                st.session_state.tb_selected.add(name)

    # Botões Selecionar/Desmarcar Todos
    btn_cols = st.columns([1, 1, 6])
    with btn_cols[0]:
        if st.button("✅ Selecionar Todos"):
            st.session_state.tb_selected = set()
            for pos in pos_order:
                for name in pos_groups.get(pos, []):
                    st.session_state.tb_selected.add(name)
                    st.session_state[f"tb_cb_{name}"] = True
            st.rerun()
    with btn_cols[1]:
        if st.button("❌ Desmarcar Todos"):
            st.session_state.tb_selected = set()
            for pos in pos_order:
                for name in pos_groups.get(pos, []):
                    st.session_state[f"tb_cb_{name}"] = False
            st.rerun()

    # Blocos de jogadores por posição (checkbox visual)
    st.markdown("**Selecione os jogadores:**")
    for pos in pos_order:
        players_in_pos = sorted(pos_groups.get(pos, []))
        if not players_in_pos:
            continue
        ideal_text = f" (ideal: {pos_ideal[pos]} por time)" if pos in pos_ideal else ""
        st.markdown(f"**{pos_icons.get(pos, '')} {pos}** {ideal_text}")

        max_cols = 3  # funciona melhor em mobile
        cols = st.columns(min(len(players_in_pos), max_cols))
        for idx, name in enumerate(players_in_pos):
            with cols[idx % min(len(players_in_pos), max_cols)]:
                checked = name in st.session_state.tb_selected
                if st.checkbox(name, value=checked, key=f"tb_cb_{name}"):
                    st.session_state.tb_selected.add(name)
                else:
                    st.session_state.tb_selected.discard(name)

    selected_for_teams = [n for pos in pos_order for n in sorted(pos_groups.get(pos, [])) if n in st.session_state.tb_selected]
    count = len(selected_for_teams)
    count_color = "#00e676" if count == 14 else "#ff5252"
    st.markdown(f'**Selecionados: <span style="color:{count_color};font-size:1.2rem">{count}</span> / 14**', unsafe_allow_html=True)

    if st.button("⚽ Montar Times", type="primary"):
        if len(selected_for_teams) < 2:
            st.error("Selecione pelo menos 2 jogadores.")
        elif len(selected_for_teams) % 2 != 0:
            st.error("Selecione um número par de jogadores para dividir em 2 times iguais.")
        else:
            if len(selected_for_teams) != 14:
                st.warning(f"⚠ Selecionados {len(selected_for_teams)} jogadores (ideal: 14 para 6+1 x 6+1).")

            # Build player objects
            players = []
            for name in selected_for_teams:
                j = next((j for j in all_jogadores if j["nome"] == name), None)
                if j:
                    players.append(j)

            # Balance algorithm
            gks = [p for p in players if POSICOES.get(p["nome"], ("Linha","Linha"))[0] == "Goleiro"]
            field = [p for p in players if POSICOES.get(p["nome"], ("Linha","Linha"))[0] != "Goleiro"]

            team_a = []
            team_b = []
            gks.sort(key=lambda p: player_rating(p), reverse=True)
            if len(gks) >= 2:
                team_a.append(gks[0])
                team_b.append(gks[1])
                field.extend(gks[2:])
            elif len(gks) == 1:
                team_a.append(gks[0])

            field.sort(key=lambda p: player_rating(p), reverse=True)
            team_size = len(players) // 2
            sum_a = sum(player_rating(p) for p in team_a)
            sum_b = sum(player_rating(p) for p in team_b)

            for p in field:
                can_a = len(team_a) < team_size
                can_b = len(team_b) < team_size
                if can_a and can_b:
                    if sum_a <= sum_b:
                        team_a.append(p)
                        sum_a += player_rating(p)
                    else:
                        team_b.append(p)
                        sum_b += player_rating(p)
                elif can_a:
                    team_a.append(p)
                    sum_a += player_rating(p)
                elif can_b:
                    team_b.append(p)
                    sum_b += player_rating(p)

            # Display teams
            diff = abs(sum_a - sum_b)
            max_r = max(sum_a, sum_b, 0.01)
            diff_pct = round(diff / max_r * 100, 1)

            if diff < 0.3:
                st.success(f"✅ Times muito equilibrados! Diferença de apenas {diff_pct}%")
            elif diff < 0.8:
                st.warning(f"⚠️ Times razoavelmente equilibrados. Diferença de {diff_pct}%")
            else:
                st.error(f"⚠️ Diferença considerável de {diff_pct}%. Tente ajustar os jogadores.")

            col_a, col_vs, col_b = st.columns([5, 1, 5])

            def render_team_streamlit(team, name, total_rating, col):
                with col:
                    st.markdown(f"### {name}")
                    titulares = team[:6]
                    reservas = team[6:]

                    # Count positions
                    pos_counts = defaultdict(int)
                    for p in titulares:
                        pos = POSICOES.get(p["nome"], ("Linha","Linha"))[0]
                        pos_counts[pos] += 1

                    rows_html = ""
                    for p in titulares:
                        r = round(player_rating(p), 2)
                        pos = POSICOES.get(p["nome"], ("Linha","Linha"))[0]
                        icon = "🧤 " if pos == "Goleiro" else ""
                        rows_html += f'<div class="player-row"><span>{icon}{p["nome"]} <span style="color:#90a4ae;font-size:0.75rem">{pos}</span></span><span style="color:#90a4ae">Rating: {r}</span></div>'

                    reserva_html = ""
                    if reservas:
                        reserva_html = '<div style="margin-top:10px;padding-top:8px;border-top:1px dashed #263238"><span style="color:#00b0ff;font-size:0.8rem;font-weight:600">RESERVA</span></div>'
                        for p in reservas:
                            r = round(player_rating(p), 2)
                            pos = POSICOES.get(p["nome"], ("Linha","Linha"))[0]
                            icon = "🧤 " if pos == "Goleiro" else ""
                            reserva_html += f'<div class="player-row" style="opacity:0.7"><span>{icon}{p["nome"]} <span style="color:#90a4ae;font-size:0.75rem">{pos}</span></span><span style="color:#90a4ae">Rating: {r}</span></div>'

                    pos_sum = ", ".join(f"{v} {k}" for k, v in pos_counts.items())

                    st.markdown(f"""
                    <div class="team-card">
                        {rows_html}
                        {reserva_html}
                        <div class="team-total">
                            <span>{pos_sum}</span>
                            <span>Rating: {round(total_rating, 2)}</span>
                        </div>
                    </div>
                    """, unsafe_allow_html=True)

            render_team_streamlit(team_a, "⚫ Time Preto", sum_a, col_a)
            with col_vs:
                st.markdown("<div style='display:flex;align-items:center;justify-content:center;height:300px;font-size:1.5rem;font-weight:900;color:#00e676'>VS</div>", unsafe_allow_html=True)
            render_team_streamlit(team_b, "⚪ Time Branco", sum_b, col_b)

# === Footer ===
st.divider()
st.markdown(
    '<p style="text-align:center; color:#90a4ae; font-size:0.8rem">'
    'Dashboard gerado automaticamente • Futebol 6x6 + Goleiros • Dados: dados fut.xlsx</p>',
    unsafe_allow_html=True,
)
