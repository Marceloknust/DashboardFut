"""
Gera um dashboard HTML interativo a partir dos dados de partidas de futebol 6x6.
Execute: python gerar_dashboard.py
O arquivo 'dashboard_fut.html' será gerado na mesma pasta.
"""

import openpyxl
import json
from collections import defaultdict
from pathlib import Path

EXCEL_PATH = Path(__file__).parent / "dados_fut_copia.xlsx"
EXCEL_PATH_ORIGINAL = r"c:\Users\PC_KNUST\OneDrive\Documentos\dados fut.xlsx"
OUTPUT_PATH = Path(__file__).parent / "dashboard_fut.html"


def load_data():
    try:
        wb = openpyxl.load_workbook(str(EXCEL_PATH), data_only=True)
    except (PermissionError, FileNotFoundError):
        wb = openpyxl.load_workbook(EXCEL_PATH_ORIGINAL, data_only=True)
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
    # Datas únicas = partidas
    datas = sorted(set(r["data"] for r in data))
    total_partidas = len(datas)

    # Jogadores stats
    jogadores = defaultdict(lambda: {
        "gols": 0, "contra": 0, "jogos": 0, "vitorias": 0, "derrotas": 0,
        "empates": 0, "pontos": 0
    })

    for r in data:
        j = jogadores[r["jogador"]]
        j["gols"] += r["gols"]
        j["contra"] += r["contra"]
        j["jogos"] += 1
        j["pontos"] += r["pontos"]
        status = r["status"].lower()
        if "vitoria" in status or "vitória" in status:
            j["vitorias"] += 1
        elif "derrota" in status:
            j["derrotas"] += 1
        else:
            j["empates"] += 1

    jogadores_list = []
    for nome, s in jogadores.items():
        jogadores_list.append({
            "nome": nome,
            "gols": s["gols"],
            "contra": s["contra"],
            "jogos": s["jogos"],
            "vitorias": s["vitorias"],
            "derrotas": s["derrotas"],
            "empates": s["empates"],
            "pontos": s["pontos"],
            "base": "",
            "aproveitamento": round(s["vitorias"] / s["jogos"] * 100, 1) if s["jogos"] else 0,
            "mediagols": round(s["gols"] / s["jogos"], 2) if s["jogos"] else 0,
        })

    jogadores_list.sort(key=lambda x: (-x["pontos"], -x["gols"]))

    # Partidas resumo
    partidas = []
    for dt in datas:
        rows_dt = [r for r in data if r["data"] == dt]
        times = defaultdict(lambda: {"gols": 0, "sofridos": 0, "jogadores": []})
        for r in rows_dt:
            t = times[r["time"]]
            t["gols"] = r["golsPro"]
            t["sofridos"] = r["golsSofridos"]
            t["jogadores"].append({"nome": r["jogador"], "gols": r["gols"]})

        partidas.append({
            "data": dt,
            "times": {k: v for k, v in times.items()}
        })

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


def generate_html(stats, raw_data):
    html = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard Futebol 6x6</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
<style>
  :root {{
    --bg: #0f1923;
    --card: #1a2733;
    --accent: #00e676;
    --accent2: #00b0ff;
    --accent3: #ff6d00;
    --text: #e0e0e0;
    --text2: #90a4ae;
    --border: #263238;
    --win: #00e676;
    --loss: #ff5252;
    --draw: #ffc107;
  }}
  * {{ margin:0; padding:0; box-sizing:border-box; }}
  body {{
    background: var(--bg);
    color: var(--text);
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    padding: 20px;
    min-height: 100vh;
  }}
  h1 {{
    text-align: center;
    font-size: 2rem;
    margin-bottom: 8px;
    background: linear-gradient(90deg, var(--accent), var(--accent2));
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
  }}
  .subtitle {{
    text-align: center;
    color: var(--text2);
    margin-bottom: 30px;
    font-size: 0.95rem;
  }}
  .kpi-row {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
    gap: 16px;
    margin-bottom: 30px;
  }}
  .kpi {{
    background: var(--card);
    border-radius: 12px;
    padding: 24px 20px;
    text-align: center;
    border: 1px solid var(--border);
    transition: transform 0.2s;
  }}
  .kpi:hover {{ transform: translateY(-3px); }}
  .kpi-value {{
    font-size: 2.2rem;
    font-weight: 700;
    color: var(--accent);
  }}
  .kpi-label {{
    color: var(--text2);
    font-size: 0.85rem;
    margin-top: 6px;
    text-transform: uppercase;
    letter-spacing: 1px;
  }}
  .grid-2 {{
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 20px;
    margin-bottom: 30px;
  }}
  @media (max-width: 800px) {{
    .grid-2 {{ grid-template-columns: 1fr; }}
  }}
  .card {{
    background: var(--card);
    border-radius: 12px;
    padding: 24px;
    border: 1px solid var(--border);
  }}
  .card h2 {{
    font-size: 1.1rem;
    margin-bottom: 16px;
    color: var(--accent2);
    display: flex;
    align-items: center;
    gap: 8px;
  }}
  .card h2::before {{
    content: '';
    width: 4px;
    height: 20px;
    background: var(--accent);
    border-radius: 2px;
    display: inline-block;
  }}
  table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 0.9rem;
  }}
  th {{
    text-align: left;
    padding: 10px 8px;
    color: var(--text2);
    border-bottom: 2px solid var(--border);
    font-weight: 600;
    text-transform: uppercase;
    font-size: 0.75rem;
    letter-spacing: 0.5px;
  }}
  td {{
    padding: 10px 8px;
    border-bottom: 1px solid var(--border);
  }}
  tr:hover td {{
    background: rgba(0,230,118,0.05);
  }}
  .badge {{
    display: inline-block;
    padding: 3px 10px;
    border-radius: 12px;
    font-size: 0.75rem;
    font-weight: 600;
  }}
  .badge-win {{ background: rgba(0,230,118,0.15); color: var(--win); }}
  .badge-loss {{ background: rgba(255,82,82,0.15); color: var(--loss); }}
  .badge-draw {{ background: rgba(255,193,7,0.15); color: var(--draw); }}
  .rank {{ color: var(--accent); font-weight: 700; font-size: 1.1rem; }}
  .chart-container {{
    position: relative;
    height: 280px;
  }}
  .match-card {{
    background: rgba(0,0,0,0.2);
    border-radius: 10px;
    padding: 16px;
    margin-bottom: 12px;
    border: 1px solid var(--border);
  }}
  .match-header {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 12px;
  }}
  .match-date {{ color: var(--text2); font-size: 0.85rem; }}
  .match-score {{
    font-size: 1.8rem;
    font-weight: 700;
    text-align: center;
  }}
  .match-teams {{
    display: grid;
    grid-template-columns: 1fr auto 1fr;
    gap: 16px;
    align-items: center;
  }}
  .team-col {{ font-size: 0.85rem; }}
  .team-col.right {{ text-align: right; }}
  .team-name {{
    font-weight: 700;
    font-size: 1rem;
    margin-bottom: 6px;
  }}
  .scorer {{ color: var(--text2); font-size: 0.8rem; }}
  .scorer span {{ color: var(--accent); }}
  .vs {{ color: var(--text2); font-size: 0.9rem; }}
  .player-bar {{
    display: flex;
    align-items: center;
    gap: 10px;
    margin-bottom: 8px;
  }}
  .player-bar-name {{ width: 120px; font-size: 0.85rem; text-align: right; color: #e0e0e0; }}
  .player-bar-track {{
    flex: 1;
    height: 28px;
    background: rgba(255,255,255,0.06);
    border-radius: 12px;
    overflow: hidden;
  }}
  .player-bar-fill {{
    height: 100%;
    border-radius: 12px;
    display: flex;
    align-items: center;
    justify-content: flex-end;
    padding-right: 10px;
    font-size: 0.85rem;
    font-weight: 700;
    color: #111;
    text-shadow: 0 1px 2px rgba(0,0,0,0.3);
    transition: width 0.8s ease;
  }}
  /* Team Builder */
  .tb-pos-group {{
    margin-bottom: 18px;
  }}
  .tb-pos-group h4 {{
    margin: 0 0 8px;
    font-size: 0.85rem;
    color: var(--text2);
    text-transform: uppercase;
    letter-spacing: 1px;
    display: flex;
    align-items: center;
    gap: 8px;
  }}
  .tb-pos-group h4 .tb-pos-icon {{
    font-size: 1rem;
  }}
  .tb-pos-group h4 .tb-pos-ideal {{
    font-size: 0.75rem;
    color: var(--accent2);
    font-weight: 400;
  }}
  .tb-player-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(150px, 1fr));
    gap: 8px;
    margin-bottom: 4px;
  }}
  .tb-player-grid label {{
    display: flex;
    align-items: center;
    gap: 6px;
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 8px 12px;
    cursor: pointer;
    transition: all 0.2s;
    font-size: 0.9rem;
  }}
  .tb-player-grid label:hover {{
    border-color: var(--accent);
  }}
  .tb-player-grid input:checked + span {{
    color: var(--accent);
    font-weight: 600;
  }}
  .tb-counter {{
    display: inline-flex;
    align-items: center;
    gap: 8px;
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 8px 16px;
    font-size: 0.95rem;
    font-weight: 600;
  }}
  .tb-counter .tb-count-num {{
    color: var(--accent);
    font-size: 1.2rem;
  }}
  .tb-counter.tb-count-ok .tb-count-num {{ color: var(--win); }}
  .tb-counter.tb-count-warn .tb-count-num {{ color: var(--loss); }}
  .tb-actions {{
    display: flex;
    align-items: center;
    gap: 16px;
    margin-bottom: 20px;
    flex-wrap: wrap;
  }}
  .tb-actions button {{
    background: var(--accent);
    color: #111;
    border: none;
    padding: 10px 24px;
    border-radius: 8px;
    font-weight: 700;
    cursor: pointer;
    font-size: 0.95rem;
  }}
  .tb-actions button:hover {{ opacity: 0.85; }}
  .tb-actions .tb-hint {{
    color: var(--text2);
    font-size: 0.8rem;
  }}
  .tb-result {{
    display: grid;
    grid-template-columns: 1fr auto 1fr;
    gap: 20px;
    align-items: start;
  }}
  @media (max-width: 700px) {{
    .tb-result {{ grid-template-columns: 1fr; }}
  }}
  .tb-team {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 20px;
  }}
  .tb-team h3 {{
    margin: 0 0 12px;
    font-size: 1.1rem;
  }}
  .tb-team .tb-player-row {{
    display: flex;
    justify-content: space-between;
    padding: 6px 0;
    border-bottom: 1px solid var(--border);
    font-size: 0.9rem;
  }}
  .tb-team .tb-player-row:last-child {{ border-bottom: none; }}
  .tb-team .tb-total {{
    margin-top: 12px;
    padding-top: 10px;
    border-top: 2px solid var(--accent);
    display: flex;
    justify-content: space-between;
    font-weight: 700;
    font-size: 0.95rem;
  }}
  .tb-vs {{
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 1.5rem;
    font-weight: 900;
    color: var(--accent);
  }}
  .tb-diff-msg {{
    text-align: center;
    margin-top: 16px;
    padding: 12px;
    border-radius: 8px;
    font-size: 0.9rem;
  }}
  .footer {{
    text-align: center;
    color: var(--text2);
    font-size: 0.8rem;
    margin-top: 40px;
    padding-top: 20px;
    border-top: 1px solid var(--border);
  }}
  /* Dupla section */
  .dupla-result {{
    margin-top: 16px;
  }}
  .dupla-kpis {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(140px, 1fr));
    gap: 12px;
    margin-bottom: 20px;
  }}
  .dupla-kpi {{
    background: rgba(0,0,0,0.25);
    border-radius: 10px;
    padding: 16px 12px;
    text-align: center;
    border: 1px solid var(--border);
  }}
  .dupla-kpi-value {{
    font-size: 1.6rem;
    font-weight: 700;
    color: var(--accent);
  }}
  .dupla-kpi-label {{
    color: var(--text2);
    font-size: 0.75rem;
    margin-top: 4px;
    text-transform: uppercase;
    letter-spacing: 0.5px;
  }}
  .dupla-detail-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(200px, 1fr));
    gap: 16px;
  }}
  @media (max-width: 700px) {{
    .dupla-detail-grid {{ grid-template-columns: 1fr; }}
  }}
  .dupla-match-item {{
    display: flex;
    gap: 12px;
    align-items: center;
    padding: 10px 14px;
    background: rgba(0,0,0,0.15);
    border-radius: 8px;
    margin-bottom: 6px;
    font-size: 0.85rem;
    border: 1px solid var(--border);
    flex-wrap: wrap;
  }}
  .grupo-selector-row {{
    display: flex;
    align-items: center;
    gap: 10px;
    margin-bottom: 8px;
  }}
  .grupo-selector-row select {{
    background: var(--bg);
    color: var(--text);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 8px 14px;
    font-size: 0.95rem;
    cursor: pointer;
    min-width: 160px;
  }}
  .grupo-selector-row select:focus {{
    outline: none;
    border-color: var(--accent);
  }}
  .grupo-selector-row label {{
    color: var(--text2);
    font-size: 0.85rem;
    min-width: 80px;
  }}
  .btn-grupo {{
    background: var(--card);
    color: var(--text);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 6px 14px;
    cursor: pointer;
    font-size: 0.85rem;
    transition: all 0.2s;
  }}
  .btn-grupo:hover {{
    border-color: var(--accent);
    color: var(--accent);
  }}
  .btn-grupo.btn-remove {{
    color: var(--loss);
    border-color: transparent;
    background: rgba(255,82,82,0.1);
    padding: 4px 10px;
    font-size: 0.8rem;
  }}
  .btn-grupo.btn-remove:hover {{
    background: rgba(255,82,82,0.25);
  }}
  .grupo-actions {{
    display: flex;
    gap: 10px;
    margin: 12px 0 20px;
  }}
  .dupla-player-card {{
    background: rgba(0,0,0,0.2);
    border-radius: 10px;
    padding: 16px;
    border: 1px solid var(--border);
  }}
  .dupla-player-card h3 {{
    color: var(--accent2);
    font-size: 1rem;
    margin-bottom: 10px;
  }}
  .dupla-player-card .stat-row {{
    display: flex;
    justify-content: space-between;
    padding: 5px 0;
    font-size: 0.85rem;
    border-bottom: 1px solid rgba(255,255,255,0.05);
  }}
  .dupla-player-card .stat-row .stat-label {{ color: var(--text2); }}
  .dupla-player-card .stat-row .stat-val {{ font-weight: 600; }}
  .dupla-empty {{
    text-align: center;
    color: var(--text2);
    padding: 40px;
    font-size: 0.95rem;
  }}
  .dupla-matches {{ margin-top: 16px; }}
  .dupla-match-item {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 10px 14px;
    background: rgba(0,0,0,0.15);
    border-radius: 8px;
    margin-bottom: 6px;
    font-size: 0.85rem;
    border: 1px solid var(--border);
  }}
  .dupla-chart-container {{
    position: relative;
    height: 220px;
    margin-top: 16px;
  }}
</style>
</head>
<body>

<h1>&#9917; Dashboard Futebol 6x6</h1>
<p class="subtitle">Estatísticas das partidas &bull; Atualizado com dados até {stats['datas'][-1] if stats['datas'] else 'N/A'}</p>

<!-- KPIs -->
<div class="kpi-row">
  <div class="kpi">
    <div class="kpi-value">{stats['total_partidas']}</div>
    <div class="kpi-label">Partidas</div>
  </div>
  <div class="kpi">
    <div class="kpi-value">{stats['total_jogadores']}</div>
    <div class="kpi-label">Jogadores</div>
  </div>
  <div class="kpi">
    <div class="kpi-value">{stats['total_gols']}</div>
    <div class="kpi-label">Gols Marcados</div>
  </div>
  <div class="kpi">
    <div class="kpi-value">{stats['total_gols_contra']}</div>
    <div class="kpi-label">Gols Contra</div>
  </div>
  <div class="kpi">
    <div class="kpi-value">{round(stats['total_gols'] / stats['total_partidas'], 1) if stats['total_partidas'] else 0}</div>
    <div class="kpi-label">Média Gols/Partida</div>
  </div>
</div>

<!-- Grupo de Jogadores -->
<div class="card" style="margin-bottom:30px">
  <h2>&#129309; Grupo de Jogadores</h2>
  <p style="color:var(--text2);font-size:0.85rem;margin-bottom:16px">Selecione de 2 a 6 jogadores para ver as estatísticas de quando jogaram juntos no mesmo time.</p>
  <div id="grupoSelectors"></div>
  <div class="grupo-actions">
    <button class="btn-grupo" id="btnAddJogador">+ Adicionar Jogador</button>
    <button class="btn-grupo" id="btnAnalisar">&#128202; Analisar Grupo</button>
  </div>
  <div id="duplaResult"></div>
</div>

<!-- Ranking + Gráfico Artilheiros -->
<div class="grid-2">
  <div class="card">
    <h2>Ranking de Pontos</h2>
    <table>
      <thead>
        <tr><th>#</th><th>Jogador</th><th>Pts</th><th>J</th><th>V</th><th>D</th><th>E</th><th>Gols</th><th>GC</th><th>Aprov.</th></tr>
      </thead>
      <tbody>
"""
    for i, j in enumerate(stats["jogadores"], 1):
        aprov_color = "var(--win)" if j["aproveitamento"] >= 50 else "var(--loss)"
        html += f"""        <tr>
          <td class="rank">{i}</td>
          <td>{j['nome']}</td>
          <td><strong>{j['pontos']}</strong></td>
          <td>{j['jogos']}</td>
          <td style="color:var(--win)">{j['vitorias']}</td>
          <td style="color:var(--loss)">{j['derrotas']}</td>
          <td style="color:var(--draw)">{j['empates']}</td>
          <td>{j['gols']}</td>
          <td>{j['contra']}</td>
          <td style="color:{aprov_color}">{j['aproveitamento']}%</td>
        </tr>
"""
    html += """      </tbody>
    </table>
  </div>
  <div class="card">
    <h2>Artilharia</h2>
    <div class="chart-container"><canvas id="chartArtilharia"></canvas></div>
  </div>
</div>

<div class="grid-2">
  <div class="card">
    <h2>Distribuição V/D/E</h2>
    <div class="chart-container"><canvas id="chartVDE"></canvas></div>
  </div>
</div>

<!-- Top Scorers Bar -->
<div class="card" style="margin-bottom:30px">
  <h2>Artilheiros - Visual</h2>
  <div id="barVisual"></div>
</div>

<!-- Partidas -->
<div class="card" style="margin-bottom:30px">
  <h2>Resumo das Partidas</h2>
"""

    for p in stats["partidas"]:
        times = list(p["times"].items())
        if len(times) == 2:
            t1_name, t1 = times[0]
            t2_name, t2 = times[1]
            # Scorers
            scorers1 = [f"{j['nome']} ({j['gols']})" for j in t1["jogadores"] if j["gols"] > 0]
            scorers2 = [f"{j['nome']} ({j['gols']})" for j in t2["jogadores"] if j["gols"] > 0]
            html += f"""  <div class="match-card">
    <div class="match-header">
      <span class="match-date">&#128197; {p['data']}</span>
    </div>
    <div class="match-teams">
      <div class="team-col">
        <div class="team-name">Time {t1_name}</div>
        <div class="scorer">&#9917; {', '.join(scorers1) if scorers1 else 'Sem gols'}</div>
      </div>
      <div class="match-score">{t1['gols']} <span class="vs">x</span> {t2['gols']}</div>
      <div class="team-col right">
        <div class="team-name">Time {t2_name}</div>
        <div class="scorer">&#9917; {', '.join(scorers2) if scorers2 else 'Sem gols'}</div>
      </div>
    </div>
  </div>
"""

    html += """</div>

<!-- Tabela Completa -->
<div class="card">
  <h2>Estatísticas Individuais Detalhadas</h2>
  <table>
    <thead>
      <tr><th>Jogador</th><th>Jogos</th><th>Gols</th><th>Contra</th><th>Média Gols</th><th>Vitórias</th><th>Derrotas</th><th>Empates</th><th>Pontos</th><th>Aprov.</th></tr>
    </thead>
    <tbody>
"""
    for j in stats["jogadores"]:
        status_badge = ""
        if j["vitorias"] > j["derrotas"]:
            status_badge = '<span class="badge badge-win">Positivo</span>'
        elif j["vitorias"] < j["derrotas"]:
            status_badge = '<span class="badge badge-loss">Negativo</span>'
        else:
            status_badge = '<span class="badge badge-draw">Neutro</span>'

        html += f"""      <tr>
        <td><strong>{j['nome']}</strong></td>
        <td>{j['jogos']}</td>
        <td>{j['gols']}</td>
        <td>{j['contra']}</td>
        <td>{j['mediagols']}</td>
        <td style="color:var(--win)">{j['vitorias']}</td>
        <td style="color:var(--loss)">{j['derrotas']}</td>
        <td style="color:var(--draw)">{j['empates']}</td>
        <td><strong>{j['pontos']}</strong></td>
        <td>{status_badge} {j['aproveitamento']}%</td>
      </tr>
"""

    # Pré-computar dados para gráficos
    artilheiros = sorted([j for j in stats["jogadores"] if j["gols"] > 0], key=lambda x: -x["gols"])
    art_top20 = artilheiros[:20]
    art_nomes = json.dumps([j["nome"] for j in art_top20])
    art_gols = json.dumps([j["gols"] for j in art_top20])

    # JSON de jogadores para Team Builder (com posições)
    POSICOES = {
        'Dudu': ('Goleiro','Goleiro'), 'Fil': ('Atacante','Zagueiro'), 'Dico': ('Lateral','Zagueiro'),
        'Ed': ('Lateral','Lateral'), 'Guto': ('Meia','Atacante'), 'Natal': ('Meia','Zagueiro'),
        'Gualb': ('Meia','Atacante'), 'Azeita': ('Atacante','Atacante'), 'Rodrigo': ('Goleiro','Goleiro'),
        'Vitor': ('Zagueiro','Lateral'), 'Tadeu': ('Lateral','Meia'), 'Thiag\u00e3o': ('Lateral','Zagueiro'),
        'Hugo': ('Meia','Zagueiro'), 'Gustavo': ('Meia','Atacante'), 'Marcelinho': ('Meia','Zagueiro'),
        'Danilo': ('Atacante','Meia'), 'JP': ('Meia','Zagueiro'), 'Jorge': ('Meia','Lateral'),
        'Victor R': ('Atacante','Lateral'), 'Andr\u00e9': ('Zagueiro','Meia'), 'Bill': ('Zagueiro','Zagueiro'),
        'Augusto': ('Meia','Lateral'), 'Gian': ('Lateral','Lateral'), 'Cadinho': ('Meia','Atacante'),
        'Kevin': ('Goleiro','Goleiro'), 'Gilson': ('Goleiro','Goleiro'), 'Wilner': ('Lateral','Zagueiro'),
        'Luiz Guilherme': ('Lateral','Zagueiro'), 'Poeys': ('Meia','Lateral'), 'Ramon': ('Zagueiro','Zagueiro'),
        'Vitor G': ('Lateral','Zagueiro'), 'Dude': ('Meia','Atacante'), 'Joel': ('Lateral','Lateral'),
    }
    tb_jogadores_json = json.dumps(
        [{'nome': j['nome'], 'jogos': j['jogos'], 'gols': j['gols'],
          'pontos': j['pontos'], 'vitorias': j['vitorias'],
          'derrotas': j['derrotas'], 'empates': j['empates'],
          'contra': j['contra'], 'mediagols': j['mediagols'],
          'aproveitamento': j['aproveitamento'],
          'pos1': POSICOES.get(j['nome'], ('Linha','Linha'))[0],
          'pos2': POSICOES.get(j['nome'], ('Linha','Linha'))[1]}
         for j in stats['jogadores']],
        ensure_ascii=False
    )

    # V/D/E geral
    total_v = sum(j["vitorias"] for j in stats["jogadores"])
    total_d = sum(j["derrotas"] for j in stats["jogadores"])
    total_e = sum(j["empates"] for j in stats["jogadores"])

    # Bar visual
    max_gols = max((j["gols"] for j in stats["jogadores"]), default=1)
    if max_gols == 0:
        max_gols = 1

    bar_html_parts = []
    for i, j in enumerate(artilheiros):
        pct = max(round(j["gols"] / max_gols * 100), 8)
        gradient = 'linear-gradient(90deg, #00e676, #69f0ae)'
        bar_html_parts.append(
            f'<div class="player-bar">'
            f'<div class="player-bar-name">{j["nome"]}</div>'
            f'<div class="player-bar-track">'
            f'<div class="player-bar-fill" style="width:{pct}%;background:{gradient}">{j["gols"]}</div>'
            f'</div></div>'
        )
    bar_visual_html = "".join(bar_html_parts)

    html += f"""    </tbody>
  </table>
</div>

<!-- Montagem de Times Equilibrados -->
<div class="card" style="margin-bottom:30px">
  <h2>\u2696\ufe0f Montar Times Equilibrados (6x6 + Reserva)</h2>
  <p style="color:var(--text2);font-size:0.85rem;margin-bottom:16px">
    Selecione 14 jogadores (6 titulares + 1 reserva por time). O algoritmo equilibra por rating e tenta respeitar a forma\u00e7\u00e3o ideal: 1 Zagueiro, 2 Laterais, 2 Meias, 1 Atacante + 1 Reserva.
  </p>
  <div class="tb-actions">
    <button id="tbSelectAll">Desmarcar Todos</button>
    <button id="tbMontarBtn">\u26bd Montar Times</button>
    <div class="tb-counter" id="tbCounter"><span class="tb-count-num" id="tbCountNum">0</span> / 14 selecionados</div>
  </div>
  <div id="tbPositionGroups"></div>
  <div id="tbResult"></div>
</div>

<div class="footer">
  Dashboard gerado automaticamente &bull; Futebol 6x6 + Goleiros &bull; Dados: dados fut.xlsx
</div>

<script>
const DATA = {json.dumps(raw_data, ensure_ascii=False)};

// Bar visual
document.getElementById('barVisual').innerHTML = `{bar_visual_html}`;

// Chart: Artilharia
new Chart(document.getElementById('chartArtilharia'), {{
  type: 'bar',
  data: {{
    labels: {art_nomes},
    datasets: [{{
      label: 'Gols',
      data: {art_gols},
      backgroundColor: 'rgba(0,230,118,0.6)',
      borderColor: 'rgba(0,230,118,1)',
      borderWidth: 1,
      borderRadius: 6,
    }}]
  }},
  options: {{
    responsive: true,
    maintainAspectRatio: false,
    plugins: {{
      legend: {{ display: false }},
    }},
    scales: {{
      y: {{
        beginAtZero: true,
        ticks: {{ color: '#90a4ae', stepSize: 1 }},
        grid: {{ color: 'rgba(255,255,255,0.05)' }},
      }},
      x: {{
        ticks: {{ color: '#90a4ae', maxRotation: 45 }},
        grid: {{ display: false }},
      }}
    }}
  }}
}});

// Chart: V/D/E
new Chart(document.getElementById('chartVDE'), {{
  type: 'pie',
  data: {{
    labels: ['Vitórias','Derrotas','Empates'],
    datasets: [{{
      data: [{total_v},{total_d},{total_e}],
      backgroundColor: ['#00e676','#ff5252','#ffc107'],
      borderWidth: 0,
    }}]
  }},
  options: {{
    responsive: true,
    maintainAspectRatio: false,
    plugins: {{
      legend: {{
        position: 'bottom',
        labels: {{ color: '#90a4ae', padding: 15 }},
      }}
    }}
  }}
}});
// === GRUPO DE JOGADORES (2-6) ===
(function() {{
  const COLORS = ['rgba(0,230,118,0.6)','rgba(0,176,255,0.6)','rgba(255,109,0,0.6)','rgba(171,71,188,0.6)','rgba(255,193,7,0.6)','rgba(255,82,82,0.6)'];
  const COLORS_LIGHT = ['rgba(0,230,118,0.25)','rgba(0,176,255,0.25)','rgba(255,109,0,0.25)','rgba(171,71,188,0.25)','rgba(255,193,7,0.25)','rgba(255,82,82,0.25)'];
  const allNames = [...new Set(DATA.map(r => r.jogador))].sort();
  const MIN_PLAYERS = 2;
  const MAX_PLAYERS = 6;
  let selectorCount = 2;
  let grupoChart = null;

  const selectorsDiv = document.getElementById('grupoSelectors');
  const btnAdd = document.getElementById('btnAddJogador');
  const btnAnalisar = document.getElementById('btnAnalisar');

  function makeOptions() {{
    return '<option value="">Selecione...</option>' + allNames.map(n => `<option value="${{n}}">${{n}}</option>`).join('');
  }}

  function addSelector() {{
    if (selectorCount >= MAX_PLAYERS) return;
    selectorCount++;
    renderSelectors();
  }}

  function removeSelector(idx) {{
    if (selectorCount <= MIN_PLAYERS) return;
    selectorCount--;
    renderSelectors();
  }}

  function renderSelectors() {{
    let html = '';
    for (let i = 0; i < selectorCount; i++) {{
      html += `<div class="grupo-selector-row">
        <label>Jogador ${{i+1}}:</label>
        <select class="sel-grupo" data-idx="${{i}}">${{makeOptions()}}</select>
        ${{selectorCount > MIN_PLAYERS ? `<button class="btn-grupo btn-remove" onclick="window.__removeGrupoSel(${{i}})">&#10005;</button>` : ''}}
      </div>`;
    }}
    selectorsDiv.innerHTML = html;
    btnAdd.style.display = selectorCount >= MAX_PLAYERS ? 'none' : '';
  }}

  window.__removeGrupoSel = function(idx) {{
    removeSelector(idx);
  }};

  function getSelectedPlayers() {{
    const sels = selectorsDiv.querySelectorAll('.sel-grupo');
    const names = [];
    sels.forEach(s => {{ if (s.value) names.push(s.value); }});
    return [...new Set(names)];
  }}

  function computeGrupo() {{
    const players = getSelectedPlayers();
    const container = document.getElementById('duplaResult');

    if (players.length < MIN_PLAYERS) {{
      container.innerHTML = '<div class="dupla-empty">Selecione pelo menos 2 jogadores diferentes para analisar.</div>';
      return;
    }}

    // Find matches where ALL selected players were on the same team
    const dates = [...new Set(DATA.map(r => r.data))];
    let together = [];

    dates.forEach(dt => {{
      const rows = DATA.filter(r => r.data === dt);
      const playerRows = players.map(p => rows.find(r => r.jogador === p));
      // All must exist and be on the same team
      if (playerRows.every(pr => pr) && new Set(playerRows.map(pr => pr.time)).size === 1) {{
        together.push({{
          data: dt,
          time: playerRows[0].time,
          players: playerRows,
          golsPro: playerRows[0].golsPro,
          golsSofridos: playerRows[0].golsSofridos,
          status: playerRows[0].status,
        }});
      }}
    }});

    if (together.length === 0) {{
      container.innerHTML = '<div class="dupla-empty">Esses jogadores nunca jogaram todos juntos no mesmo time.</div>';
      return;
    }}

    const totalJogos = together.length;
    const isWin = s => s.toLowerCase().includes('vitoria') || s.toLowerCase().includes('vit\u00f3ria');
    const isLoss = s => s.toLowerCase().includes('derrota');
    const vitorias = together.filter(m => isWin(m.status)).length;
    const derrotas = together.filter(m => isLoss(m.status)).length;
    const empates = totalJogos - vitorias - derrotas;
    const aproveitamento = totalJogos > 0 ? (vitorias / totalJogos * 100).toFixed(1) : 0;
    const golsProTotal = together.reduce((s, m) => s + m.golsPro, 0);
    const golsSofridosTotal = together.reduce((s, m) => s + m.golsSofridos, 0);
    const saldo = golsProTotal - golsSofridosTotal;

    // Per-player stats in these matches
    const pStats = players.map((name, idx) => {{
      const gols = together.reduce((s, m) => s + (m.players[idx].gols || 0), 0);
      const pontos = together.reduce((s, m) => s + (m.players[idx].pontos || 0), 0);
      return {{ name, gols, pontos, media: totalJogos > 0 ? (gols/totalJogos).toFixed(2) : '0' }};
    }});
    const golsGrupo = pStats.reduce((s, p) => s + p.gols, 0);

    let html = `
    <div class="dupla-kpis">
      <div class="dupla-kpi"><div class="dupla-kpi-value">${{totalJogos}}</div><div class="dupla-kpi-label">Jogos Juntos</div></div>
      <div class="dupla-kpi"><div class="dupla-kpi-value" style="color:var(--win)">${{vitorias}}</div><div class="dupla-kpi-label">Vit\u00f3rias</div></div>
      <div class="dupla-kpi"><div class="dupla-kpi-value" style="color:var(--loss)">${{derrotas}}</div><div class="dupla-kpi-label">Derrotas</div></div>
      <div class="dupla-kpi"><div class="dupla-kpi-value">${{empates}}</div><div class="dupla-kpi-label">Empates</div></div>
      <div class="dupla-kpi"><div class="dupla-kpi-value">${{aproveitamento}}%</div><div class="dupla-kpi-label">Aproveitamento</div></div>
      <div class="dupla-kpi"><div class="dupla-kpi-value">${{golsGrupo}}</div><div class="dupla-kpi-label">Gols do Grupo</div></div>
      <div class="dupla-kpi"><div class="dupla-kpi-value" style="color:${{saldo >= 0 ? 'var(--win)' : 'var(--loss)' }}">${{saldo >= 0 ? '+' : ''}}${{saldo}}</div><div class="dupla-kpi-label">Saldo de Gols</div></div>
    </div>

    <div class="dupla-detail-grid">
    `;

    pStats.forEach(p => {{
      html += `<div class="dupla-player-card">
        <h3>${{p.name}}</h3>
        <div class="stat-row"><span class="stat-label">Gols juntos</span><span class="stat-val">${{p.gols}}</span></div>
        <div class="stat-row"><span class="stat-label">M\u00e9dia gols</span><span class="stat-val">${{p.media}}</span></div>
        <div class="stat-row"><span class="stat-label">Pontos juntos</span><span class="stat-val">${{p.pontos}}</span></div>
      </div>`;
    }});

    html += `</div>
    <div class="dupla-chart-container"><canvas id="chartDupla"></canvas></div>
    <div class="dupla-matches">
      <h3 style="color:var(--accent2);font-size:0.95rem;margin:16px 0 10px">Partidas Juntos</h3>
    `;

    together.forEach(m => {{
      const statusClass = isWin(m.status) ? 'badge-win' : isLoss(m.status) ? 'badge-loss' : 'badge-draw';
      const golsInfo = m.players.map(p => `${{p.jogador}}: ${{p.gols || 0}}`).join(' &bull; ');
      html += `<div class="dupla-match-item">
        <span>${{m.data}}</span>
        <span>Time ${{m.time}}</span>
        <span style="font-weight:700">${{m.golsPro}} x ${{m.golsSofridos}}</span>
        <span>${{golsInfo}}</span>
        <span class="badge ${{statusClass}}">${{m.status}}</span>
      </div>`;
    }});

    html += '</div>';
    container.innerHTML = html;

    // Chart
    if (grupoChart) grupoChart.destroy();
    const ctx = document.getElementById('chartDupla');
    if (ctx) {{
      const labels = [...pStats.map(p => p.name), 'Grupo'];
      const golsData = [...pStats.map(p => p.gols), golsGrupo];
      const mediaData = [...pStats.map(p => +p.media), totalJogos > 0 ? +(golsGrupo/totalJogos).toFixed(2) : 0];
      const bgColors = [...pStats.map((_,i) => COLORS[i % COLORS.length]), 'rgba(255,255,255,0.3)'];
      const bgColorsLight = [...pStats.map((_,i) => COLORS_LIGHT[i % COLORS_LIGHT.length]), 'rgba(255,255,255,0.1)'];

      grupoChart = new Chart(ctx, {{
        type: 'bar',
        data: {{
          labels: labels,
          datasets: [
            {{ label: 'Gols', data: golsData, backgroundColor: bgColors, borderRadius: 6 }},
            {{ label: 'M\u00e9dia/Jogo', data: mediaData, backgroundColor: bgColorsLight, borderRadius: 6 }}
          ]
        }},
        options: {{
          responsive: true,
          maintainAspectRatio: false,
          plugins: {{ legend: {{ labels: {{ color: '#90a4ae' }} }} }},
          scales: {{
            y: {{ beginAtZero: true, ticks: {{ color: '#90a4ae' }}, grid: {{ color: 'rgba(255,255,255,0.05)' }} }},
            x: {{ ticks: {{ color: '#90a4ae' }}, grid: {{ display: false }} }}
          }}
        }}
      }});
    }}
  }}

  btnAdd.addEventListener('click', addSelector);
  btnAnalisar.addEventListener('click', computeGrupo);
  renderSelectors();
}})();

// ============================
// Team Builder (6x6)
// ============================
(function() {{
  const JOGADORES = {tb_jogadores_json};

  const POS_ORDER = ['Goleiro', 'Zagueiro', 'Lateral', 'Meia', 'Atacante'];
  const POS_ICONS = {{ Goleiro: '&#129508;', Zagueiro: '&#128737;', Lateral: '&#9194;', Meia: '&#127919;', Atacante: '&#9917;' }};
  const POS_IDEAL = {{ Zagueiro: 1, Lateral: 2, Meia: 2, Atacante: 1 }};

  function rating(j) {{
    if (j.jogos === 0) return 0;
    const ptsPorJogo = j.pontos / j.jogos;
    const golsPorJogo = j.gols / j.jogos;
    const winRate = j.aproveitamento / 100;
    return ptsPorJogo * 0.40 + golsPorJogo * 0.35 + winRate * 0.25;
  }}

  const container = document.getElementById('tbPositionGroups');
  const result = document.getElementById('tbResult');
  const btnMontar = document.getElementById('tbMontarBtn');
  const btnSelectAll = document.getElementById('tbSelectAll');
  const counterEl = document.getElementById('tbCounter');
  const countNumEl = document.getElementById('tbCountNum');

  // Group players by pos1
  const groups = {{}};
  POS_ORDER.forEach(p => groups[p] = []);
  JOGADORES.forEach(j => {{
    const g = groups[j.pos1] || (groups['Meia']);
    g.push(j);
  }});

  // Render grouped checkboxes
  POS_ORDER.forEach(pos => {{
    const players = groups[pos];
    if (players.length === 0) return;
    players.sort((a, b) => a.nome.localeCompare(b.nome));

    const section = document.createElement('div');
    section.className = 'tb-pos-group';
    const idealText = POS_IDEAL[pos] ? ` (ideal: ${{POS_IDEAL[pos]}} por time)` : '';
    section.innerHTML = `<h4><span class="tb-pos-icon">${{POS_ICONS[pos] || ''}}</span> ${{pos}} <span class="tb-pos-ideal">${{idealText}}</span></h4>`;

    const grid = document.createElement('div');
    grid.className = 'tb-player-grid';
    players.forEach(j => {{
      const lbl = document.createElement('label');
      lbl.innerHTML = `<input type="checkbox" value="${{j.nome}}" class="tb-cb" checked> <span>${{j.nome}}</span>`;
      grid.appendChild(lbl);
    }});
    section.appendChild(grid);
    container.appendChild(section);
  }});

  // Counter logic
  function updateCounter() {{
    const count = document.querySelectorAll('.tb-cb:checked').length;
    countNumEl.textContent = count;
    counterEl.classList.remove('tb-count-ok', 'tb-count-warn');
    if (count === 14) counterEl.classList.add('tb-count-ok');
    else if (count > 14 || count < 14) counterEl.classList.add('tb-count-warn');
  }}
  container.addEventListener('change', updateCounter);
  updateCounter();

  let allSelected = true;
  btnSelectAll.addEventListener('click', () => {{
    allSelected = !allSelected;
    document.querySelectorAll('.tb-cb').forEach(cb => cb.checked = allSelected);
    btnSelectAll.textContent = allSelected ? 'Desmarcar Todos' : 'Selecionar Todos';
    updateCounter();
  }});

  function getSelected() {{
    return [...document.querySelectorAll('.tb-cb:checked')].map(cb => cb.value);
  }}

  // Position-aware balancing for 6+1 per team
  function balanceTeams(players) {{
    // Separate goalkeepers
    const gks = players.filter(p => p.pos1 === 'Goleiro');
    const field = players.filter(p => p.pos1 !== 'Goleiro');

    const teamA = [];
    const teamB = [];
    gks.sort((a, b) => rating(b) - rating(a));
    if (gks.length >= 2) {{
      teamA.push(gks[0]);
      teamB.push(gks[1]);
      for (let i = 2; i < gks.length; i++) field.push(gks[i]);
    }} else if (gks.length === 1) {{
      teamA.push(gks[0]);
    }}

    // Sort field players by rating desc
    field.sort((a, b) => rating(b) - rating(a));

    // Each team gets 7 total (6 titulares + 1 reserva)
    const teamSize = Math.floor(players.length / 2);
    let sumA = teamA.reduce((s, p) => s + rating(p), 0);
    let sumB = teamB.reduce((s, p) => s + rating(p), 0);

    field.forEach(p => {{
      const canA = teamA.length < teamSize;
      const canB = teamB.length < teamSize;
      if (canA && canB) {{
        if (sumA <= sumB) {{
          teamA.push(p); sumA += rating(p);
        }} else {{
          teamB.push(p); sumB += rating(p);
        }}
      }} else if (canA) {{
        teamA.push(p); sumA += rating(p);
      }} else if (canB) {{
        teamB.push(p); sumB += rating(p);
      }}
    }});

    return {{ teamA, teamB, ratingA: sumA, ratingB: sumB }};
  }}

  function posLabel(p) {{
    return `<span style="color:var(--text2);font-size:0.75rem">${{p.pos1}}</span>`;
  }}

  function renderTeam(team, name, color, totalRating) {{
    // Split: last player is reserve
    const titulares = team.slice(0, 6);
    const reservas = team.slice(6);

    // Count positions of titulares
    const posCounts = {{}};
    titulares.forEach(p => {{
      const pos = p.pos1;
      posCounts[pos] = (posCounts[pos] || 0) + 1;
    }});
    const posSum = Object.entries(posCounts).map(([k,v]) => `${{v}} ${{k}}`).join(', ');

    let rows = titulares.map(p => {{
      const r = rating(p).toFixed(2);
      const icon = p.pos1 === 'Goleiro' ? '&#129508;' : '';
      return `<div class="tb-player-row">
        <span>${{icon}} ${{p.nome}} ${{posLabel(p)}}</span>
        <span style="color:var(--text2)">Rating: ${{r}}</span>
      </div>`;
    }}).join('');

    let reservaRows = '';
    if (reservas.length > 0) {{
      reservaRows = `<div style="margin-top:10px;padding-top:8px;border-top:1px dashed var(--border)">
        <span style="color:var(--accent2);font-size:0.8rem;font-weight:600">RESERVA</span>
      </div>`;
      reservaRows += reservas.map(p => {{
        const r = rating(p).toFixed(2);
        const icon = p.pos1 === 'Goleiro' ? '&#129508;' : '';
        return `<div class="tb-player-row" style="opacity:0.7">
          <span>${{icon}} ${{p.nome}} ${{posLabel(p)}}</span>
          <span style="color:var(--text2)">Rating: ${{r}}</span>
        </div>`;
      }}).join('');
    }}

    return `<div class="tb-team">
      <h3 style="color:${{color}}">${{name}}</h3>
      ${{rows}}
      ${{reservaRows}}
      <div class="tb-total">
        <span>${{posSum}}</span>
        <span>Rating: ${{totalRating.toFixed(2)}}</span>
      </div>
    </div>`;
  }}

  btnMontar.addEventListener('click', () => {{
    const selected = getSelected();
    if (selected.length < 2) {{
      result.innerHTML = '<p style="color:var(--loss);text-align:center">Selecione pelo menos 2 jogadores.</p>';
      return;
    }}
    if (selected.length % 2 !== 0) {{
      result.innerHTML = '<p style="color:var(--loss);text-align:center">Selecione um n\u00famero par de jogadores para dividir em 2 times iguais.</p>';
      return;
    }}
    if (selected.length !== 14) {{
      result.innerHTML = `<p style="color:var(--draw);text-align:center;margin-bottom:12px">\u26a0 Selecionados ${{selected.length}} jogadores (ideal: 14 para 6+1 x 6+1). Montando ${{Math.floor(selected.length/2)}} x ${{Math.ceil(selected.length/2)}}.</p>`;
    }} else {{
      result.innerHTML = '';
    }}

    const players = selected.map(name => JOGADORES.find(j => j.nome === name)).filter(Boolean);
    const {{ teamA, teamB, ratingA, ratingB }} = balanceTeams(players);
    const diff = Math.abs(ratingA - ratingB);
    const maxR = Math.max(ratingA, ratingB, 0.01);
    const diffPct = ((diff / maxR) * 100).toFixed(1);

    let diffColor, diffText;
    if (diff < 0.3) {{
      diffColor = 'rgba(0,230,118,0.15)';
      diffText = `\u2705 Times muito equilibrados! Diferen\u00e7a de apenas ${{diffPct}}%`;
    }} else if (diff < 0.8) {{
      diffColor = 'rgba(255,193,7,0.15)';
      diffText = `\u26a0\ufe0f Times razoavelmente equilibrados. Diferen\u00e7a de ${{diffPct}}%`;
    }} else {{
      diffColor = 'rgba(255,82,82,0.15)';
      diffText = `\u26a0\ufe0f Diferen\u00e7a consider\u00e1vel de ${{diffPct}}%. Tente ajustar os jogadores.`;
    }}

    result.innerHTML += `
      <div class="tb-result">
        ${{renderTeam(teamA, '\u26ab Time Preto', '#ccc', ratingA)}}
        <div class="tb-vs">VS</div>
        ${{renderTeam(teamB, '\u26aa Time Branco', '#f5f5f5', ratingB)}}
      </div>
      <div class="tb-diff-msg" style="background:${{diffColor}}">${{diffText}}</div>
    `;
  }});
}})();
</script>
</body>
</html>"""

    return html


def main():
    raw = load_data()
    stats = compute_stats(raw)
    html = generate_html(stats, raw)
    OUTPUT_PATH.write_text(html, encoding="utf-8")
    print(f"Dashboard gerado: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
