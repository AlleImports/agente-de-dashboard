import argparse
import html
import importlib.util
import statistics
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent
DIARIO_PATH = BASE_DIR / "AutoDash - Diario.py"

spec = importlib.util.spec_from_file_location("autodash_diario", DIARIO_PATH)
diario = importlib.util.module_from_spec(spec)
spec.loader.exec_module(diario)

DEFAULT_EXCEL = diario.DEFAULT_EXCEL


def excel_serial_to_date(value):
    number = diario.to_float(value)
    if number is None:
        return None
    return datetime(1899, 12, 30) + timedelta(days=int(number))


def sum_values(rows, column):
    return sum(diario.to_float(diario.col(row, column)) or 0 for row in rows)


def weighted_margin(rows):
    weighted_total = 0
    revenue_total = 0
    margins = []
    for row in rows:
        revenue = diario.to_float(diario.col(row, "Faturamento Dia (R$)")) or 0
        margin = diario.to_float(diario.col(row, "MARGEM"))
        if margin is None:
            continue
        margins.append(margin)
        if revenue > 0:
            weighted_total += revenue * margin
            revenue_total += revenue
    if revenue_total > 0:
        return weighted_total / revenue_total
    if margins:
        return statistics.mean(margins)
    return None


def aggregate_period(rows):
    revenue = sum_values(rows, "Faturamento Dia (R$)")
    sales = sum_values(rows, "Quantidade de Vendas")
    visits = sum_values(rows, "Nº de Visitas")
    full_revenue = sum_values(rows, "FULL")
    ticket = revenue / sales if sales else None
    conversion = sales / visits if visits else None
    margin = weighted_margin(rows)

    by_marketplace = defaultdict(lambda: {"revenue": 0, "sales": 0, "visits": 0})
    for row in rows:
        marketplace = str(diario.col(row, "Marketplace") or "Sem marketplace").strip()
        by_marketplace[marketplace]["revenue"] += diario.to_float(diario.col(row, "Faturamento Dia (R$)")) or 0
        by_marketplace[marketplace]["sales"] += diario.to_float(diario.col(row, "Quantidade de Vendas")) or 0
        by_marketplace[marketplace]["visits"] += diario.to_float(diario.col(row, "Nº de Visitas")) or 0

    return {
        "revenue": revenue,
        "sales": sales,
        "visits": visits,
        "ticket": ticket,
        "conversion": conversion,
        "margin": margin,
        "full_share": full_revenue / revenue if revenue else None,
        "by_marketplace": by_marketplace,
    }


def variation(current, previous):
    if current is None or previous in (None, 0):
        return None
    return current / previous - 1


def variation_label(value):
    if value is None:
        return "-"
    prefix = "+" if value > 0 else ""
    return prefix + diario.pct(value)


def day_label(serial):
    date = excel_serial_to_date(serial)
    if date is None:
        return str(serial)
    return date.strftime("%d/%m")


def build_daily_rows(grouped, dates):
    rows = []
    for date in dates:
        period = aggregate_period(grouped[date])
        rows.append(
            {
                "date": date,
                "label": day_label(date),
                "revenue": period["revenue"],
                "sales": period["sales"],
                "ticket": period["ticket"],
                "visits": period["visits"],
                "conversion": period["conversion"],
            }
        )
    return rows


def analyze_weekly(reader):
    daily = diario.sort_by_numeric_date(reader.table("Faturamento médio diário "), ["Data"])
    grouped = defaultdict(list)
    for row in daily:
        date = diario.col(row, "Data")
        if diario.to_float(date) is not None:
            grouped[date].append(row)

    dates = sorted(grouped, key=lambda item: diario.to_float(item) or 0)
    current_dates = dates[-7:]
    previous_dates = dates[-14:-7]
    current_rows = [row for date in current_dates for row in grouped[date]]
    previous_rows = [row for date in previous_dates for row in grouped[date]]

    current = aggregate_period(current_rows)
    previous = aggregate_period(previous_rows)
    daily_rows = build_daily_rows(grouped, current_dates)

    insights = []
    revenue_delta = variation(current["revenue"], previous["revenue"])
    conversion_delta = variation(current["conversion"], previous["conversion"])
    margin_delta = variation(current["margin"], previous["margin"])

    if revenue_delta is not None and revenue_delta < -0.08:
        insights.append(("Atenção", "Faturamento caiu contra os 7 dias anteriores", variation_label(revenue_delta)))
    elif revenue_delta is not None and revenue_delta > 0.08:
        insights.append(("Oportunidade", "Faturamento cresceu contra os 7 dias anteriores", variation_label(revenue_delta)))

    if conversion_delta is not None and conversion_delta < -0.08:
        insights.append(("Atenção", "Conversão perdeu força na semana", variation_label(conversion_delta)))

    if margin_delta is not None and margin_delta < -0.05:
        insights.append(("Atenção", "Margem média ficou abaixo da semana anterior", variation_label(margin_delta)))

    if not insights:
        insights.append(("Resumo", "Nenhum alerta crítico nos principais KPIs da semana", "OK"))

    return {
        "period": f"{day_label(current_dates[0])} a {day_label(current_dates[-1])}" if current_dates else "-",
        "current": current,
        "previous": previous,
        "daily_rows": daily_rows,
        "kpis": [
            ("Faturamento", diario.money(current["revenue"]), variation_label(revenue_delta)),
            ("Vendas", diario.number(current["sales"]), variation_label(variation(current["sales"], previous["sales"]))),
            ("Ticket médio", diario.money(current["ticket"]), variation_label(variation(current["ticket"], previous["ticket"]))),
            ("Conversão", diario.pct(current["conversion"]), variation_label(conversion_delta)),
            ("Visitas", diario.number(current["visits"]), variation_label(variation(current["visits"], previous["visits"]))),
            ("Margem", diario.pct(current["margin"]), variation_label(margin_delta)),
        ],
        "insights": insights,
        "generated_at": datetime.now().strftime("%d/%m/%Y %H:%M"),
    }


def render_rows(data):
    rows = []
    for item in data["daily_rows"]:
        rows.append(
            "<tr>"
            f"<td>{html.escape(item['label'])}</td>"
            f"<td>{diario.money(item['revenue'])}</td>"
            f"<td>{diario.number(item['sales'])}</td>"
            f"<td>{diario.money(item['ticket'])}</td>"
            f"<td>{diario.number(item['visits'])}</td>"
            f"<td>{diario.pct(item['conversion'])}</td>"
            "</tr>"
        )
    return "".join(rows) or "<tr><td colspan='6'>Sem dados</td></tr>"


def render_marketplaces(data):
    rows = []
    marketplaces = sorted(
        data["current"]["by_marketplace"].items(),
        key=lambda item: item[1]["revenue"],
        reverse=True,
    )
    for name, values in marketplaces:
        conversion = values["sales"] / values["visits"] if values["visits"] else None
        rows.append(
            "<tr>"
            f"<td>{html.escape(name)}</td>"
            f"<td>{diario.money(values['revenue'])}</td>"
            f"<td>{diario.number(values['sales'])}</td>"
            f"<td>{diario.number(values['visits'])}</td>"
            f"<td>{diario.pct(conversion)}</td>"
            "</tr>"
        )
    return "".join(rows) or "<tr><td colspan='5'>Sem dados</td></tr>"


def render_html(data, source):
    kpis = "".join(
        f"<article class='kpi'><span>{html.escape(name)}</span><strong>{value}</strong><small>vs. 7 dias anteriores: {delta}</small></article>"
        for name, value, delta in data["kpis"]
    )
    insights = "".join(
        f"<article class='insight'><span>{html.escape(kind)}</span><p>{html.escape(text)}</p><strong>{html.escape(metric)}</strong></article>"
        for kind, text, metric in data["insights"]
    )
    chart = diario.simple_line_svg([(row["label"], row["revenue"]) for row in data["daily_rows"]], color="#2563eb")
    source_name = html.escape(str(source))

    return f"""<!doctype html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>AutoDash - Semanal</title>
  <style>
    :root {{
      --bg: #f6f7f9;
      --panel: #ffffff;
      --text: #17202a;
      --muted: #617080;
      --line: #d9e0e7;
      --blue: #2563eb;
    }}
    * {{ box-sizing: border-box; }}
    body {{ margin: 0; font-family: Arial, Helvetica, sans-serif; background: var(--bg); color: var(--text); }}
    header {{ padding: 28px 32px 18px; border-bottom: 1px solid var(--line); background: #fff; }}
    header h1 {{ margin: 0 0 8px; font-size: 28px; }}
    header p {{ margin: 0; color: var(--muted); font-size: 14px; }}
    main {{ max-width: 1220px; margin: 0 auto; padding: 24px; }}
    .grid {{ display: grid; gap: 16px; }}
    .kpis {{ grid-template-columns: repeat(3, minmax(0, 1fr)); }}
    .two {{ grid-template-columns: repeat(2, minmax(0, 1fr)); margin-top: 16px; }}
    .kpi, section, .insight {{ background: var(--panel); border: 1px solid var(--line); border-radius: 8px; padding: 16px; }}
    .kpi span, .insight span {{ color: var(--muted); font-size: 12px; text-transform: uppercase; font-weight: 700; }}
    .kpi strong {{ display: block; margin-top: 10px; font-size: 26px; }}
    .kpi small {{ display: block; margin-top: 8px; color: var(--muted); }}
    h2 {{ margin: 0 0 14px; font-size: 18px; }}
    .insights {{ grid-template-columns: repeat(3, minmax(0, 1fr)); margin: 16px 0; }}
    .insight p {{ margin: 8px 0; line-height: 1.45; }}
    .insight strong {{ font-size: 18px; }}
    svg {{ width: 100%; height: auto; display: block; }}
    .grid line, .grid {{ stroke: #e5eaf0; stroke-width: 1; }}
    .axis, .bar-label, .bar-value {{ fill: #64748b; font-size: 12px; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 14px; }}
    th, td {{ padding: 10px 8px; border-bottom: 1px solid var(--line); text-align: left; }}
    th {{ color: var(--muted); font-size: 12px; text-transform: uppercase; }}
    .empty {{ padding: 42px; color: var(--muted); text-align: center; }}
    footer {{ color: var(--muted); font-size: 12px; padding: 8px 0 28px; }}
    @media (max-width: 900px) {{
      main {{ padding: 16px; }}
      .kpis, .two, .insights {{ grid-template-columns: 1fr; }}
      header {{ padding: 22px 18px; }}
    }}
  </style>
</head>
<body>
  <header>
    <h1>AutoDash - Semanal</h1>
    <p>Resumo dos últimos 7 dias: {html.escape(data["period"])} | Gerado em {data["generated_at"]}</p>
    <p>Fonte: {source_name}</p>
  </header>
  <main>
    <div class="grid kpis">{kpis}</div>
    <div class="grid insights">{insights}</div>
    <div class="grid two">
      <section>
        <h2>Faturamento nos últimos 7 dias</h2>
        {chart}
      </section>
      <section>
        <h2>Resumo por marketplace</h2>
        <table>
          <thead><tr><th>Marketplace</th><th>Faturamento</th><th>Vendas</th><th>Visitas</th><th>Conversão</th></tr></thead>
          <tbody>{render_marketplaces(data)}</tbody>
        </table>
      </section>
    </div>
    <section style="margin-top:16px">
      <h2>Detalhe diário</h2>
      <table>
        <thead><tr><th>Dia</th><th>Faturamento</th><th>Vendas</th><th>Ticket médio</th><th>Visitas</th><th>Conversão</th></tr></thead>
        <tbody>{render_rows(data)}</tbody>
      </table>
    </section>
    <footer>Arquivo fixo para envio semanal via Power Automate: dashboard_semanal.html</footer>
  </main>
</body>
</html>"""


def main():
    parser = argparse.ArgumentParser(description="AutoDash - Semanal: gera resumo HTML dos últimos 7 dias.")
    parser.add_argument("--input", default=DEFAULT_EXCEL, help="Caminho da planilha .xlsx")
    parser.add_argument("--output", default="dashboard_semanal.html", help="Arquivo HTML fixo de saída")
    args = parser.parse_args()

    source = Path(args.input)
    if not source.exists():
        raise SystemExit(f"Arquivo não encontrado: {source}")

    reader = diario.XlsxReader(source)
    data = analyze_weekly(reader)
    output = Path(args.output)
    if not output.is_absolute():
        output = BASE_DIR / output
    output.write_text(render_html(data, source), encoding="utf-8")
    print(f"AutoDash - Semanal gerado: {output}")


if __name__ == "__main__":
    main()
