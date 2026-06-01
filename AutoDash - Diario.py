import argparse
import html
import math
import re
import statistics
import zipfile
from datetime import datetime, timedelta
from pathlib import Path
import xml.etree.ElementTree as ET


DEFAULT_EXCEL = (
    r"C:\Users\smart\Grupo Ale Imports\Comercial - Documentos\Comercial"
    r"\Acompanhamento BI\CONTA 1 - Analise BI - Curva ABC.xlsx"
)
DEFAULT_EXCELS = [
    DEFAULT_EXCEL,
    (
        r"C:\Users\smart\Grupo Ale Imports\Comercial - Documentos\Comercial"
        r"\Acompanhamento BI\CONTA 2 - Analise BI - Curva ABC.xlsx"
    ),
]

NS = {
    "a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def normalize(text):
    text = str(text or "").strip().upper()
    repl = str.maketrans("ÁÀÃÂÉÊÍÓÔÕÚÜÇºª", "AAAAEEIOOOUUCOA")
    text = text.translate(repl)
    return re.sub(r"[^A-Z0-9]+", "", text)


def money(value):
    value = to_float(value)
    if value is None:
        return "-"
    return "R$ " + f"{value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def number(value, digits=0):
    value = to_float(value)
    if value is None:
        return "-"
    return f"{value:,.{digits}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def pct(value):
    value = to_float(value)
    if value is None:
        return "-"
    return f"{value * 100:.1f}%".replace(".", ",")


def to_float(value):
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        if math.isnan(value):
            return None
        return float(value)
    text = str(value).strip()
    if not text or text == "-":
        return None
    text = text.replace("R$", "").replace("%", "").strip()
    if "," in text and "." in text:
        text = text.replace(".", "").replace(",", ".")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def excel_date(value):
    value = to_float(value)
    if value is None:
        return ""
    try:
        return (datetime(1899, 12, 30) + timedelta(days=int(value))).strftime("%d/%m/%Y")
    except Exception:
        return ""


def col(row, *names):
    wanted = {normalize(n) for n in names}
    for key, value in row.items():
        if normalize(key) in wanted:
            return value
    return ""


class XlsxReader:
    def __init__(self, path):
        self.path = Path(path)
        self.zip = zipfile.ZipFile(self.path)
        self.shared_strings = self._load_shared_strings()
        self.sheets = self._load_sheets()

    def _load_shared_strings(self):
        if "xl/sharedStrings.xml" not in self.zip.namelist():
            return []
        root = ET.fromstring(self.zip.read("xl/sharedStrings.xml"))
        values = []
        for item in root.findall("a:si", NS):
            values.append("".join(t.text or "" for t in item.findall(".//a:t", NS)))
        return values

    def _load_sheets(self):
        workbook = ET.fromstring(self.zip.read("xl/workbook.xml"))
        rels = ET.fromstring(self.zip.read("xl/_rels/workbook.xml.rels"))
        rel_map = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
        sheets = {}
        for sheet in workbook.find("a:sheets", NS):
            rid = sheet.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
            sheets[sheet.attrib["name"]] = "xl/" + rel_map[rid]
        return sheets

    def _cell_value(self, cell):
        value = cell.find("a:v", NS)
        if value is None:
            inline = cell.find("a:is/a:t", NS)
            return inline.text if inline is not None else ""
        raw = value.text or ""
        if cell.attrib.get("t") == "s":
            idx = int(raw)
            return self.shared_strings[idx] if idx < len(self.shared_strings) else raw
        if cell.attrib.get("t") == "b":
            return "TRUE" if raw == "1" else "FALSE"
        return raw

    @staticmethod
    def _col_number(ref):
        match = re.match(r"([A-Z]+)", ref)
        total = 0
        for char in match.group(1):
            total = total * 26 + ord(char) - 64
        return total

    def rows(self, sheet_name):
        if sheet_name not in self.sheets:
            return []
        root = ET.fromstring(self.zip.read(self.sheets[sheet_name]))
        output = []
        for row in root.findall("a:sheetData/a:row", NS):
            cells = {}
            for cell in row.findall("a:c", NS):
                cells[self._col_number(cell.attrib["r"])] = self._cell_value(cell)
            if cells:
                last = max(cells)
                output.append([cells.get(i, "") for i in range(1, last + 1)])
        return output

    def table(self, sheet_name):
        rows = self.rows(sheet_name)
        if not rows:
            return []
        header_idx = 0
        for idx, row in enumerate(rows[:12]):
            filled = [x for x in row if str(x).strip()]
            if len(filled) >= 3:
                header_idx = idx
                break
        headers = [str(x).strip() or f"COLUNA_{i+1}" for i, x in enumerate(rows[header_idx])]
        seen = {}
        clean_headers = []
        for header in headers:
            key = header
            seen[key] = seen.get(key, 0) + 1
            clean_headers.append(key if seen[key] == 1 else f"{key}_{seen[key]}")
        records = []
        for raw in rows[header_idx + 1 :]:
            record = {clean_headers[i]: raw[i] if i < len(raw) else "" for i in range(len(clean_headers))}
            if any(str(v).strip() for v in record.values()):
                records.append(record)
        return records


def sort_by_numeric_date(records, date_names):
    def key(row):
        for name in date_names:
            value = to_float(col(row, name))
            if value is not None:
                return value
        return -1

    return sorted(records, key=key)


def simple_line_svg(points, width=740, height=220, color="#2563eb"):
    nums = [to_float(v) for _, v in points]
    nums = [v for v in nums if v is not None]
    if len(nums) < 2:
        return "<div class='empty'>Dados insuficientes</div>"
    labels = [str(label) for label, value in points if to_float(value) is not None]
    values = [to_float(value) for label, value in points if to_float(value) is not None]
    min_v, max_v = min(values), max(values)
    if min_v == max_v:
        max_v += 1
    pad = 24
    coords = []
    for idx, value in enumerate(values):
        x = pad + idx * ((width - pad * 2) / max(1, len(values) - 1))
        y = height - pad - ((value - min_v) / (max_v - min_v)) * (height - pad * 2)
        coords.append((x, y))
    poly = " ".join(f"{x:.1f},{y:.1f}" for x, y in coords)
    grid = "".join(
        f"<line x1='{pad}' x2='{width-pad}' y1='{y}' y2='{y}' class='grid'/>"
        for y in [pad, height / 2, height - pad]
    )
    dots = "".join(f"<circle cx='{x:.1f}' cy='{y:.1f}' r='3.5'/>" for x, y in coords)
    first_label = html.escape(labels[0])
    last_label = html.escape(labels[-1])
    return f"""
    <svg viewBox="0 0 {width} {height}" role="img">
      {grid}
      <polyline points="{poly}" fill="none" stroke="{color}" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/>
      <g fill="{color}">{dots}</g>
      <text x="{pad}" y="{height-4}" class="axis">{first_label}</text>
      <text x="{width-pad}" y="{height-4}" class="axis" text-anchor="end">{last_label}</text>
    </svg>"""


def bar_svg(items, width=740, height=260, color="#0f766e"):
    data = [(str(label), to_float(value) or 0) for label, value in items if to_float(value) is not None]
    data = data[:10]
    if not data:
        return "<div class='empty'>Dados insuficientes</div>"
    max_v = max(v for _, v in data) or 1
    row_h = height / len(data)
    bars = []
    for i, (label, value) in enumerate(data):
        y = i * row_h + 8
        bar_w = (width - 220) * value / max_v
        bars.append(
            f"<text x='0' y='{y+16:.1f}' class='bar-label'>{html.escape(label[:24])}</text>"
            f"<rect x='190' y='{y:.1f}' width='{bar_w:.1f}' height='{max(8,row_h-14):.1f}' rx='4' fill='{color}'/>"
            f"<text x='{195+bar_w:.1f}' y='{y+16:.1f}' class='bar-value'>{money(value)}</text>"
        )
    return f"<svg viewBox='0 0 {width} {height}' role='img'>{''.join(bars)}</svg>"


def top_rows(records, value_name, label_name, limit=8):
    rows = []
    for row in records:
        value = to_float(col(row, value_name))
        label = col(row, label_name)
        if value is not None and label:
            rows.append((label, value))
    return sorted(rows, key=lambda item: item[1], reverse=True)[:limit]


def add_insight(items, kind, title, text, metric=""):
    items.append({"kind": kind, "title": title, "text": text, "metric": metric})


def sheet_matches(name, *patterns):
    normalized_name = normalize(name)
    return all(normalize(pattern) in normalized_name for pattern in patterns)


def tables_by_sheet(reader):
    return {sheet: reader.table(sheet) for sheet in reader.sheets}


def matching_rows(tables, *patterns):
    rows = []
    for sheet, sheet_rows in tables.items():
        if sheet_matches(sheet, *patterns):
            rows.extend(sheet_rows)
    return rows


def latest_rows_by_sheet(tables, date_names, *patterns):
    latest = []
    for sheet, rows in tables.items():
        if not sheet_matches(sheet, *patterns):
            continue
        sorted_rows = sort_by_numeric_date(rows, date_names)
        if sorted_rows:
            row = dict(sorted_rows[-1])
            row["_sheet"] = sheet
            latest.append(row)
    return latest


def row_number(row, *names):
    return to_float(col(row, *names)) or 0


def weighted_average(rows, value_names, weight_names):
    total_weight = 0
    total_value = 0
    values = []
    for row in rows:
        value = to_float(col(row, *value_names))
        if value is None:
            continue
        values.append(value)
        weight = to_float(col(row, *weight_names)) or 0
        if weight > 0:
            total_value += value * weight
            total_weight += weight
    if total_weight > 0:
        return total_value / total_weight
    if values:
        return statistics.mean(values)
    return None


def account_label(path):
    match = re.search(r"CONTA\s*(\d+)", Path(path).name, re.I)
    return f"Conta {match.group(1)}" if match else Path(path).stem


def analyze_account(path):
    reader = XlsxReader(path)
    tables = tables_by_sheet(reader)

    monthly_rows = latest_rows_by_sheet(tables, ["PERIODO"], "Performance", "Mensal")
    daily_rows = matching_rows(tables, "Faturamento", "Diario")
    daily_rows = sort_by_numeric_date(daily_rows, ["Data"])
    ad_rows = matching_rows(tables, "Analise", "Anuncio")
    reputation_rows = latest_rows_by_sheet(tables, ["DATA"], "Reputacao")

    fat_bruto = sum(row_number(row, "FATURAMENTO BRUTO", "FATURAMENTO  BRUTO", "VENDAS BRUTAS") for row in monthly_rows)
    fat_liq = sum(row_number(row, "FAT LIQUIDO", "FATURAMENTO LIQUIDO") for row in monthly_rows)
    sales = sum(row_number(row, "Nº VENDAS", "N VENDAS", "QTDE DE VENDAS") for row in monthly_rows)
    ticket = fat_liq / sales if sales else weighted_average(monthly_rows, ["TICKET MÉDIO CONTA", "TICKET MEDIO CONTA", "TICKET MÉDIO"], ["Nº VENDAS", "QTDE DE VENDAS"])
    margin = weighted_average(monthly_rows, ["MARGEM DE CONTRIBUIÇÃO", "MARGEM DE CONTRIBUICAO", "MARGEM"], ["FAT LIQUIDO", "FATURAMENTO LIQUIDO"])

    latest_periods = [excel_date(col(row, "PERIODO")) or str(col(row, "PERIODO")) for row in monthly_rows]
    daily_points = []
    for row in daily_rows[-30:]:
        daily_points.append((excel_date(col(row, "Data")) or str(col(row, "Data")), col(row, "Faturamento Dia (R$)")))

    return {
        "label": account_label(path),
        "path": Path(path),
        "tables_read": len(tables),
        "sheet_names": list(tables.keys()),
        "latest_period": ", ".join(p for p in latest_periods if p) or "-",
        "monthly_rows": monthly_rows,
        "daily_rows": daily_rows,
        "ad_rows": ad_rows,
        "reputation_rows": reputation_rows,
        "fat_bruto": fat_bruto,
        "fat_liq": fat_liq,
        "sales": sales,
        "ticket": ticket,
        "margin": margin,
        "daily_points": daily_points,
    }


def daily_totals(accounts, offset=0, window=7):
    rows = []
    for account in accounts:
        rows.extend(account["daily_rows"])
    rows = sort_by_numeric_date(rows, ["Data"])
    if not rows:
        return {"revenue": 0, "sales": 0, "ticket": None, "margin": None}
    selected = rows[-window - offset : len(rows) - offset if offset else None]
    revenue = sum(row_number(row, "Faturamento Dia (R$)") for row in selected)
    sales = sum(row_number(row, "Quantidade de Vendas") for row in selected)
    ticket = revenue / sales if sales else None
    margin = weighted_average(selected, ["MARGEM"], ["Faturamento Dia (R$)"])
    return {"revenue": revenue, "sales": sales, "ticket": ticket, "margin": margin}


def variation(current, previous):
    if current is None or previous in (None, 0):
        return None
    return current / previous - 1


def variation_text(value):
    if value is None:
        return "-"
    prefix = "+" if value > 0 else ""
    return prefix + pct(value)


def build_insights(accounts, totals, last7, previous7):
    insights = []
    revenue_delta = variation(last7["revenue"], previous7["revenue"])
    ticket_delta = variation(last7["ticket"], previous7["ticket"])
    margin_delta = variation(last7["margin"], previous7["margin"])

    if revenue_delta is not None and revenue_delta < -0.08:
        add_insight(insights, "risk", "Faturamento recente em queda", "Os últimos 7 dias ficaram abaixo dos 7 dias anteriores no consolidado das contas.", variation_text(revenue_delta))
    elif revenue_delta is not None and revenue_delta > 0.08:
        add_insight(insights, "opportunity", "Faturamento recente em alta", "Os últimos 7 dias superaram os 7 dias anteriores no consolidado das contas.", variation_text(revenue_delta))

    if ticket_delta is not None and ticket_delta < -0.05:
        add_insight(insights, "risk", "Ticket médio pressionado", "O ticket médio recente caiu contra a semana anterior. Vale revisar mix de produtos, promoções e descontos.", variation_text(ticket_delta))

    if margin_delta is not None and margin_delta < -0.04:
        add_insight(insights, "risk", "Margem de contribuição em queda", "A margem recente ficou abaixo do período anterior. Revisar CMV, preço e campanhas dos itens de maior faturamento.", variation_text(margin_delta))
    elif totals["margin"] is not None and totals["margin"] >= 0.30:
        add_insight(insights, "opportunity", "Margem consolidada saudável", "A margem de contribuição consolidada está acima de 30% no último período mensal lançado.", pct(totals["margin"]))

    low_margin_ads = []
    low_conversion_ads = []
    for account in accounts:
        for row in account["ad_rows"]:
            product = col(row, "ID PRODUTO", "MLB")
            margin = to_float(col(row, "MARGEM SECONDS"))
            visits = to_float(col(row, "VISITAS"))
            conv = to_float(col(row, "TAXA CONVERSÃO"))
            if product and margin is not None and margin < 15:
                low_margin_ads.append((account["label"], product, margin))
            if product and visits is not None and visits >= 50 and conv is not None and conv < 0.03:
                low_conversion_ads.append((account["label"], product, conv))

    if low_margin_ads:
        add_insight(
            insights,
            "risk",
            "Anúncios com margem baixa",
            f"{len(low_margin_ads)} anúncios aparecem com margem abaixo de 15% nas abas de análise.",
            ", ".join(f"{acc}: {prod}" for acc, prod, _ in low_margin_ads[:4]),
        )
    if low_conversion_ads:
        add_insight(
            insights,
            "risk",
            "Tráfego com baixa conversão",
            f"{len(low_conversion_ads)} anúncios têm visitas relevantes e conversão abaixo de 3%.",
            ", ".join(f"{acc}: {prod}" for acc, prod, _ in low_conversion_ads[:4]),
        )

    if len(accounts) >= 2 and totals["fat_liq"] > 0:
        leader = max(accounts, key=lambda account: account["fat_liq"])
        share = leader["fat_liq"] / totals["fat_liq"]
        if share > 0.65:
            add_insight(insights, "risk", "Receita concentrada em uma conta", f"{leader['label']} concentra a maior parte do faturamento líquido consolidado.", pct(share))

    if not insights:
        add_insight(insights, "neutral", "Sem alerta crítico nos KPIs principais", "Os principais indicadores consolidados não passaram dos limites de alerta desta versão.", "")
    return insights


def analyze(sources):
    accounts = [analyze_account(source) for source in sources]
    fat_bruto = sum(account["fat_bruto"] for account in accounts)
    fat_liq = sum(account["fat_liq"] for account in accounts)
    sales = sum(account["sales"] for account in accounts)
    ticket = fat_liq / sales if sales else None
    margin = weighted_average(accounts, ["margin"], ["fat_liq"])
    totals = {"fat_bruto": fat_bruto, "fat_liq": fat_liq, "sales": sales, "ticket": ticket, "margin": margin}
    last7 = daily_totals(accounts, offset=0)
    previous7 = daily_totals(accounts, offset=7)

    combined_daily = {}
    for account in accounts:
        for row in account["daily_rows"][-30:]:
            label = excel_date(col(row, "Data")) or str(col(row, "Data"))
            combined_daily[label] = combined_daily.get(label, 0) + row_number(row, "Faturamento Dia (R$)")

    return {
        "accounts": accounts,
        "totals": totals,
        "last7": last7,
        "previous7": previous7,
        "kpis": [
            ("Faturamento bruto", money(fat_bruto), "Último período lançado"),
            ("Faturamento líquido", money(fat_liq), "Último período lançado"),
            ("Vendas", number(sales), "Último período lançado"),
            ("Ticket médio", money(ticket), "Faturamento líquido / vendas"),
            ("Margem contribuição", pct(margin), "Média ponderada por faturamento"),
        ],
        "insights": build_insights(accounts, totals, last7, previous7),
        "daily_chart": simple_line_svg(list(combined_daily.items()), color="#2563eb"),
        "generated_at": datetime.now().strftime("%d/%m/%Y %H:%M"),
    }


def render_html(data, source):
    def insight_card(item):
        label = {"risk": "Risco", "opportunity": "Oportunidade", "neutral": "Observação"}.get(item["kind"], "Insight")
        return f"""
        <article class="insight {item['kind']}">
          <div class="tag">{label}</div>
          <h3>{html.escape(item['title'])}</h3>
          <p>{html.escape(item['text'])}</p>
          <strong>{html.escape(item['metric'])}</strong>
        </article>"""

    def account_rows():
        rows = []
        for account in data["accounts"]:
            rows.append(
                "<tr>"
                f"<td>{html.escape(account['label'])}</td>"
                f"<td>{html.escape(account['latest_period'])}</td>"
                f"<td>{money(account['fat_bruto'])}</td>"
                f"<td>{money(account['fat_liq'])}</td>"
                f"<td>{number(account['sales'])}</td>"
                f"<td>{money(account['ticket'])}</td>"
                f"<td>{pct(account['margin'])}</td>"
                f"<td>{number(account['tables_read'])}</td>"
                "</tr>"
            )
        return "".join(rows) or "<tr><td colspan='8'>Sem dados</td></tr>"

    def recent_rows():
        rows = [
            ("Últimos 7 dias", data["last7"]),
            ("7 dias anteriores", data["previous7"]),
        ]
        return "".join(
            "<tr>"
            f"<td>{label}</td>"
            f"<td>{money(values['revenue'])}</td>"
            f"<td>{number(values['sales'])}</td>"
            f"<td>{money(values['ticket'])}</td>"
            f"<td>{pct(values['margin'])}</td>"
            "</tr>"
            for label, values in rows
        )

    kpis = "".join(
        f"<article class='kpi'><span>{html.escape(name)}</span><strong>{value}</strong><small>{html.escape(context)}</small></article>"
        for name, value, context in data["kpis"]
    )

    insights = "".join(insight_card(item) for item in data["insights"])
    source_name = html.escape(" | ".join(str(item["path"]) for item in data["accounts"]))

    return f"""<!doctype html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>AutoDash - Diario</title>
  <style>
    :root {{
      --bg: #f6f7f9;
      --panel: #ffffff;
      --text: #17202a;
      --muted: #617080;
      --line: #d9e0e7;
      --risk: #b42318;
      --risk-bg: #fff1f0;
      --opp: #067647;
      --opp-bg: #ecfdf3;
      --blue: #2563eb;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: Arial, Helvetica, sans-serif;
      background: var(--bg);
      color: var(--text);
    }}
    header {{
      padding: 28px 32px 18px;
      border-bottom: 1px solid var(--line);
      background: #fff;
    }}
    header h1 {{ margin: 0 0 8px; font-size: 28px; letter-spacing: 0; }}
    header p {{ margin: 0; color: var(--muted); font-size: 14px; }}
    main {{ max-width: 1220px; margin: 0 auto; padding: 24px; }}
    .grid {{ display: grid; gap: 16px; }}
    .kpis {{ grid-template-columns: repeat(5, minmax(0, 1fr)); }}
    .two {{ grid-template-columns: repeat(2, minmax(0, 1fr)); margin-top: 16px; }}
    .kpi, section, .insight {{
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 16px;
    }}
    .kpi span, .tag {{ color: var(--muted); font-size: 12px; text-transform: uppercase; font-weight: 700; }}
    .kpi strong {{ display: block; margin-top: 10px; font-size: 26px; }}
    .kpi small {{ display: block; margin-top: 8px; color: var(--muted); }}
    h2 {{ margin: 0 0 14px; font-size: 18px; }}
    h3 {{ margin: 8px 0; font-size: 16px; }}
    p {{ line-height: 1.45; }}
    .insights {{ grid-template-columns: repeat(3, minmax(0, 1fr)); margin: 16px 0; }}
    .insight p {{ margin-bottom: 12px; color: #334155; }}
    .insight strong {{ color: #0f172a; font-size: 13px; }}
    .insight.risk {{ background: var(--risk-bg); border-color: #ffd0cb; }}
    .insight.risk .tag {{ color: var(--risk); }}
    .insight.opportunity {{ background: var(--opp-bg); border-color: #b7f0cc; }}
    .insight.opportunity .tag {{ color: var(--opp); }}
    svg {{ width: 100%; height: auto; display: block; }}
    .grid line, .grid {{ stroke: #e5eaf0; stroke-width: 1; }}
    .axis, .bar-label, .bar-value {{ fill: #64748b; font-size: 12px; }}
    .bar-value {{ fill: #1f2937; }}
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
    <h1>AutoDash - Diario</h1>
    <p>Gerado em {data["generated_at"]} a partir de: {source_name}</p>
  </header>
  <main>
    <div class="grid kpis">{kpis}</div>
    <div class="grid insights">{insights}</div>
    <div class="grid two">
      <section>
        <h2>Faturamento diário consolidado</h2>
        {data["daily_chart"]}
      </section>
      <section>
        <h2>Comparativo recente</h2>
        <table>
          <thead><tr><th>Período</th><th>Faturamento</th><th>Vendas</th><th>Ticket médio</th><th>Margem</th></tr></thead>
          <tbody>{recent_rows()}</tbody>
        </table>
      </section>
    </div>
    <section style="margin-top:16px">
      <h2>Resumo por conta</h2>
      <table>
        <thead><tr><th>Conta</th><th>Último período</th><th>Fat. bruto</th><th>Fat. líquido</th><th>Vendas</th><th>Ticket médio</th><th>Margem</th><th>Abas lidas</th></tr></thead>
        <tbody>{account_rows()}</tbody>
      </table>
    </section>
    <footer>AutoDash diário: leitura das planilhas Conta 1 e Conta 2, consolidação dos principais KPIs e geração de insights.</footer>
  </main>
</body>
</html>"""


def main():
    parser = argparse.ArgumentParser(description="AutoDash - Diario: gera dashboard HTML consolidado das contas.")
    parser.add_argument("--input", action="append", dest="inputs", help="Caminho de uma planilha .xlsx. Pode ser usado mais de uma vez.")
    parser.add_argument("--output", default="DashBoard - Diario.html", help="Arquivo HTML de saída")
    args = parser.parse_args()

    sources = [Path(item) for item in (args.inputs or DEFAULT_EXCELS)]
    missing = [str(source) for source in sources if not source.exists()]
    if missing:
        raise SystemExit("Arquivo não encontrado: " + "; ".join(missing))

    data = analyze(sources)
    output = Path(args.output)
    if not output.is_absolute():
        output = Path(__file__).resolve().parent / output
    output.write_text(render_html(data, sources), encoding="utf-8")
    print(f"Dashboard gerado: {output}")


if __name__ == "__main__":
    main()
