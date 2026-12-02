"""
Atualiza o ficheiro dados.json usado pela app WACC.

Fontes:
  - Banco de Portugal (BPstat): taxa das OT a 10 anos, mensal (série 12099464)
  - Aswath Damodaran (NYU Stern):
      * betaEurope.xls  -> beta desalavancado por setor (Europa Ocidental)
      * ctryprem*.xlsx  -> prémio de risco de mercado (ERP) de Portugal, todas as versões encontradas

Corre localmente (python scripts/atualizar_dados.py) ou pelo GitHub Actions.
Dependências: xlrd, openpyxl
"""

import datetime as dt
import io
import json
import sys
import urllib.request
from pathlib import Path

import openpyxl
import xlrd

RAIZ = Path(__file__).resolve().parent.parent
DESTINO = RAIZ / "dados.json"

BASE_DAMODARAN = "https://pages.stern.nyu.edu/~adamodar/pc/datasets/"
URL_BPSTAT = ("https://bpstat.bportugal.pt/data/v1/domains/26/datasets/"
              "690b7b36fd36c0dbe249c48cbbc39524/?lang=PT&series_ids=12099464")
PAIS = "Portugal"

# Tradução fixa dos setores (evita as traduções automáticas estranhas do Excel)
SETORES_PT = {
    "Advertising": "Publicidade",
    "Aerospace/Defense": "Aeroespacial / Defesa",
    "Air Transport": "Transporte aéreo",
    "Apparel": "Vestuário",
    "Auto & Truck": "Automóveis e camiões",
    "Auto Parts": "Componentes automóveis",
    "Bank (Money Center)": "Banca (grandes bancos)",
    "Banks (Regional)": "Banca (regional)",
    "Beverage (Alcoholic)": "Bebidas (alcoólicas)",
    "Beverage (Soft)": "Bebidas (não alcoólicas)",
    "Broadcasting": "Rádio e televisão",
    "Brokerage & Investment Banking": "Corretagem e banca de investimento",
    "Building Materials": "Materiais de construção",
    "Business & Consumer Services": "Serviços a empresas e consumidores",
    "Cable TV": "Televisão por cabo",
    "Chemical (Basic)": "Química (básica)",
    "Chemical (Diversified)": "Química (diversificada)",
    "Chemical (Specialty)": "Química (especialidades)",
    "Coal & Related Energy": "Carvão e energia relacionada",
    "Computer Services": "Serviços informáticos",
    "Computers/Peripherals": "Computadores / periféricos",
    "Construction Supplies": "Fornecimentos para construção",
    "Diversified": "Diversificado",
    "Drugs (Biotechnology)": "Farmacêutica (biotecnologia)",
    "Drugs (Pharmaceutical)": "Farmacêutica",
    "Education": "Educação",
    "Electrical Equipment": "Equipamento elétrico",
    "Electronics (Consumer & Office)": "Eletrónica (consumo e escritório)",
    "Electronics (General)": "Eletrónica (geral)",
    "Engineering/Construction": "Engenharia / construção",
    "Entertainment": "Entretenimento",
    "Environmental & Waste Services": "Ambiente e gestão de resíduos",
    "Farming/Agriculture": "Agricultura",
    "Financial Svcs. (Non-bank & Insurance)": "Serviços financeiros (não bancários)",
    "Food Processing": "Indústria alimentar",
    "Food Wholesalers": "Distribuição alimentar (grossista)",
    "Furn/Home Furnishings": "Mobiliário e decoração",
    "Green & Renewable Energy": "Energias renováveis",
    "Healthcare Products": "Produtos de saúde",
    "Healthcare Support Services": "Serviços de apoio à saúde",
    "Heathcare Information and Technology": "Tecnologias de informação na saúde",
    "Homebuilding": "Construção de habitação",
    "Hospitals/Healthcare Facilities": "Hospitais / unidades de saúde",
    "Hotel/Gaming": "Hotelaria / jogo",
    "Household Products": "Produtos para o lar",
    "Information Services": "Serviços de informação",
    "Insurance (General)": "Seguros (geral)",
    "Insurance (Life)": "Seguros (vida)",
    "Insurance (Prop/Cas.)": "Seguros (não vida)",
    "Investments & Asset Management": "Investimentos e gestão de ativos",
    "Machinery": "Maquinaria",
    "Metals & Mining": "Metais e mineração",
    "Office Equipment & Services": "Equipamento e serviços de escritório",
    "Oil/Gas (Integrated)": "Petróleo e gás (integrado)",
    "Oil/Gas (Production and Exploration)": "Petróleo e gás (exploração e produção)",
    "Oil/Gas Distribution": "Petróleo e gás (distribuição)",
    "Oilfield Svcs/Equip.": "Serviços e equipamento petrolífero",
    "Packaging & Container": "Embalagens",
    "Paper/Forest Products": "Papel e produtos florestais",
    "Power": "Energia elétrica",
    "Precious Metals": "Metais preciosos",
    "Publishing & Newspapers": "Edição e jornais",
    "R.E.I.T.": "Fundos imobiliários (REIT)",
    "Real Estate (Development)": "Imobiliário (promoção)",
    "Real Estate (General/Diversified)": "Imobiliário (geral)",
    "Real Estate (Operations & Services)": "Imobiliário (gestão e serviços)",
    "Recreation": "Lazer",
    "Reinsurance": "Resseguros",
    "Restaurant/Dining": "Restauração",
    "Retail (Automotive)": "Retalho (automóvel)",
    "Retail (Building Supply)": "Retalho (bricolage e construção)",
    "Retail (Distributors)": "Retalho (distribuidores)",
    "Retail (General)": "Retalho (geral)",
    "Retail (Grocery and Food)": "Retalho (alimentar)",
    "Retail (REITs)": "Retalho (fundos imobiliários)",
    "Retail (Special Lines)": "Retalho (especializado)",
    "Rubber& Tires": "Borracha e pneus",
    "Semiconductor": "Semicondutores",
    "Semiconductor Equip": "Equipamento para semicondutores",
    "Shipbuilding & Marine": "Construção naval e marítimo",
    "Shoe": "Calçado",
    "Software (Entertainment)": "Software (entretenimento)",
    "Software (Internet)": "Software (internet)",
    "Software (System & Application)": "Software (sistemas e aplicações)",
    "Steel": "Siderurgia",
    "Telecom (Wireless)": "Telecomunicações (móveis)",
    "Telecom. Equipment": "Equipamento de telecomunicações",
    "Telecom. Services": "Serviços de telecomunicações",
    "Tobacco": "Tabaco",
    "Transportation": "Transportes",
    "Transportation (Railroads)": "Transporte ferroviário",
    "Trucking": "Transporte rodoviário de mercadorias",
    "Utility (General)": "Utilities (geral)",
    "Utility (Water)": "Utilities (água)",
    "Grand Total": "Total do mercado",
    "Total Market (without financials)": "Total do mercado (sem financeiras)",
}

MESES = ["Jan", "Feb", "Mar", "Apr", "May", "June", "July", "Aug", "Sept", "Oct", "Nov", "Dec"]
# o Damodaran nem sempre escreve os meses da mesma forma
MESES_VARIANTES = {"June": ["June", "Jun"], "July": ["July", "Jul"], "Sept": ["Sept", "Sep"]}


def descarregar(url, obrigatorio=True):
    req = urllib.request.Request(url, headers={"User-Agent": "app-wacc/1.0"})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return r.read()
    except Exception as e:
        if obrigatorio:
            raise RuntimeError(f"Falha ao descarregar {url}: {e}") from e
        return None


def excel_data(valor, datemode=0):
    if isinstance(valor, (int, float)):
        return dt.datetime(*xlrd.xldate_as_tuple(valor, datemode)).date()
    if isinstance(valor, dt.datetime):
        return valor.date()
    return valor


# ------------------------------------------------------------------ Betas
def ler_betas():
    raw = descarregar(BASE_DAMODARAN + "betaEurope.xls")
    wb = xlrd.open_workbook(file_contents=raw)
    sh = wb.sheet_by_name("Industry Averages")
    data_atual = excel_data(sh.cell_value(0, 1), wb.datemode)

    # linha de cabeçalho = a que tem "Industry Name" na coluna A
    hdr = next(r for r in range(sh.nrows) if sh.cell_value(r, 0) == "Industry Name")
    cab = [str(int(c)) if isinstance(c, float) else str(c).strip() for c in sh.row_values(hdr)]
    i_unlev = cab.index("Unlevered beta")
    ano_atual = str(data_atual.year)
    # colunas de anos anteriores e média (ex.: "2022", "2023", ..., "Average: 2021-2026")
    hist = [(i, c) for i, c in enumerate(cab) if c.isdigit() or c.lower().startswith("average")]

    opcoes = [ano_atual] + [c for _, c in hist if c.isdigit()]
    opcoes = sorted(set(opcoes), reverse=True) + [c for _, c in hist if not c.isdigit()]

    setores = []
    for r in range(hdr + 1, sh.nrows):
        nome = str(sh.cell_value(r, 0)).strip()
        if not nome:
            continue
        valores = {ano_atual: sh.cell_value(r, i_unlev)}
        for i, c in hist:
            valores[c] = sh.cell_value(r, i)
        valores = {k: round(float(v), 6) for k, v in valores.items() if isinstance(v, (int, float))}
        setores.append({
            "en": nome,
            "pt": SETORES_PT.get(nome, nome),
            "n_empresas": int(sh.cell_value(r, 1)) if isinstance(sh.cell_value(r, 1), float) else None,
            "betas_u": valores,
        })
    return {
        "fonte": BASE_DAMODARAN + "betaEurope.xls",
        "regiao": "Europa Ocidental",
        "data_atualizacao": data_atual.isoformat(),
        "opcoes": opcoes,
        "setores": setores,
    }


# ------------------------------------------------------------------ ERP
def candidatos_erp(hoje):
    nomes = ["ctryprem.xlsx"]
    for delta in range(0, 30):  # últimos ~2,5 anos
        ano = hoje.year - (delta + 12 - hoje.month) // 12
        mes = (hoje.month - 1 - delta) % 12
        for m in MESES_VARIANTES.get(MESES[mes], [MESES[mes]]):
            nomes.append(f"ctryprem{m}{ano % 100:02d}.xlsx")
    vistos, out = set(), []
    for n in nomes:
        if n not in vistos:
            vistos.add(n)
            out.append(n)
    return out


def ler_erp_ficheiro(nome, raw):
    wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    ws = wb["ERPs by country"]
    data_upd, cab, linha = None, None, None
    mature = None
    for row in ws.iter_rows(values_only=True):
        if not row:
            continue
        a = row[0]
        if isinstance(a, str) and a.lower().startswith("date of update"):
            data_upd = excel_data(row[1])
        elif isinstance(a, str) and "mature equity market" in a.lower():
            mature = next((v for v in row[1:] if isinstance(v, (int, float))), None)
        elif a == "Country":
            cab = [str(c).strip() if c is not None else "" for c in row]
        elif cab and a == PAIS:
            linha = row
            break
    if not (cab and linha):
        return None
    g = lambda col: linha[cab.index(col)] if col in cab else None
    return {
        "ficheiro": nome,
        "url": BASE_DAMODARAN + nome,
        "data_atualizacao": data_upd.isoformat() if isinstance(data_upd, dt.date) else None,
        "erp_total": g("Total Equity Risk Premium"),
        "crp": g("Country Risk Premium"),
        "erp_maduro": mature,
        "rating": g("Moody's rating"),
    }


def ler_erps():
    versoes = []
    for nome in candidatos_erp(dt.date.today()):
        raw = descarregar(BASE_DAMODARAN + nome, obrigatorio=False)
        if not raw or raw[:2] != b"PK":
            continue
        try:
            v = ler_erp_ficheiro(nome, raw)
        except Exception as e:
            print(f"  aviso: não consegui ler {nome}: {e}", file=sys.stderr)
            continue
        if v and isinstance(v["erp_total"], (int, float)):
            versoes.append(v)
            print(f"  ERP {nome}: {v['erp_total']:.4%} (atualizado {v['data_atualizacao']})")
    if not versoes:
        raise RuntimeError("Nenhum ficheiro de ERP encontrado no site do Damodaran.")
    # mais recente primeiro; em caso de empate na data, o de nome com mês (versão intercalar) primeiro
    versoes.sort(key=lambda v: (v["data_atualizacao"] or "", v["ficheiro"] != "ctryprem.xlsx"), reverse=True)
    # remover duplicados (mesma data e mesmo valor)
    unicos, chaves = [], set()
    for v in versoes:
        k = (v["data_atualizacao"], round(v["erp_total"], 8))
        if k not in chaves:
            chaves.add(k)
            unicos.append(v)
    return {"pais": PAIS, "versoes": unicos}


# ------------------------------------------------------------------ OT 10 anos
def ler_ot10():
    js = json.loads(descarregar(URL_BPSTAT))
    datas = js["dimension"]["reference_date"]["category"]["index"]
    valores = js["value"]
    if isinstance(valores, dict):
        valores = [valores.get(str(i)) for i in range(len(datas))]
    serie = [{"data": d, "taxa": round(v / 100, 6)} for d, v in zip(datas, valores) if v is not None]
    serie.sort(key=lambda x: x["data"], reverse=True)
    return {"fonte": "Banco de Portugal – BPstat, série 12099464", "serie": serie}


def main():
    print("A ler OT 10 anos (Banco de Portugal)...")
    ot = ler_ot10()
    print(f"  {len(ot['serie'])} meses, último {ot['serie'][0]}")
    print("A ler betas (Damodaran)...")
    betas = ler_betas()
    print(f"  {len(betas['setores'])} setores, opções {betas['opcoes']}")
    print("A ler ERP (Damodaran)...")
    erp = ler_erps()

    dados = {
        "gerado_em": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"),
        "ot10": ot,
        "erp": erp,
        "betas": betas,
    }
    DESTINO.write_text(json.dumps(dados, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"Gravado {DESTINO}")


if __name__ == "__main__":
    main()
