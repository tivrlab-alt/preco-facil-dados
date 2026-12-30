"""Baixa a planilha semanal de postos da ANP e gera precos.json (GO e MT)."""
import io, json, re, sys, unicodedata, urllib.request
from datetime import datetime
from pathlib import Path
import openpyxl

PAGINA = ("https://www.gov.br/anp/pt-br/assuntos/precos-e-defesa-da-concorrencia/precos/"
          "levantamento-de-precos-de-combustiveis-ultimas-semanas-pesquisadas")
ESTADOS = {"GOIAS": "GO", "GO": "GO", "MATO GROSSO": "MT", "MT": "MT"}
SAIDA = Path("dados/precos.json")

def limpo(v):
    t = unicodedata.normalize("NFKD", str(v or "")).encode("ascii", "ignore").decode()
    return " ".join(t.upper().split())

def baixar(url):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 PrecoFacil"})
    with urllib.request.urlopen(req, timeout=120) as r:
        return r.read()

def link_mais_recente(html):
    links = re.findall(r'href="([^"]*revendas[^"]*\.xlsx)"', html, re.I)
    if not links:
        raise RuntimeError("Nenhum link de planilha por posto encontrado na pagina.")
    def data(u):
        d = re.findall(r"(20\d\d)[-_](\d\d)[-_](\d\d)", u.rsplit("/", 1)[-1])
        return max(d) if d else ("0",)
    return max(links, key=data)

def combustivel(p):
    p = limpo(p)
    if "ADITIVADA" in p and "GASOLINA" in p: return "gasolina_aditivada"
    if "GASOLINA" in p: return "gasolina_comum"
    if "ETANOL" in p: return "etanol"
    if "S10" in p.replace(" ", ""): return "diesel_s10"
    return None

def ler(conteudo):
    wb = openpyxl.load_workbook(io.BytesIO(conteudo), read_only=True, data_only=True)
    registros, col = [], None
    for linha in wb.worksheets[0].iter_rows(values_only=True):
        if col is None:
            nomes = [limpo(c) for c in linha]
            if "PRODUTO" in nomes and any("CNPJ" in n for n in nomes):
                def achar(*opcoes, obrigatorio=True):
                    for o in opcoes:
                        for i, n in enumerate(nomes):
                            if o in n: return i
                    if obrigatorio: raise RuntimeError(f"Coluna ausente: {opcoes}")
                col = {"cnpj": achar("CNPJ"), "razao": achar("RAZAO"),
                       "fantasia": achar("FANTASIA", obrigatorio=False),
                       "endereco": achar("ENDERECO"), "bairro": achar("BAIRRO"),
                       "cidade": achar("MUNICIPIO"), "uf": achar("ESTADO"),
                       "bandeira": achar("BANDEIRA"), "produto": achar("PRODUTO"),
                       "preco": achar("PRECO DE REVENDA", "VALOR DE VENDA"),
                       "data": achar("DATA")}
            continue
        def v(k): return linha[col[k]] if col[k] is not None else None
        uf, comb = ESTADOS.get(limpo(v("uf"))), combustivel(v("produto"))
        if not uf or not comb or v("preco") in (None, ""): continue
        preco = v("preco")
        preco = float(str(preco).replace(",", ".")) if isinstance(preco, str) else float(preco)
        data = v("data")
        if isinstance(data, datetime): data = data.strftime("%d/%m/%Y")
        registros.append({"uf": uf, "cidade": v("cidade"), "posto": v("fantasia") or v("razao"),
                          "cnpj": v("cnpj"), "endereco": v("endereco"), "bairro": v("bairro"),
                          "bandeira": v("bandeira"), "combustivel": comb,
                          "preco": round(preco, 3), "coleta": str(data)})
    if col is None:
        raise RuntimeError("Cabecalho nao encontrado: o formato da planilha mudou.")
    faltando = {"GO", "MT"} - {r["uf"] for r in registros}
    if faltando:
        raise RuntimeError(f"Sem dados para {faltando}; arquivo anterior mantido.")
    return registros

def main():
    if len(sys.argv) > 1:  # teste com arquivo baixado manualmente
        origem, conteudo = sys.argv[1], Path(sys.argv[1]).read_bytes()
    else:
        origem = link_mais_recente(baixar(PAGINA).decode("utf-8", "ignore"))
        conteudo = baixar(origem)
    registros = ler(conteudo)
    SAIDA.parent.mkdir(exist_ok=True)
    SAIDA.write_text(json.dumps({"fonte": "ANP", "arquivo": origem.rsplit("/", 1)[-1],
                     "precos": registros}, ensure_ascii=False), encoding="utf-8")
    print(f"{len(registros)} precos salvos em {SAIDA}")

if __name__ == "__main__":
    main()
