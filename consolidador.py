import os
import io
import csv
import glob
import shutil
from datetime import datetime
from dotenv import load_dotenv
import openpyxl
import xlrd
# ============================================================================
# CONFIGURACAO
# ============================================================================
load_dotenv()


def _env_obrigatoria(nome):
    valor = os.getenv(nome)
    if not valor:
        raise SystemExit(f"ERRO: variavel '{nome}' nao definida. "
                         f"Copie o .env.example para .env e preencha.")
    return valor


PASTA_ENTRADA = _env_obrigatoria("PASTA_ENTRADA")
ARQUIVO_SAIDA = _env_obrigatoria("ARQUIVO_SAIDA")
BUSCA_RECURSIVA = os.getenv("BUSCA_RECURSIVA", "true").strip().lower() in ("1", "true", "sim", "s")

NOME_EMPRESA_SIA = "-"

NOME_PASTA_OK = "processados"
NOME_PASTA_ERRO = "com_erros"
NOME_PASTA_MANUAL = "revisao_manual"
NOME_LOG_CSV = "_log_erros.csv"

LIMITE_LINHAS_POR_ARQUIVO = 1_000_000
MAX_OFFSET_COLUNAS = 3

# Carimbo de data/hora da execucao (evita sobrescrever saidas e logs anteriores)
CARIMBO = datetime.now().strftime("%Y%m%d_%H%M%S")

ASSINATURAS_INCOMPATIVEIS = [
    "tabela de dados operacionais",
    "cod. linha metroplan",
    "cód. linha metroplan",
    "horarios oficiais",
    "horários oficiais",
    "lugares ofertados",
]

# ============================================================================
# SCHEMA ALVO (30 colunas)
# ============================================================================
COLUNAS_ALVO = [
    "Ano", "Mês", "Nome Empresa SIA", "Código Empresa", "Número Linha", "Ramal",
    "Nome Linha", "Serviço", "Sentido", "Extensão Classe A", "Extensão Classe B",
    "Tarifa Máxima Comum", "Tarifa Máxima Escolar", "Lotação Média",
    "Extensão Percorrida Simples", "Extensão Percorrida Expressa",
    "Extensão Percorrida Deslocamento", "Viagens Realizadas Simples",
    "Viagens Realizadas Expressas", "Viagens Realizadas Deslocamentos",
    "Passageiros Transportados Comum", "Passageiros Transportados Escolar",
    "Passageiros Transportados Escolar Passe Livre", "Passageiros Transportados Isentos",
    "Passageiros Transportados Integração Rodoviária",
    "Passageiros Transportados Integração Ferroviária", "Receita Auferida Comum",
    "Receita Auferida Escolar", "Receita Auferida Escolar Passe Livre", "Frota Operante",
]

# ============================================================================
# LEITURA POR CONTEUDO (magic bytes)
# ============================================================================
def ler_linhas(caminho):
    with open(caminho, "rb") as fh:
        assinatura = fh.read(8)
        fh.seek(0)
        dados = fh.read()
    if assinatura[:4] == b"PK\x03\x04":
        wb = openpyxl.load_workbook(io.BytesIO(dados), read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    yield list(row)
        finally:
            wb.close()
    elif assinatura[:4] == b"\xD0\xCF\x11\xE0":
        wb = xlrd.open_workbook(file_contents=dados)
        for sh in wb.sheets():
            for i in range(sh.nrows):
                yield [sh.cell_value(i, j) for j in range(sh.ncols)]
    else:
        raise ValueError(f"formato de arquivo nao suportado (magic={assinatura[:4]!r})")

# ============================================================================
# AUXILIARES
# ============================================================================
# Apenas caracteres que indicam texto corrompido (cp437 lido como cp1252).
# Acentos normais (á, ç, ê...) NAO entram, senao textos corretos sao estragados.
_MOJI = set("ΩτπßΘ≤═µΓΦ")

def corrige_encoding(s):
    if not isinstance(s, str):
        return s
    if any(ch in _MOJI for ch in s):
        try:
            return s.encode("cp437").decode("cp1252")
        except Exception:
            pass
    return s

def eh_ano(v):
    try:
        return 2000 <= int(float(v)) <= 2100
    except (ValueError, TypeError):
        return False

def eh_mes(v):
    try:
        return 1 <= int(float(v)) <= 12
    except (ValueError, TypeError):
        return False

def tem_texto_identificacao(r, k):
    for c in range(k + 2, min(k + 7, len(r))):
        v = r[c]
        if isinstance(v, str) and any(ch.isalpha() for ch in v):
            return True
    return False

def detecta_offset(r):
    for k in range(0, MAX_OFFSET_COLUNAS + 1):
        if len(r) >= k + 8 and eh_ano(r[k]) and eh_mes(r[k + 1]) \
           and tem_texto_identificacao(r, k):
            return k
    return None

def para_int(v):
    try:
        return int(float(v))
    except (ValueError, TypeError):
        return ""

def para_texto(v):
    if v is None:
        return ""
    return corrige_encoding(str(v)).strip()

def para_numero_br(v):
    if v is None or v == "":
        return ""
    s = str(v).strip().replace(",", ".")
    try:
        f = float(s)
        if f.is_integer():
            return str(int(f))
        return ("%f" % f).rstrip("0").rstrip(".").replace(".", ",")
    except ValueError:
        return corrige_encoding(str(v)).strip()

def transforma_segmento(seg):
    seg = list(seg) + [None] * (29 - len(seg))
    return [
        para_int(seg[0]),
        para_int(seg[1]),
        NOME_EMPRESA_SIA,
        para_texto(seg[2]),
        para_texto(seg[3]),
        para_int(seg[4]),
        para_texto(seg[5]),
        para_texto(seg[6]),
        para_int(seg[7]),
        *[para_numero_br(seg[i]) for i in range(8, 29)],
    ]

def transforma_arquivo(caminho):
    nome = os.path.basename(caminho)
    linhas_ok, erros = [], []
    incompativel = False
    buffer_texto = []
    LIMITE_SCAN = 80

    try:
        for num, r in enumerate(ler_linhas(caminho), start=1):
            if len(buffer_texto) < LIMITE_SCAN:
                for v in r:
                    if isinstance(v, str) and v.strip():
                        buffer_texto.append(v.strip().lower())
                        if len(buffer_texto) >= LIMITE_SCAN:
                            break
                blob = " ".join(buffer_texto)
                if any(sig in blob for sig in ASSINATURAS_INCOMPATIVEIS):
                    incompativel = True
                    break

            k = detecta_offset(r)
            if k is None:
                continue
            try:
                linhas_ok.append(transforma_segmento(r[k:k + 29]))
            except Exception as e:
                erros.append({"arquivo": nome, "linha": num, "motivo": repr(e)})
    except Exception as e:
        erros.append({"arquivo": nome, "linha": "", "motivo": f"falha de leitura: {e!r}"})

    if incompativel:
        erros.append({"arquivo": nome, "linha": "",
                      "motivo": "formato incompativel (ex.: Metroplan) -> revisao_manual"})
        return [], erros, True

    if not linhas_ok and not erros:
        erros.append({"arquivo": nome, "linha": "",
                      "motivo": "nenhuma linha de dado reconhecida"})
    return linhas_ok, erros, False

def mover(caminho, destino_dir):
    os.makedirs(destino_dir, exist_ok=True)
    base = os.path.basename(caminho)
    alvo = os.path.join(destino_dir, base)
    if os.path.exists(alvo):
        nome, ext = os.path.splitext(base)
        i = 1
        while os.path.exists(os.path.join(destino_dir, f"{nome}_{i}{ext}")):
            i += 1
        alvo = os.path.join(destino_dir, f"{nome}_{i}{ext}")
    shutil.move(caminho, alvo)

# ============================================================================
# ESCRITOR COM QUEBRA AUTOMATICA
# ============================================================================
class EscritorConsolidado:
    def __init__(self, caminho_base, colunas, limite):
        self.base, self.ext = os.path.splitext(caminho_base)
        self.colunas = colunas
        self.limite = limite
        self.parte = 0
        self.linhas_na_parte = 0
        self.total_linhas = 0
        self.arquivos_gerados = []
        self._wb = None
        self._ws = None

    def _nome_parte(self, parte):
        return f"{self.base}_parte{parte:02d}{self.ext}"

    def _abrir_nova_parte(self):
        self._fechar_parte_atual()
        self.parte += 1
        self.linhas_na_parte = 0
        self._wb = openpyxl.Workbook(write_only=True)
        self._ws = self._wb.create_sheet("Sheet1")
        self._ws.append(self.colunas)

    def _fechar_parte_atual(self):
        if self._wb is not None:
            caminho = self._nome_parte(self.parte)
            self._wb.save(caminho)
            self.arquivos_gerados.append(caminho)
            self._wb = None
            self._ws = None

    def append(self, linha):
        if self._ws is None or self.linhas_na_parte >= self.limite:
            self._abrir_nova_parte()
        self._ws.append(linha)
        self.linhas_na_parte += 1
        self.total_linhas += 1

    def finalizar(self):
        self._fechar_parte_atual()
        if len(self.arquivos_gerados) == 1:
            destino = f"{self.base}{self.ext}"
            if os.path.abspath(destino) != os.path.abspath(self.arquivos_gerados[0]):
                if os.path.exists(destino):
                    os.remove(destino)
                os.replace(self.arquivos_gerados[0], destino)
                self.arquivos_gerados = [destino]
        return self.arquivos_gerados

# ============================================================================
# EXECUCAO PRINCIPAL
# ============================================================================
def main():
    pasta_ok = os.path.join(PASTA_ENTRADA, NOME_PASTA_OK)
    pasta_erro = os.path.join(PASTA_ENTRADA, NOME_PASTA_ERRO)
    pasta_manual = os.path.join(PASTA_ENTRADA, NOME_PASTA_MANUAL)

    nome_log, ext_log = os.path.splitext(NOME_LOG_CSV)
    caminho_log = os.path.join(PASTA_ENTRADA, f"{nome_log}_{CARIMBO}{ext_log}")

    saida_base, saida_ext = os.path.splitext(os.path.abspath(ARQUIVO_SAIDA))
    saida_execucao = f"{saida_base}_{CARIMBO}{saida_ext}"
    os.makedirs(os.path.dirname(saida_execucao), exist_ok=True)

    padrao = "**/*" if BUSCA_RECURSIVA else "*"
    arquivos = []
    for ext in ("xls", "xlsx", "XLS", "XLSX"):
        arquivos += glob.glob(os.path.join(PASTA_ENTRADA, padrao + "." + ext),
                              recursive=BUSCA_RECURSIVA)

    def ignorar(a):
        if os.path.basename(a).startswith("~$"):
            return True
        ap = os.path.abspath(a)
        if ap.startswith(saida_base):
            return True
        return any(ap.startswith(os.path.abspath(d) + os.sep)
                   for d in (pasta_ok, pasta_erro, pasta_manual))
    arquivos = [a for a in sorted(set(arquivos)) if not ignorar(a)]

    print(f"Encontrados {len(arquivos)} arquivos para processar.\n")

    escritor = EscritorConsolidado(saida_execucao, COLUNAS_ALVO, LIMITE_LINHAS_POR_ARQUIVO)
    todos_erros = []
    movimentos = []
    n_ok = n_erro = n_manual = 0

    for idx, caminho in enumerate(arquivos, 1):
        linhas_ok, erros, incompativel = transforma_arquivo(caminho)

        if incompativel:
            todos_erros.extend(erros)
            movimentos.append((caminho, pasta_manual))
            n_manual += 1
        elif erros:
            # ===== VERSAO ATUAL (auditoria): descarta TODAS as linhas do arquivo com erro =====
            todos_erros.extend(erros)
            # --- ALTERNATIVA: aproveitar as linhas boas E ainda mandar para com_erros ---
            # --- (comente a linha acima e descomente as 3 abaixo para usar) ---
            # for l in linhas_ok:
            #     escritor.append(l)
            # todos_erros.extend(erros)
            movimentos.append((caminho, pasta_erro))
            n_erro += 1
        else:
            for l in linhas_ok:
                escritor.append(l)
            movimentos.append((caminho, pasta_ok))
            n_ok += 1

        if idx % 50 == 0 or idx == len(arquivos):
            print(f"  [{idx}/{len(arquivos)}] ok={n_ok} erro={n_erro} manual={n_manual} | "
                  f"{escritor.total_linhas} linhas | {escritor.parte} parte(s)")

    # 1) Primeiro salva a saida em disco
    gerados = escritor.finalizar()

    # 2) Depois grava o log
    if todos_erros:
        with open(caminho_log, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=["arquivo", "linha", "motivo"])
            w.writeheader()
            w.writerows(todos_erros)

    # 3) So entao move os arquivos de origem
    falhas_mover = []
    for origem, destino in movimentos:
        try:
            mover(origem, destino)
        except Exception as e:
            falhas_mover.append((origem, repr(e)))

    print("\n" + "=" * 60)
    print("CONCLUIDO.")
    print(f"  Arquivos OK      : {n_ok}     -> {pasta_ok}")
    print(f"  Arquivos ERRO    : {n_erro}   -> {pasta_erro}")
    print(f"  Revisao manual   : {n_manual} -> {pasta_manual}")
    print(f"  Linhas gravadas  : {escritor.total_linhas}")
    print(f"  Arquivo(s) saida ({len(gerados)}):")
    for g in gerados:
        print(f"     - {g}")
    if todos_erros:
        print(f"  Log             : {caminho_log} ({len(todos_erros)} registro(s))")
    if falhas_mover:
        print(f"  ATENCAO: {len(falhas_mover)} arquivo(s) nao puderam ser movidos:")
        for origem, motivo in falhas_mover:
            print(f"     - {origem}: {motivo}")

if __name__ == "__main__":
    main()