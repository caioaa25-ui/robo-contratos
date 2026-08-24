"""
Robô de Geração Automática de Contratos
-----------------------------------------
Lê uma planilha Excel com dados de clientes e gera um contrato .docx
personalizado para cada linha, a partir de um template com marcadores
do tipo «NomeDoCampo».

Como usar:
    python gerar_contratos.py

Ajuste os caminhos na seção CONFIGURAÇÃO abaixo antes de rodar.
"""

import os
import re
import shutil
import sys
import unicodedata
from datetime import datetime

import openpyxl
from docx import Document

# ======================= CONFIGURAÇÃO =======================
PASTA_BASE = os.path.dirname(os.path.abspath(__file__))

CAMINHO_EXCEL = os.path.join(PASTA_BASE, "clientes.xlsx")
NOME_PLANILHA = "Planilha1"

CAMINHO_TEMPLATE = os.path.join(PASTA_BASE, "template_contrato.docx")
PASTA_SAIDA = os.path.join(PASTA_BASE, "contratos_gerados")

COLUNA_NOME_ARQUIVO = "Nome"

COLUNAS_OBRIGATORIAS = ["Nome", "CPF", "Endereco", "Email", "Telefone"]

CAMINHO_LOG = os.path.join(PASTA_BASE, "log_execucao.txt")

ABERTURAS = ["«", "‹", "\u201c", "\""]
FECHAMENTOS = ["»", "›", "\u201d", "\""]
# ===============================================================


def registrar_log(mensagem: str, arquivo_log: str = CAMINHO_LOG) -> None:
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    linha = f"[{timestamp}] {mensagem}"
    print(linha)
    try:
        with open(arquivo_log, "a", encoding="utf-8") as f:
            f.write(linha + "\n")
    except Exception:
        pass


def _normalizar(texto: str) -> str:
    sem_acento = unicodedata.normalize("NFKD", texto)
    sem_acento = "".join(c for c in sem_acento if not unicodedata.combining(c))
    return sem_acento.lower().strip()


def ler_clientes(caminho_excel: str, nome_planilha: str) -> list[dict]:
    if not os.path.isfile(caminho_excel):
        raise FileNotFoundError(f"Planilha não encontrada: {caminho_excel}")

    wb = openpyxl.load_workbook(caminho_excel, data_only=True)
    if nome_planilha not in wb.sheetnames:
        raise ValueError(
            f"Aba '{nome_planilha}' não existe. Abas disponíveis: {wb.sheetnames}"
        )
    ws = wb[nome_planilha]

    linhas = list(ws.iter_rows(values_only=True))
    if not linhas:
        return []

    cabecalho = [str(c).strip() if c is not None else "" for c in linhas[0]]

    faltando = [c for c in COLUNAS_OBRIGATORIAS if c not in cabecalho]
    if faltando:
        raise ValueError(f"Colunas obrigatórias faltando na planilha: {faltando}")

    clientes = []
    for i, linha in enumerate(linhas[1:], start=2):
        if all(v is None for v in linha):
            continue
        registro = dict(zip(cabecalho, linha))
        registro["_linha_excel"] = i
        clientes.append(registro)

    return clientes


def validar_cliente(cliente: dict) -> list[str]:
    problemas = []
    for campo in COLUNAS_OBRIGATORIAS:
        valor = cliente.get(campo)
        if valor is None or str(valor).strip() == "":
            problemas.append(campo)
    return problemas


def nome_arquivo_seguro(texto: str) -> str:
    invalidos = '<>:"/\\|?*'
    limpo = "".join(c for c in str(texto) if c not in invalidos)
    return limpo.strip()


def _construir_regex_marcador(campo: str) -> re.Pattern:
    aberturas = "".join(re.escape(a) for a in ABERTURAS)
    fechamentos = "".join(re.escape(f) for f in FECHAMENTOS)
    campo_escapado = re.escape(campo)
    padrao = rf"[{aberturas}]\s*{campo_escapado}\s*[{fechamentos}]"
    return re.compile(padrao, flags=re.IGNORECASE)


def substituir_em_paragrafo(paragrafo, campo: str, valor: str) -> bool:
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    nos_texto = paragrafo._p.findall(".//w:t", ns)
    if not nos_texto:
        return False

    texto_completo = "".join(no.text or "" for no in nos_texto)
    regex_marcador = _construir_regex_marcador(campo)

    if not regex_marcador.search(texto_completo):
        return False

    novo_texto = regex_marcador.sub(valor, texto_completo)

    nos_texto[0].text = novo_texto
    for no in nos_texto[1:]:
        no.text = ""
    return True


def gerar_contrato(cliente: dict, caminho_saida: str, caminho_template: str = None) -> dict:
    template = caminho_template or CAMINHO_TEMPLATE
    shutil.copyfile(template, caminho_saida)

    doc = Document(caminho_saida)
    resumo = {campo: 0 for campo in COLUNAS_OBRIGATORIAS}

    todos_paragrafos = list(doc.paragraphs)
    for tabela in doc.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                todos_paragrafos.extend(celula.paragraphs)

    for campo in COLUNAS_OBRIGATORIAS:
        valor = str(cliente.get(campo, "")).strip()
        for paragrafo in todos_paragrafos:
            if substituir_em_paragrafo(paragrafo, campo, valor):
                resumo[campo] += 1

    doc.save(caminho_saida)

    nao_encontrados = [campo for campo, qtd in resumo.items() if qtd == 0]
    if nao_encontrados:
        registrar_log(
            f"AVISO: no template não foi encontrado marcador para: {nao_encontrados}"
        )

    return resumo


def main() -> int:
    registrar_log("=== Início da execução do robô de contratos ===")

    if not os.path.isfile(CAMINHO_TEMPLATE):
        registrar_log(f"ERRO FATAL: template não encontrado em {CAMINHO_TEMPLATE}")
        return 1

    os.makedirs(PASTA_SAIDA, exist_ok=True)

    try:
        clientes = ler_clientes(CAMINHO_EXCEL, NOME_PLANILHA)
    except Exception as e:
        registrar_log(f"ERRO FATAL ao ler a planilha: {e}")
        return 1

    registrar_log(f"{len(clientes)} cliente(s) encontrado(s) na planilha.")

    sucesso = 0
    falhas = 0

    for cliente in clientes:
        linha_num = cliente.get("_linha_excel", "?")
        nome_cliente = str(cliente.get(COLUNA_NOME_ARQUIVO, "")).strip()

        problemas = validar_cliente(cliente)
        if problemas:
            registrar_log(
                f"AVISO: linha {linha_num} pulada — campos vazios: {problemas}"
            )
            falhas += 1
            continue

        nome_arquivo = f"Contrato_{nome_arquivo_seguro(nome_cliente)}.docx"
        caminho_saida = os.path.join(PASTA_SAIDA, nome_arquivo)

        try:
            gerar_contrato(cliente, caminho_saida)
            registrar_log(f"OK: contrato gerado para '{nome_cliente}' -> {nome_arquivo}")
            sucesso += 1
        except Exception as e:
            registrar_log(f"ERRO: falha ao gerar contrato de '{nome_cliente}': {e}")
            falhas += 1

    registrar_log(
        f"=== Fim da execução: {sucesso} contrato(s) gerado(s), {falhas} falha(s) ==="
    )
    return 0 if falhas == 0 else 2


if __name__ == "__main__":
    sys.exit(main())
