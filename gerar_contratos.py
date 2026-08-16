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
import shutil
import sys
from datetime import datetime

import openpyxl
from docx import Document

# ======================= CONFIGURAÇÃO =======================
PASTA_BASE = os.path.dirname(os.path.abspath(__file__))

CAMINHO_EXCEL = os.path.join(PASTA_BASE, "clientes.xlsx")
NOME_PLANILHA = "Planilha1"

CAMINHO_TEMPLATE = os.path.join(PASTA_BASE, "template_contrato.docx")
PASTA_SAIDA = os.path.join(PASTA_BASE, "contratos_gerados")

# Nome da coluna que vira o nome do arquivo gerado
COLUNA_NOME_ARQUIVO = "Nome"

# Colunas obrigatórias que devem existir na planilha
COLUNAS_OBRIGATORIAS = ["Nome", "CPF", "Endereco", "Email", "Telefone"]

CAMINHO_LOG = os.path.join(PASTA_BASE, "log_execucao.txt")
# ===============================================================


def registrar_log(mensagem: str, arquivo_log: str = CAMINHO_LOG) -> None:
    """Grava uma linha no arquivo de log, com data/hora, e também imprime na tela."""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    linha = f"[{timestamp}] {mensagem}"
    print(linha)
    with open(arquivo_log, "a", encoding="utf-8") as f:
        f.write(linha + "\n")


def ler_clientes(caminho_excel: str, nome_planilha: str) -> list[dict]:
    """Lê a planilha e devolve uma lista de dicionários, um por cliente."""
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
            continue  # pula linhas totalmente vazias
        registro = dict(zip(cabecalho, linha))
        registro["_linha_excel"] = i
        clientes.append(registro)

    return clientes


def validar_cliente(cliente: dict) -> list[str]:
    """Devolve a lista de campos obrigatórios que estão vazios para esse cliente."""
    problemas = []
    for campo in COLUNAS_OBRIGATORIAS:
        valor = cliente.get(campo)
        if valor is None or str(valor).strip() == "":
            problemas.append(campo)
    return problemas


def nome_arquivo_seguro(texto: str) -> str:
    """Remove caracteres inválidos para nome de arquivo no Windows/Mac/Linux."""
    invalidos = '<>:"/\\|?*'
    limpo = "".join(c for c in str(texto) if c not in invalidos)
    return limpo.strip()


def substituir_em_paragrafo(paragrafo, marcador: str, valor: str) -> bool:
    """
    Substitui um marcador («Campo») pelo valor real dentro de um parágrafo,
    mesmo quando o Word quebra o texto em múltiplos "runs" internos.
    Devolve True se encontrou e substituiu.
    """
    texto_completo = "".join(run.text for run in paragrafo.runs)
    if marcador not in texto_completo:
        return False

    novo_texto = texto_completo.replace(marcador, valor)

    # Limpa todos os runs existentes e escreve o texto novo no primeiro,
    # preservando a formatação (fonte, negrito etc.) do primeiro run.
    for run in paragrafo.runs[1:]:
        run.text = ""
    if paragrafo.runs:
        paragrafo.runs[0].text = novo_texto
    return True


def gerar_contrato(cliente: dict, caminho_saida: str) -> None:
    """Copia o template e substitui os marcadores pelos dados do cliente."""
    shutil.copyfile(CAMINHO_TEMPLATE, caminho_saida)

    doc = Document(caminho_saida)
    for campo in COLUNAS_OBRIGATORIAS:
        marcador = f"«{campo}»"
        valor = str(cliente.get(campo, "")).strip()
        for paragrafo in doc.paragraphs:
            substituir_em_paragrafo(paragrafo, marcador, valor)
        # também procura dentro de tabelas, se o template tiver alguma
        for tabela in doc.tables:
            for linha in tabela.rows:
                for celula in linha.cells:
                    for paragrafo in celula.paragraphs:
                        substituir_em_paragrafo(paragrafo, marcador, valor)

    doc.save(caminho_saida)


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
