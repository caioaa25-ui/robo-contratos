"""
API do Robô de Geração de Contratos
--------------------------------------
Expõe o robô como um serviço web (HTTP), pra qualquer site (ex: um
app feito no Google AI Studio) poder chamar pela internet.

Como rodar localmente (teste):
    python api.py
    -> abre em http://localhost:5000

Endpoints:
    POST /gerar-contratos
        Recebe (multipart/form-data):
            - planilha: arquivo .xlsx com os clientes
            - template: arquivo .docx com os marcadores «Nome» etc.
        Devolve:
            - um arquivo .zip com todos os contratos gerados

    GET /saude
        Só pra checar se a API está no ar.
"""

import io
import os
import shutil
import tempfile
import uuid
import zipfile

from flask import Flask, request, send_file, jsonify
from flask_cors import CORS

# Reaproveita a lógica já validada do robô original
from gerar_contratos import ler_clientes, validar_cliente, gerar_contrato, nome_arquivo_seguro

app = Flask(__name__)
CORS(app)  # permite que um site em outro domínio (ex: Google AI Studio) chame essa API

COLUNAS_OBRIGATORIAS = ["Nome", "CPF", "Endereco", "Email", "Telefone"]
NOME_PLANILHA_PADRAO = "Planilha1"


@app.route("/saude", methods=["GET"])
def saude():
    return jsonify({"status": "ok", "mensagem": "API do robô de contratos está no ar"})


@app.route("/gerar-contratos", methods=["POST"])
def gerar_contratos_endpoint():
    if "planilha" not in request.files or "template" not in request.files:
        return jsonify({"erro": "Envie os arquivos 'planilha' e 'template'."}), 400

    arquivo_planilha = request.files["planilha"]
    arquivo_template = request.files["template"]
    nome_planilha = request.form.get("nome_aba", NOME_PLANILHA_PADRAO)

    # Cria uma pasta temporária isolada para essa requisição específica
    # (importante: assim vários usuários podem usar a API ao mesmo tempo
    # sem os arquivos de um se misturarem com os de outro)
    pasta_temp = tempfile.mkdtemp(prefix=f"contratos_{uuid.uuid4().hex}_")

    try:
        caminho_planilha = os.path.join(pasta_temp, "clientes.xlsx")
        caminho_template = os.path.join(pasta_temp, "template.docx")
        arquivo_planilha.save(caminho_planilha)
        arquivo_template.save(caminho_template)

        pasta_saida = os.path.join(pasta_temp, "contratos_gerados")
        os.makedirs(pasta_saida, exist_ok=True)

        try:
            clientes = ler_clientes(caminho_planilha, nome_planilha)
        except Exception as e:
            return jsonify({"erro": f"Erro ao ler a planilha: {e}"}), 400

        if not clientes:
            return jsonify({"erro": "Nenhum cliente encontrado na planilha."}), 400

        resultados = []
        for cliente in clientes:
            nome_cliente = str(cliente.get("Nome", "")).strip()
            problemas = validar_cliente(cliente)

            if problemas:
                resultados.append({
                    "cliente": nome_cliente or f"linha {cliente.get('_linha_excel')}",
                    "status": "pulado",
                    "motivo": f"campos vazios: {problemas}",
                })
                continue

            nome_arquivo = f"Contrato_{nome_arquivo_seguro(nome_cliente)}.docx"
            caminho_saida = os.path.join(pasta_saida, nome_arquivo)

            try:
                # gerar_contrato usa CAMINHO_TEMPLATE do módulo original;
                # aqui copiamos manualmente para o template desta requisição
                shutil.copyfile(caminho_template, caminho_saida)
                from docx import Document
                from gerar_contratos import substituir_em_paragrafo

                doc = Document(caminho_saida)
                for campo in COLUNAS_OBRIGATORIAS:
                    marcador = f"«{campo}»"
                    valor = str(cliente.get(campo, "")).strip()
                    for paragrafo in doc.paragraphs:
                        substituir_em_paragrafo(paragrafo, marcador, valor)
                    for tabela in doc.tables:
                        for linha in tabela.rows:
                            for celula in linha.cells:
                                for paragrafo in celula.paragraphs:
                                    substituir_em_paragrafo(paragrafo, marcador, valor)
                doc.save(caminho_saida)

                resultados.append({"cliente": nome_cliente, "status": "gerado", "arquivo": nome_arquivo})
            except Exception as e:
                resultados.append({"cliente": nome_cliente, "status": "erro", "motivo": str(e)})

        # Compacta tudo num .zip para devolver de uma vez
        buffer_zip = io.BytesIO()
        with zipfile.ZipFile(buffer_zip, "w", zipfile.ZIP_DEFLATED) as zf:
            for nome_arq in os.listdir(pasta_saida):
                zf.write(os.path.join(pasta_saida, nome_arq), arcname=nome_arq)
            # inclui um relatório da execução dentro do zip também
            relatorio = "\n".join(
                f"{r['cliente']}: {r['status']}" + (f" ({r.get('motivo', '')})" if r.get("motivo") else "")
                for r in resultados
            )
            zf.writestr("relatorio.txt", relatorio)
        buffer_zip.seek(0)

        return send_file(
            buffer_zip,
            mimetype="application/zip",
            as_attachment=True,
            download_name="contratos_gerados.zip",
        )

    finally:
        shutil.rmtree(pasta_temp, ignore_errors=True)


if __name__ == "__main__":
    porta = int(os.environ.get("PORT", 5000))
    app.run(debug=False, host="0.0.0.0", port=porta)
