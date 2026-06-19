from flask import Flask, render_template, request, send_file
from openpyxl import Workbook
from werkzeug.utils import secure_filename
from docx import Document
import os

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "planilhas"

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/converter", methods=["POST"])
def converter():

    if "arquivo" not in request.files:
        return "Nenhum arquivo enviado."

    arquivo = request.files["arquivo"]

    if arquivo.filename == "":
        return "Nenhum arquivo selecionado."

    nome_arquivo = secure_filename(arquivo.filename)
    caminho_arquivo = os.path.join(UPLOAD_FOLDER, nome_arquivo)

    arquivo.save(caminho_arquivo)

    wb = Workbook()
    ws = wb.active

    extensao = nome_arquivo.split(".")[-1].lower()

    if extensao == "txt":

        with open(caminho_arquivo, "r", encoding="utf-8") as f:
            for linha in f:
                ws.append(linha.strip().split(","))

    elif extensao == "docx":

        doc = Document(caminho_arquivo)

        for paragrafo in doc.paragraphs:

            texto = paragrafo.text.strip()

            if texto:
                ws.append(texto.split(","))

    else:
        return "Formato não suportado. Use TXT ou DOCX."

    arquivo_saida = os.path.join(
        OUTPUT_FOLDER,
        "planilha_convertida.xlsx"
    )

    wb.save(arquivo_saida)

    return send_file(
        arquivo_saida,
        as_attachment=True
    )


if __name__ == "__main__":
    app.run(debug=True)