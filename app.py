import os
import json
import threading
from datetime import datetime
from io import BytesIO

from flask import Flask, render_template, request, redirect, url_for, flash, send_file
import pandas as pd
from dateutil import parser as dateparser

app = Flask(__name__)
app.secret_key = "segredo_do_terreiro"

DATA_FILE = "data.json"
DATA_LOCK = threading.Lock()  # evita escrita concorrente


# Estrutura de dados padrão
DEFAULT_DATA = {
    "next_id": 1,
    "materiais": {},      # id -> {id, nome, quantidade, unidade}
    "movimentos": []      # list of {id, material_id, tipo, quantidade, data_iso, observacao}
}


def safe_load():
    """Carrega os dados do disco, criando arquivo se necessário."""
    if not os.path.exists(DATA_FILE):
        safe_save(DEFAULT_DATA)
        return DEFAULT_DATA.copy()
    with DATA_LOCK:
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            try:
                data = json.load(f)
            except json.JSONDecodeError:
                # se arquivo estiver corrompido, reinit
                data = DEFAULT_DATA.copy()
        return data


def safe_save(data):
    """Salva os dados no disco de forma segura (escreve temp e renomeia)."""
    tmp = DATA_FILE + ".tmp"
    with DATA_LOCK:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, DATA_FILE)


@app.route("/")
def index():
    data = safe_load()
    materiais = sorted(data["materiais"].values(), key=lambda m: m["nome"].lower())
    return render_template("index.html", materiais=materiais)


@app.route("/adicionar_material", methods=["POST"])
def adicionar_material():
    nome = request.form.get("nome", "").strip()
    unidade = request.form.get("unidade", "").strip() or "un"
    if not nome:
        flash("Informe o nome do material.", "error")
        return redirect(url_for("index"))

    data = safe_load()
    # verifica se já existe por nome (case-insensitive)
    for m in data["materiais"].values():
        if m["nome"].lower() == nome.lower():
            flash("Material já existe.", "error")
            return redirect(url_for("index"))

    new_id = data["next_id"]
    material = {"id": new_id, "nome": nome, "quantidade": 0.0, "unidade": unidade}
    data["materiais"][str(new_id)] = material
    data["next_id"] = new_id + 1
    safe_save(data)
    flash(f"Material '{nome}' adicionado.", "success")
    return redirect(url_for("index"))


@app.route("/movimento/<int:material_id>", methods=["POST"])
def movimento(material_id):
    tipo = request.form.get("tipo")
    qtd_raw = request.form.get("quantidade", "0").replace(",", ".")
    obs = request.form.get("observacao", "").strip()
    try:
        quantidade = float(qtd_raw)
    except ValueError:
        flash("Quantidade inválida.", "error")
        return redirect(url_for("index"))
    if quantidade <= 0:
        flash("Quantidade deve ser maior que zero.", "error")
        return redirect(url_for("index"))

    data = safe_load()
    material_key = str(material_id)
    if material_key not in data["materiais"]:
        flash("Material não encontrado.", "error")
        return redirect(url_for("index"))

    material = data["materiais"][material_key]

    if tipo == "saida" and material["quantidade"] < quantidade:
        flash("Quantidade insuficiente em estoque.", "error")
        return redirect(url_for("index"))

    # ajusta saldo
    if tipo == "entrada":
        material["quantidade"] = round(material["quantidade"] + quantidade, 4)
    else:
        material["quantidade"] = round(material["quantidade"] - quantidade, 4)

    mov = {
        "id": len(data["movimentos"]) + 1,
        "material_id": material["id"],
        "tipo": tipo,
        "quantidade": quantidade,
        "data_iso": datetime.utcnow().isoformat(),
        "observacao": obs
    }
    data["movimentos"].append(mov)
    data["materiais"][material_key] = material
    safe_save(data)
    flash("Movimentação registrada.", "success")
    return redirect(url_for("index"))


@app.route("/historico")
def historico():
    data = safe_load()
    movimentos = []
    for m in reversed(data["movimentos"]):  # mostra do mais recente
        mat = data["materiais"].get(str(m["material_id"]), {"nome": "—"})
        movimentos.append({
            "id": m["id"],
            "material": mat["nome"],
            "tipo": m["tipo"],
            "quantidade": m["quantidade"],
            "data": m["data_iso"],
            "observacao": m.get("observacao", "")
        })
    return render_template("movimentos.html", movimentos=movimentos)


@app.route("/relatorio", methods=["GET", "POST"])
def relatorio():
    """
    Página p/ selecionar mês/ano e gerar relatório em Excel.
    Se usar POST (form), gera e envia arquivo .xlsx.
    """
    if request.method == "GET":
        # mostra formulário
        # valores padrão: mês atual
        today = datetime.utcnow()
        return render_template("relatorio.html", default_year=today.year, default_month=today.month)

    # POST -> gerar relatório
    year = int(request.form.get("year"))
    month = int(request.form.get("month"))

    data = safe_load()
    movimentos = data["movimentos"]
    rows = []
    for m in movimentos:
        # parse data_iso
        try:
            dt = dateparser.parse(m["data_iso"])
        except Exception:
            continue
        if dt.year == year and dt.month == month:
            mat = data["materiais"].get(str(m["material_id"]), {"nome": "—"})
            rows.append({
                "Data (UTC)": dt.strftime("%Y-%m-%d %H:%M:%S"),
                "Material": mat["nome"],
                "Tipo": m["tipo"],
                "Quantidade": m["quantidade"],
                "Observação": m.get("observacao", "")
            })

    if not rows:
        flash("Nenhuma movimentação encontrada para o mês selecionado.", "info")
        return redirect(url_for("relatorio"))

    df = pd.DataFrame(rows)
    # criar Excel em memória
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=f"{year}-{month:02d}")
        # opcional: uma aba com sumários por material
        summary = df.groupby(["Material", "Tipo"])["Quantidade"].sum().reset_index()
        summary.to_excel(writer, index=False, sheet_name="Resumo")
    output.seek(0)
    filename = f"relatorio_movimentos_{year}-{month:02d}.xlsx"
    return send_file(output, as_attachment=True, download_name=filename, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    # cria arquivo se não existir
    if not os.path.exists(DATA_FILE):
        safe_save(DEFAULT_DATA.copy())
    app.run(debug=True)
