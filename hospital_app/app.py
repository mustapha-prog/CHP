from flask import Flask, render_template, request, redirect, url_for, flash
import os
import datetime
from openpyxl import Workbook, load_workbook
from docx import Document

app = Flask(__name__)
app.secret_key = "secret_key"

# --------------------- Page d'accueil ---------------------
@app.route("/")
def index():
    now = datetime.datetime.now()
    date_str = now.strftime("%d/%m/%Y")
    time_str = now.strftime("%H:%M:%S")
    return render_template("index.html", date=date_str, time=time_str)

# --------------------- Page Présence ---------------------
@app.route("/presence")
def presence():
    services = [
        "Médecine", "Psychiatrie", "Réanimation", "Chirurgie", "Bloc Central",
        "Urgence", "Radiologie", "Laboratoire", "Admission", "Maternité",
        "Bloc Maternité", "Pédiatrie SC", "Néonatologie", "Ambulancier"
    ]
    return render_template("presence.html", services=services, enumerate=enumerate)

# --------------------- Page Service Présence ---------------------
@app.route("/presence/<service_name>", methods=["GET","POST"])
def service_presence(service_name):
    excel_file = "presence.xlsx"
    excel_verif = "presence_verif.xlsx"
    services = [
        "Médecine", "Psychiatrie", "Réanimation", "Chirurgie", "Bloc Central",
        "Urgence", "Radiologie", "Laboratoire", "Admission", "Maternité",
        "Bloc Maternité", "Pédiatrie SC", "Néonatologie", "Ambulancier"
    ]
    # Création fichiers si inexistant
    if not os.path.exists(excel_file):
        wb = Workbook()
        default = wb.active
        wb.remove(default)
        for s in services:
            ws = wb.create_sheet(s)
            ws.append(["Date", "Jour", "Nuit"])
        wb.save(excel_file)
    if not os.path.exists(excel_verif):
        wb2 = Workbook()
        ws2 = wb2.active
        ws2.title = "Vérification"
        ws2.append(["Date", "Heure", "Service", "Infirmier Prévu", "Statut", "Remplaçant"])
        wb2.save(excel_verif)

    if request.method == "POST":
        if "save_planning" in request.form:
            wb = load_workbook(excel_file)
            ws = wb[service_name]
            for i in range(3):
                date_str = request.form[f"date_{i}"]
                jour = request.form.get(f"jour_{i}", "")
                nuit = request.form.get(f"nuit_{i}", "")
                ws.append([date_str, jour, nuit])
            wb.save(excel_file)
            flash("Planning enregistré ✅", "success")
            return redirect(url_for("service_presence", service_name=service_name))
        if "save_verif" in request.form:
            today = datetime.date.today().strftime("%d/%m/%Y")
            now_time = datetime.datetime.now().strftime("%H:%M:%S")
            infirmier_prevu = request.form.get("infirmier_prevu", "")
            statut = request.form.getlist("statut")
            remplacant = request.form.get("remplacant", "")
            wb = load_workbook(excel_verif)
            ws = wb["Vérification"]
            ws.append([today, now_time, service_name, infirmier_prevu, ", ".join(statut), remplacant])
            wb.save(excel_verif)
            flash("Vérification enregistrée ✅", "success")
            return redirect(url_for("service_presence", service_name=service_name))

    today = datetime.date.today()
    days = [(today + datetime.timedelta(days=i)).strftime("%d/%m/%Y") for i in range(3)]
    infirmier_prevu = ""
    wb = load_workbook(excel_file)
    if service_name in wb.sheetnames:
        ws = wb[service_name]
        for row in ws.iter_rows(min_row=2, values_only=True):
            date_cell = row[0]
            if date_cell == today.strftime("%d/%m/%Y"):
                hour_now = datetime.datetime.now().hour
                infirmier_prevu = row[1] if hour_now < 20 else row[2]
                break
    return render_template("service_presence.html", service=service_name, days=days, infirmier_prevu=infirmier_prevu, enumerate=enumerate)

# --------------------- Page Stock ---------------------
@app.route("/stock", methods=["GET", "POST"])
def stock():
    excel_file = "stock.xlsx"
    groupes = ["A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"]

    if not os.path.exists(excel_file):
        wb = Workbook()
        ws = wb.active
        ws.title = "Stock"
        ws.append(["Groupe", "Quantité"])
        for g in groupes:
            ws.append([g, 0])
        wb.save(excel_file)

    if request.method == "POST":
        wb = load_workbook(excel_file)
        ws = wb["Stock"]
        for i, g in enumerate(groupes, start=2):
            qty = request.form.get(g, 0)
            ws[f"B{i}"] = int(qty)
        wb.save(excel_file)
        flash("Stock mis à jour ✅", "success")
        return redirect(url_for("stock"))

    wb = load_workbook(excel_file)
    ws = wb["Stock"]
    stock_data = []
    for row in ws.iter_rows(min_row=2, max_col=2, values_only=True):
        groupe, quantite = row
        if groupe is not None:
            stock_data.append({"groupe": groupe, "quantite": quantite})
    now = datetime.datetime.now()
    date_str = now.strftime("%d/%m/%Y")
    time_str = now.strftime("%H:%M:%S")
    return render_template("stock.html", stock=stock_data, date=date_str, time=time_str)

# --------------------- Page Transferts ---------------------
@app.route("/transferts", methods=["GET","POST"])
def transferts():
    excel_file = "transferts.xlsx"
    if not os.path.exists(excel_file):
        wb = Workbook()
        ws = wb.active
        ws.title = "Transferts"
        ws.append(["Date", "Heure", "Ambulancier", "Destination", "Véhicule", "Carburant", "Patient"])
        wb.save(excel_file)

    now = datetime.datetime.now()
    date_str = now.strftime("%d/%m/%Y")
    time_str = now.strftime("%H:%M:%S")

    if request.method == "POST":
        date = request.form.get("date")
        heure = request.form.get("heure")
        ambulancier = request.form.get("ambulancier")
        destination = request.form.get("destination")
        vehicule = request.form.get("vehicule")
        carburant = request.form.get("carburant")
        patient = request.form.get("patient")

        wb = load_workbook(excel_file)
        ws = wb["Transferts"]
        ws.append([date, heure, ambulancier, destination, vehicule, carburant, patient])
        wb.save(excel_file)
        flash("Transfert enregistré ✅", "success")
        return redirect(url_for("transferts"))

    return render_template("transferts.html", date=date_str, time=time_str, ambulancier="", destination="", vehicule="")

# --------------------- Page Dysfonctionnements ---------------------
@app.route("/dysfonctionnements", methods=["GET","POST"])
def dysfonctionnements():
    services = [
        "Médecine", "Psychiatrie", "Réanimation", "Chirurgie", "Bloc Central",
        "Urgence", "Radiologie", "Laboratoire", "Admission", "Maternité",
        "Bloc Maternité", "Pédiatrie SC", "Néonatologie", "Ambulancier"
    ]
    now = datetime.datetime.now()
    date_str = now.strftime("%d/%m/%Y")
    time_str = now.strftime("%H:%M:%S")

    if request.method == "POST":
        service = request.form.get("service")
        description = request.form.get("description")
        # Créer ou ouvrir le fichier Word
        doc_file = "dysfonctionnements.docx"
        if os.path.exists(doc_file):
            doc = Document(doc_file)
        else:
            doc = Document()
        doc.add_paragraph(f"Date: {date_str} | Heure: {time_str}")
        doc.add_paragraph(f"Service: {service}")
        doc.add_paragraph(f"Description: {description}")
        doc.add_paragraph("-" * 50)
        doc.save(doc_file)
        flash("Dysfonctionnement enregistré ✅", "success")
        return redirect(url_for("dysfonctionnements"))

    return render_template("dysfonctionnements.html", services=services, date=date_str, time=time_str)

if __name__ == "__main__":
    app.run(debug=True)
