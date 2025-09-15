from flask import Flask, render_template, request, session, redirect, url_for, send_file
from flask_sqlalchemy import SQLAlchemy
import pandas as pd
import random
import os
from datetime import datetime
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
from reportlab.lib import colors
from reportlab.lib.utils import simpleSplit
import matplotlib.pyplot as plt
import io, base64

app = Flask(__name__)
app.secret_key = "secretkey"

# ---------------------- DATABASE CONFIG ----------------------
app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///submissions.db"
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
db = SQLAlchemy(app)

# Database model
class Submission(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100))
    gender = db.Column(db.String(1))
    contact = db.Column(db.String(100))
    first_order = db.Column(db.String(8))
    second_order = db.Column(db.String(8))
    answers = db.Column(db.Text)
    interpretations = db.Column(db.Text)
    date_created = db.Column(db.DateTime, default=datetime.utcnow)

# Create DB if not exists
with app.app_context():
    db.create_all()

# ---------------------- COLOR SETTINGS ----------------------
COLOR_MAP = {
    '0': colors.grey,
    '1': colors.blue,
    '2': colors.green,
    '3': colors.orange,
    '4': colors.yellow,
    '5': colors.magenta,
    '6': colors.brown,
    '7': colors.black
}

COLOR_NAMES = {
    '0': "Grey",
    '1': "Blue",
    '2': "Green",
    '3': "Orange",
    '4': "Yellow",
    '5': "Magenta",
    '6': "Brown",
    '7': "Black"
}

datasets = {
    "M": "colour_analysis_males.xlsx",
    "F": "colour_analysis_females.xlsx"
}

questions_list = [
    "What is your favorite hobby?",
    "Describe yourself in one word.",
    "Which is your favourite pet animal?",
    "Which is your favourite food?",
    "If you had a superpower, what would it be?",
    "What is your happiest memory?",
    "Who is your idol (can be celebrity or fictional character)?",
    "If AI became sentient, would you befriend it or fear it?",
    "If you could have one magical ability, what would it be?",
    "Choose any one --> Beaches or Mountains?",
    "If your life were a sitcom, what would be the title?",
    "If you could witness any historical event, which one would it be?",
    "Which social media platform would you give up for the rest of your life?",
    "Would you rather live without music or without movies?",
    "If you could master any one skill instantly, what would it be?"
]

def generate_correct_color_sets(order):
    symbols = ["+", "*", "=", "-"]
    sets = [f"{symbols[i]}{order[i*2]}{symbols[i]}{order[i*2+1]}" for i in range(4)]
    sets.append(f"+{order[0]}-{order[-1]}")
    return sets

# ---------------------- ROUTES ----------------------
@app.route("/", methods=["GET", "POST"])
def instructions():
    if request.method == "POST":
        session["agreed"] = True
        return redirect(url_for("first_selection"))
    return render_template("instructions.html")

@app.route("/first", methods=["GET", "POST"])
def first_selection():
    if not session.get("agreed"):
        return redirect(url_for("instructions"))
    if request.method == "POST":
        first_order = request.form.get("first_color_order", "").strip()
        if len(set(first_order)) != 8 or not first_order.isdigit():
            return render_template("index.html", step=1, error="Enter 8 unique digits from 0-7.")
        session["name"] = request.form["name"].strip()
        session["sex"] = request.form["sex"].strip().upper()
        session["contact"] = request.form["contact"].strip()
        session["first_color_order"] = first_order
        session.modified = True
        return redirect(url_for("questions"))
    return render_template("index.html", step=1, color_names=COLOR_NAMES)

@app.route("/questions", methods=["GET", "POST"])
def questions():
    if "first_color_order" not in session:
        return redirect(url_for("first_selection"))
    if request.method == "POST":
        session["answers"] = {f"q{i}": request.form.get(f"q{i}", "").strip() for i in range(5)}
        session.modified = True
        return redirect(url_for("second_selection"))
    random_questions = random.sample(questions_list, 5)
    return render_template("questions.html", questions=random_questions)

@app.route("/second", methods=["GET", "POST"])
def second_selection():
    if "first_color_order" not in session:
        return redirect(url_for("first_selection"))
    if request.method == "POST":
        second_order = request.form.get("second_color_order", "").strip()
        if len(set(second_order)) != 8 or not second_order.isdigit():
            return render_template("index.html", step=2, error="Enter 8 unique digits from 0-7.")
        session["second_color_order"] = second_order
        session.modified = True
        return redirect(url_for("result"))
    return render_template("index.html", step=2, color_names=COLOR_NAMES)

@app.route("/result")
def result():
    if "first_color_order" not in session or "second_color_order" not in session:
        return redirect(url_for("first_selection"))
    name, sex = session["name"], session["sex"]
    first_order, second_order = session["first_color_order"], session["second_color_order"]
    first_sets, second_sets = generate_correct_color_sets(first_order), generate_correct_color_sets(second_order)
    db_path = datasets.get(sex)
    if not db_path:
        return "Invalid gender selection.", 400
    df = pd.read_excel(db_path, sheet_name="Sheet2", engine="openpyxl")
    final_sets = list(set(first_sets + second_sets))
    interpretations = []
    seen_statements = set()
    for set_combo in final_sets:
        match = df[df.iloc[:, 0] == set_combo]
        if not match.empty:
            outputs = match.iloc[:, 1:4].dropna(how="all")
            if not outputs.empty:
                para_text = " ".join(" ".join(str(x) for x in row if pd.notna(x)) for row in outputs.itertuples(index=False))
                if sex == 'M':
                    para_text = para_text.replace("she", "he").replace("herself", "himself").replace("her", "him")
                if para_text not in seen_statements:
                    seen_statements.add(para_text)
                    interpretations.append(para_text)
    session["interpretations"] = interpretations
    session.modified = True
    answers_text = "\n".join([f"{k}: {v}" for k, v in session.get("answers", {}).items()])
    interpretation_text = "\n".join(interpretations)
    new_submission = Submission(
        name=name,
        gender=sex,
        contact=session["contact"],
        first_order=first_order,
        second_order=second_order,
        answers=answers_text,
        interpretations=interpretation_text
    )
    db.session.add(new_submission)
    db.session.commit()
    return render_template("result.html", name=name, interpretations=interpretations)

@app.route("/download_pdf")
def download_pdf():
    if "name" not in session:
        return redirect(url_for("first_selection"))

    name = session["name"]
    sex = session["sex"]
    contact = session["contact"]
    first_order = session["first_color_order"]
    second_order = session["second_color_order"]
    interpretations = session.get("interpretations", [])

    filename = f"color_analysis_{name}_{datetime.today().date()}.pdf"
    filepath = os.path.join("static", filename)

    c = canvas.Canvas(filepath, pagesize=letter)
    
    # Header
    c.setFont("Helvetica-Bold", 16)
    c.drawCentredString(300, 750, "Your Color Analysis Report")

    # User information
    c.setFont("Helvetica", 12)
    c.drawString(50, 720, f"Name: {name}")
    c.drawString(50, 700, f"Gender: {sex}")
    c.drawString(50, 680, f"Contact: {contact}")
    c.drawString(50, 660, f"Date of Test: {datetime.today().date()}")

    # First Selection with color balls
    c.setFont("Helvetica-Bold", 12)
    c.drawString(50, 630, "First Selection:")
    x_start = 150
    ball_positions = []  # Store positions for alignment
    
    for color in first_order:
        c.setFillColor(COLOR_MAP[color])
        c.circle(x_start + 10, 620 + 10, 10, fill=1)
        ball_positions.append(x_start + 10)
        x_start += 30

    # Second Selection
    c.setFont("Helvetica-Bold", 12)
    c.drawString(50, 580, "Second Selection:")
    for i, color in enumerate(second_order):
        if i < len(ball_positions):
            c.setFillColor(COLOR_MAP[color])
            c.circle(ball_positions[i], 550 + 10, 10, fill=1)

    # Personality Analysis
    c.setFont("Helvetica-Bold", 14)
    c.setFillColor(colors.darkblue)
    c.drawString(50, 520, "Personality Analysis:")
    c.setFont("Helvetica", 11)
    c.setFillColor(colors.black)

    y_position = 500
    for para in interpretations:
        wrapped_text = simpleSplit(para, "Helvetica", 11, 500)
        for line in wrapped_text:
            if y_position < 50:
                c.showPage()
                y_position = 750
                c.setFont("Helvetica", 11)
            c.drawString(50, y_position, line)
            y_position -= 15

    c.save()
    return send_file(filepath, as_attachment=True)

@app.route("/dashboard", methods=["GET", "POST"])
def dashboard():
    import sqlite3
    import pandas as pd
    COLOR_LABELS = {
        "0": "Red", "1": "Blue", "2": "Green", "3": "Yellow",
        "4": "Orange", "5": "Purple", "6": "Brown", "7": "Black"
    }
    COLOR_MAP = {
        "Red": "red", "Blue": "blue", "Green": "green", "Yellow": "yellow",
        "Orange": "orange", "Purple": "purple", "Brown": "saddlebrown", "Black": "black"
    }
    db_path = "instance/submissions.db"
    if not os.path.exists(db_path):
        return "No database found!"
    conn = sqlite3.connect(db_path)
    df = pd.read_sql_query("SELECT id, name, gender, contact, first_order, second_order, date_created FROM submission", conn)
    conn.close()
    if df.empty:
        return "No data available yet!"
    df["date_created"] = pd.to_datetime(df["date_created"])
    start_date = request.args.get("start_date")
    end_date = request.args.get("end_date")
    if start_date and end_date:
        start_date = pd.to_datetime(start_date)
        end_date = pd.to_datetime(end_date) + pd.Timedelta(days=1)
        df = df[(df["date_created"] >= start_date) & (df["date_created"] < end_date)]
    if df.empty:
        return "No data available in selected range!"
    df["first_color"] = df["first_order"].str[0].map(COLOR_LABELS)
    df["last_color"] = df["first_order"].str[-1].map(COLOR_LABELS)
    df["second_first"] = df["second_order"].str[0].map(COLOR_LABELS)
    df["second_last"] = df["second_order"].str[-1].map(COLOR_LABELS)
    first_counts = df["first_color"].value_counts()
    plt.figure(figsize=(7,4))
    first_counts.plot(kind="bar", color=[COLOR_MAP[color] for color in first_counts.index])
    plt.title("Most Frequent First Colors")
    plt.xlabel("Color")
    plt.ylabel("Count")
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png")
    buf.seek(0)
    first_chart = base64.b64encode(buf.read()).decode("utf-8")
    plt.close()
    last_counts = df["last_color"].value_counts()
    plt.figure(figsize=(7,4))
    last_counts.plot(kind="bar", color=[COLOR_MAP[color] for color in last_counts.index])
    plt.title("Most Frequent Last Colors")
    plt.xlabel("Color")
    plt.ylabel("Count")
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png")
    buf.seek(0)
    last_chart = base64.b64encode(buf.read()).decode("utf-8")
    plt.close()
    return render_template("dashboard.html", first_chart=first_chart, last_chart=last_chart,
                           start_date=request.args.get("start_date"), end_date=request.args.get("end_date"))

if __name__ == "__main__":
    if not os.path.exists("static"):
        os.makedirs("static")
    app.run(debug=True)
