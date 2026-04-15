import hashlib
import datetime
import os
import json
from openpyxl import Workbook
from openpyxl.styles import Font

from flask import Flask, request, render_template, redirect, send_file

UPLOAD_FOLDER = "uploads"
DATA_FILE = "data.json"

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

app = Flask(__name__)
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER


# ---------------- BLOCK ----------------
class Block:
    def __init__(self, index, timestamp, evidence, evidence_type, hash_value, from_p, to_p, prev_hash):
        self.index = index
        self.timestamp = timestamp
        self.evidence = evidence
        self.evidence_type = evidence_type
        self.hash_value = hash_value
        self.from_p = from_p
        self.to_p = to_p
        self.prev_hash = prev_hash
        self.hash = self.calc_hash()

    def calc_hash(self):
        return hashlib.sha256(
            f"{self.index}{self.timestamp}{self.evidence}{self.hash_value}{self.from_p}{self.to_p}{self.prev_hash}".encode()
        ).hexdigest()


# ---------------- BLOCKCHAIN ----------------
class Blockchain:
    def __init__(self, crime_no, station):
        self.crime_no = crime_no
        self.station = station
        self.chain = [self.genesis()]
        self.closed = False
        self.terminated = False

    def genesis(self):
        return Block(0, str(datetime.datetime.now()), "Genesis", "System", "0", "System", "System", "0")

    def add_block(self, evidence, evidence_type, hash_value, from_p, to_p):
        if self.closed or self.terminated:
            return

        prev = self.chain[-1]
        block = Block(
            len(self.chain),
            str(datetime.datetime.now()),
            evidence,
            evidence_type,
            hash_value,
            from_p,
            to_p,
            prev.hash
        )
        self.chain.append(block)


# ---------------- SAVE / LOAD ----------------
def save():
    data = {}
    for key, bc in chains.items():
        data[key] = {
            "crime_no": bc.crime_no,
            "station": bc.station,
            "closed": bc.closed,
            "terminated": bc.terminated,
            "chain": [b.__dict__ for b in bc.chain]
        }

    with open(DATA_FILE, "w") as f:
        json.dump(data, f, indent=4)


def load():
    if not os.path.exists(DATA_FILE):
        return {}

    with open(DATA_FILE, "r") as f:
        data = json.load(f)

    result = {}

    for key, val in data.items():
        bc = Blockchain(val["crime_no"], val["station"])
        bc.closed = val.get("closed", False)
        bc.terminated = val.get("terminated", False)
        bc.chain = []

        for b in val["chain"]:
            block = Block(
                b["index"], b["timestamp"], b["evidence"],
                b["evidence_type"], b["hash_value"],
                b["from_p"], b["to_p"], b["prev_hash"]
            )
            bc.chain.append(block)

        result[key] = bc

    return result


chains = load()


# ---------------- UTIL ----------------
def hash_file(path):
    sha = hashlib.sha256()
    with open(path, "rb") as f:
        while chunk := f.read(4096):
            sha.update(chunk)
    return sha.hexdigest()


# ---------------- ROUTES ----------------

@app.route("/")
def index():
    visible = {k: v for k, v in chains.items() if not v.terminated}
    return render_template("index.html", chains=visible)


@app.route("/create", methods=["POST"])
def create():
    crime_no = request.form["crime_no"]
    station = request.form["station"]

    key = f"{crime_no}_{station}"

    if key not in chains:
        chains[key] = Blockchain(crime_no, station)
        save()

    return redirect("/")


@app.route("/upload", methods=["POST"])
def upload():
    key = request.form["crime_key"]

    file = request.files["file"]
    path = os.path.join(UPLOAD_FOLDER, file.filename)
    file.save(path)

    h = hash_file(path)

    chains[key].add_block(
        file.filename,
        request.form["type"],
        h,
        request.form["from"],
        request.form["to"]
    )

    save()
    return redirect("/")


@app.route("/transfer", methods=["POST"])
def transfer():
    key = request.form["crime_key"]
    evidence = request.form["evidence"]

    for b in chains[key].chain:
        if b.evidence == evidence:
            chains[key].add_block(
                b.evidence,
                b.evidence_type,
                b.hash_value,
                request.form["from"],
                request.form["to"]
            )
            save()
            return redirect("/")

    return "Evidence not found"


@app.route("/close", methods=["POST"])
def close():
    chains[request.form["crime_key"]].closed = True
    save()
    return redirect("/")


@app.route("/terminate", methods=["POST"])
def terminate():
    chains[request.form["crime_key"]].terminated = True
    save()
    return redirect("/")


# ✅ PROFESSIONAL EXCEL DOWNLOAD
@app.route("/download")
def download():
    filename = "evidence_database.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Evidence Records"

    # Header
    headers = [
        "Crime No", "Police Station", "Status",
        "Date", "Time",
        "Evidence", "Type",
        "Hash",
        "From", "To"
    ]

    ws.append(headers)

    # Bold header
    for col in ws[1]:
        col.font = Font(bold=True)

    for bc in chains.values():

        if bc.terminated:
            status = "TERMINATED"
        elif bc.closed:
            status = "CLOSED"
        else:
            status = "ACTIVE"

        for b in bc.chain:
            dt = datetime.datetime.fromisoformat(b.timestamp)

            ws.append([
                str(bc.crime_no),   # exact value
                bc.station,
                status,
                str(dt.date()),
                str(dt.time()),
                b.evidence,
                b.evidence_type,
                b.hash_value,
                b.from_p,   # ✅ INCLUDED
                b.to_p      # ✅ INCLUDED
            ])

    # Auto column width
    for col in ws.columns:
        max_length = 0
        col_letter = col[0].column_letter
        for cell in col:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        ws.column_dimensions[col_letter].width = max_length + 2

    wb.save(filename)

    return send_file(filename, as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True)