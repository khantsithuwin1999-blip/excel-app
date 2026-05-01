from flask import Flask, request, send_file, render_template
from flask_cors import CORS
import os, time
import subprocess

app = Flask(__name__)
CORS(app)

UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "outputs"

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

@app.route("/")
def home():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload():

    file = request.files["excel"]

    filename = str(int(time.time())) + ".xlsx"

    input_path = os.path.join(UPLOAD_FOLDER, filename)
    output_path = os.path.join(OUTPUT_FOLDER, "clean_" + filename)
    rules_path = "rules.json"

    file.save(input_path)

    # RUN PYTHON PROCESSOR
    subprocess.run([
        "python",
        "process.py",
        input_path,
        output_path,
        rules_path
    ])

    return send_file(output_path, as_attachment=True)


if __name__ == "__main__":
    app.run()