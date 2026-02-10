from flask import Flask, render_template, request, send_file
import subprocess
import os
import sys
from werkzeug.utils import secure_filename
from invoice_generator import main
app = Flask(__name__)

UPLOAD_DIR="uploads"
OUTPUT_DIR="output"

os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

def writable_path(filename):
    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)  # exe folder
    else:
        base_dir = os.path.abspath(".")

    return os.path.join(base_dir, filename)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/generate', methods=['POST'])
def generate():
    file = request.files['items_file']
    if file.filename == '':
        return "o file uploaded", 400
    filename = secure_filename(file.filename)
    input_path = os.path.join(UPLOAD_DIR, filename)
    file.save(input_path)
    
    num = request.form['num']
    prefix = request.form['prefix']
    start_inv_num = request.form['start_inv_num']
    end_inv_num = request.form['end_inv_num']
    state = request.form['state']
    interstate = request.form['interstate']
    start = request.form['start']
    end = request.form['end']
    offdays = request.form['offdays']
    max_perday = request.form['max_perday']
    min_perday = request.form['min_perday']
    perdayamount = request.form['perdayamount']
    totalsale = request.form['totalsale']
    output = request.form['output']
    taxtype = request.form['taxtype']
    csv_file = writable_path(output)
    cmd = [
        "python", "./invoice_generator.py",
        "--items", input_path,
        "--num", num,
        "--prefix", prefix,
        "--state", state,
        "--interstate", interstate,
        "--start", start,
        "--end", end,
        "--offdays", offdays,
        "--min_perday", min_perday,
        "--max_perday", max_perday,
        "--perdayamount", perdayamount,
        "--totalsale", totalsale,
        "--output", csv_file,
        "--taxtype", taxtype
    ]
    try:
        # subprocess.run(cmd, check=True)
        # result = subprocess.run(cmd, capture_output=True, text=True)
        main(input_path, num, prefix, state, start_inv_num, end_inv_num, interstate, start, end, offdays, min_perday, max_perday, perdayamount, totalsale, csv_file, taxtype)
    except Exception or RuntimeError as e:
        return f"<pre>{e}</pre>", 500


    
    
    return send_file(csv_file,as_attachment=True,download_name=output)

if __name__ == "__main__":
    app.run(debug=True)
