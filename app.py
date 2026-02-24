from flask import Flask, request, send_file
import pandas as pd
from datetime import datetime

app = Flask(__name__)

uploaded_data = {}

STYLE = """
<style>
body {
    margin: 0;
    font-family: 'Segoe UI', sans-serif;
    background: linear-gradient(135deg, #0f2027, #203a43, #2c5364);
    display: flex;
    justify-content: center;
    align-items: center;
    min-height: 100vh;
}

.container {
    background: white;
    padding: 40px;
    border-radius: 15px;
    box-shadow: 0 20px 50px rgba(0,0,0,0.3);
    width: 650px;
    text-align: center;
}

h2, h3 {
    margin-bottom: 20px;
    color: #222;
}

input[type="file"] {
    display: none;
}

.custom-file-upload {
    display: inline-block;
    padding: 12px 25px;
    cursor: pointer;
    background-color: #2c5364;
    color: white;
    border-radius: 8px;
    font-size: 15px;
    transition: 0.3s;
}

.custom-file-upload:hover {
    background-color: #1c3b4a;
}

select {
    width: 100%;
    padding: 10px;
    margin: 10px 0;
    border-radius: 6px;
    border: 1px solid #ccc;
}

button {
    background-color: #0f2027;
    color: white;
    padding: 12px 30px;
    border: none;
    border-radius: 8px;
    cursor: pointer;
    font-size: 16px;
    margin-top: 15px;
    transition: 0.3s;
}

button:hover {
    background-color: #08151a;
}

.clear-btn {
    background-color: #888;
    margin-left: 10px;
}

.clear-btn:hover {
    background-color: #555;
}

.summary {
    background: #f2f2f2;
    padding: 15px;
    border-radius: 10px;
    margin-top: 20px;
}

.download-btn {
    display: inline-block;
    margin-top: 20px;
    padding: 12px 25px;
    background: #2c5364;
    color: white;
    text-decoration: none;
    border-radius: 8px;
}
.download-btn:hover {
    background: #1c3b4a;
}
</style>
"""

# ---------------- HOME ----------------

@app.route("/")
def home():
    return f"""
    {STYLE}
    <div class="container">
        <h2>Excel Column Extract & Merge Tool</h2>
        <form method="POST" action="/process_files" enctype="multipart/form-data">
            <label class="custom-file-upload">
                Select Excel Files
                <input type="file" name="files" multiple required>
            </label>
            <br>
            <button type="submit">Next</button>
        </form>
        <p style="margin-top:15px;color:gray;font-size:14px;">
        Upload 8–10 Excel files and choose column from each.
        </p>
    </div>
    """

# ---------------- SHOW COLUMNS ----------------

@app.route("/process_files", methods=["POST"])
def process_files():
    global uploaded_data
    uploaded_data.clear()

    files = request.files.getlist("files")

    html = f"""{STYLE}
    <div class="container">
    <h2>Select Column From Each File</h2>
    <form method="POST" action="/merge_selected">
    """

    for idx, file in enumerate(files):
        if file.filename.endswith(".xlsx"):
            df = pd.read_excel(file)
            uploaded_data[str(idx)] = df

            html += f"<h4>{file.filename}</h4>"
            html += f'<select name="col_{idx}" required>'

            for col in df.columns:
                html += f'<option value="{col}">{col}</option>'

            html += "</select>"

    html += """
        <button type="submit">Extract & Merge</button>
        <a href="/" style="text-decoration:none;">
            <button type="button" class="clear-btn">Clear / Start Over</button>
        </a>
        </form>
        </div>
    """

    return html

# ---------------- MERGE ----------------

@app.route("/merge_selected", methods=["POST"])
def merge_selected():
    global uploaded_data

    extracted_series = []
    total_rows_before = 0

    for key, df in uploaded_data.items():
        selected_col = request.form.get(f"col_{key}")

        if selected_col in df.columns:
            series = df[selected_col].dropna()
            total_rows_before += len(series)
            extracted_series.append(series)

    merged_series = pd.concat(extracted_series, ignore_index=True)
    merged_series = merged_series.drop_duplicates()

    total_rows_after = len(merged_series)
    duplicates_removed = total_rows_before - total_rows_after

    final_df = pd.DataFrame({"Merged Data": merged_series})

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = f"merged_output_{timestamp}.xlsx"
    final_df.to_excel(output_file, index=False)

    return f"""
    {STYLE}
    <div class="container">
        <h3>Merge Completed Successfully</h3>
        <div class="summary">
            <p><strong>Total values before:</strong> {total_rows_before}</p>
            <p><strong>Duplicates removed:</strong> {duplicates_removed}</p>
            <p><strong>Final unique values:</strong> {total_rows_after}</p>
        </div>
        <a class="download-btn" href="/download/{output_file}">Download File</a>
        <br>
        <a href="/" style="text-decoration:none;">
            <button class="clear-btn">Start New Process</button>
        </a>
    </div>
    """

# ---------------- DOWNLOAD ----------------

@app.route("/download/<filename>")
def download_file(filename):
    return send_file(filename, as_attachment=True)

# ---------------- RUN ----------------

if __name__ == "__main__":
    print("🔥 Professional Column Merge Tool Running...")
    app.run(host="127.0.0.1", port=5000, debug=True)