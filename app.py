from flask import Flask, render_template, request, send_file
import pandas as pd
from datetime import datetime, timedelta
import os
import uuid
from io import BytesIO

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        file = request.files.get("file")
        if not file:
            return "No file uploaded"

        # ===== SAVE INPUT FILE (TEMP) =====
        input_path = os.path.join(UPLOAD_FOLDER, f"{uuid.uuid4()}.xlsx")
        file.save(input_path)

        try:
            # ===== PROCESS FILE =====
            df = pd.read_excel(input_path, dtype={"Ngày hết hạn": str})

            COL_EXPIRY = "Ngày hết hạn"
            COL_CODE = "Code truy xuất"
            COL_QTY = "Qty in unit of entry"

            df = df.dropna(subset=[COL_EXPIRY, COL_CODE])

            grouped = (
                df.groupby([COL_EXPIRY, COL_CODE], as_index=False)
                  .agg({COL_QTY: "sum"})
            )

            grouped[COL_QTY] = grouped[COL_QTY].abs()

            def extract_julian(code):
                return int(str(code)[6:11])

            grouped["Julian date"] = grouped[COL_CODE].apply(extract_julian)

            def julian_to_date(julian):
                year = 2000 + int(str(julian)[-2:])
                day_of_year = int(str(julian)[:3])
                date = datetime(year, 1, 1) + timedelta(days=day_of_year - 1)
                return date.strftime("%d.%m.%Y")

            grouped["Production date (dd.mm.yyyy)"] = grouped["Julian date"].apply(julian_to_date)

            grouped = grouped.sort_values(
                by=["Ngày hết hạn", "Julian date"],
                ascending=[True, True]
            )

            output = grouped.rename(columns={
                "Ngày hết hạn": "Expiry date",
                "Code truy xuất": "Raw Material Identification No",
                "Qty in unit of entry": "Quantity"
            })

            output = output[
                [
                    "Production date (dd.mm.yyyy)",
                    "Julian date",
                    "Expiry date",
                    "Raw Material Identification No",
                    "Quantity"
                ]
            ]

            # ===== WRITE TO MEMORY (NO FILE) =====
            output_stream = BytesIO()
            output.to_excel(output_stream, index=False)
            output_stream.seek(0)

            return send_file(
                output_stream,
                as_attachment=True,
                download_name="PXK_OUTPUT.xlsx",
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        finally:
            # ===== DELETE INPUT FILE =====
            if os.path.exists(input_path):
                os.remove(input_path)

    return render_template("index.html")


if __name__ == "__main__":
    import os
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)