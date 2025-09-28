from flask import Flask, request, jsonify
from flask_cors import CORS
import pandas as pd
import os

app = Flask(__name__)
CORS(app)

DATAFILE = "industry_log.xlsx"
COLUMNS = ["Date","Vehicle","Driver","Item","Type","Quantity","Rate",
            "Total","GST%","CGST","SGST","IGST","TransportCharge","GrandTotal","Supplier","Notes","Time"]


def ensure_datafile():
    if os.path.exists(DATAFILE):
        try:
            df = pd.read_excel(DATAFILE, engine='openpyxl')
            for c in COLUMNS:
                if c not in df.columns:
                    df[c] = ""
            return df.reindex(columns=COLUMNS)
        except Exception:
            return pd.DataFrame(columns=COLUMNS)
    else:
        df = pd.DataFrame(columns=COLUMNS)
        df.to_excel(DATAFILE, index=False, engine='openpyxl')
        return df


@app.route('/')
def health():
    return jsonify({"status": "ok"})


@app.route('/transactions', methods=['GET'])
def list_transactions():
    df = ensure_datafile()
    # Return as records
    records = df.fillna("").to_dict(orient='records')
    return jsonify(records)


@app.route('/transactions', methods=['POST'])
def add_transactions():
    data = request.get_json()
    if not data:
        return jsonify({"error": "No JSON body provided"}), 400
    # Accept either a single record or list
    rows = data if isinstance(data, list) else [data]
    df = ensure_datafile()
    try:
        new_df = pd.DataFrame(rows)
        # Ensure columns are present and in right order
        for c in COLUMNS:
            if c not in new_df.columns:
                new_df[c] = ""
        new_df = new_df.reindex(columns=COLUMNS)
        df = pd.concat([df, new_df], ignore_index=True)
        # Try to coerce numeric columns
        for col in ["Quantity", "Rate", "Total", "GST%", "CGST", "SGST", "IGST", "GrandTotal"]:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
        df.to_excel(DATAFILE, index=False, engine='openpyxl')
        return jsonify({"status": "saved", "added": len(new_df)}), 201
    except Exception as e:
        return jsonify({"error": str(e)}), 500


if __name__ == '__main__':
    # Local debug server
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 5000)))
