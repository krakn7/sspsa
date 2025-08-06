from flask import Flask, Response, stream_with_context, request, jsonify, send_from_directory, send_file
import threading, queue
from test import run_market_analysis
import json, time
import os
import glob
from datetime import datetime
from chart_generation import generate_sourcing_table_for_asin

app = Flask(__name__)

@app.route("/")
def home():
    """Serve the frontend page with the progress bar."""
    return send_from_directory("static", "index.html")

@app.route("/analyze", methods=["POST"])
def analyze():
    data = request.json
    keyword = data.get("keyword")
    if not keyword:
        return jsonify({"error": "Keyword is required"}), 400
    result = run_market_analysis(keyword, headless=False)
    
    # Check if Excel file was created
    excel_exists = os.path.exists('result.xlsx')
    
    return jsonify({
        "result": result,
        "excel_available": excel_exists,
        "excel_url": "/download/excel" if excel_exists else None
    })

@app.route("/download/excel")
def download_excel():
    """Download the Excel file if it exists."""
    if os.path.exists('result.xlsx'):
        return send_file(
            'result.xlsx',
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name='result.xlsx'
        )
    else:
        return jsonify({"error": "Excel file not found"}), 404

@app.route("/generate_sourcing_table", methods=["POST"])
def generate_sourcing_table():
    """Generate a product sourcing table for a given ASIN."""
    data = request.json
    asin = data.get("asin")
    
    if not asin:
        return jsonify({"error": "ASIN is required"}), 400
    
    output_file = None
    error_message = None
    
    try:
        # Generate the sourcing table
        output_file = generate_sourcing_table_for_asin(asin)
        success = True
    except Exception as e:
        error_message = str(e)
        success = False
        
        # Even if there was an error, check if a file was created
        # Look for files matching the pattern: sourcing_table_{asin}_{timestamp}.xlsx
        
        # Get today's date for pattern matching
        today = datetime.now().strftime("%Y%m%d")
        pattern = f"sourcing_table_{asin.upper()}_{today}_*.xlsx"
        matching_files = glob.glob(pattern)
        
        if matching_files:
            # Get the most recent file (in case multiple exist)
            output_file = max(matching_files, key=os.path.getctime)
            print(f"Found existing file despite error: {output_file}")
    
    # Prepare response
    response_data = {}
    
    if output_file and os.path.exists(output_file):
        response_data.update({
            "filename": output_file,
            "download_url": f"/download/sourcing_table/{output_file}",
            "file_available": True
        })
    else:
        response_data["file_available"] = False
    
    if success:
        response_data["success"] = True
    else:
        response_data["success"] = False
        response_data["error"] = error_message
        
        # If we have a file despite the error, indicate partial success
        if response_data.get("file_available"):
            response_data["partial_success"] = True
            response_data["message"] = "Process encountered errors but partial data was saved. File is available for download."
    
    return jsonify(response_data)

@app.route("/download/sourcing_table/<filename>")
def download_sourcing_table(filename):
    """Download a generated sourcing table file."""
    # Validate filename to prevent directory traversal
    if not filename.startswith("sourcing_table_") or not filename.endswith(".xlsx"):
        return jsonify({"error": "Invalid filename"}), 400
    
    if os.path.exists(filename):
        return send_file(
            filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=filename
        )
    else:
        return jsonify({"error": "File not found"}), 404

def run_market_analysis_stream(keyword):
    """Run market analysis in a background thread and stream progress via SSE."""
    q: "queue.Queue[dict]" = queue.Queue()

    def progress_cb(done: int, total: int):
        try:
            percent = int(done / total * 100) if total else 0
            q.put({'progress': percent})
        except Exception:
            pass  # avoid crashing on progress errors

    def worker():
        # Run the heavy analysis; when it finishes, signal completion
        result = run_market_analysis(keyword, headless=False, progress_callback=progress_cb)
        excel_exists = os.path.exists('result.xlsx')
        q.put({
            'done': True, 
            'excel_available': excel_exists,
            'excel_url': "/download/excel" if excel_exists else None,
            'records_count': len(result) if result else 0
        })

    threading.Thread(target=worker, daemon=True).start()

    # Generator loop: yield each event as it arrives
    while True:
        data = q.get()
        yield f"data: {json.dumps(data)}\n\n"
        if data.get('done'):
            break

@app.route("/analyze/stream", methods=["GET", "POST"])
def analyze_stream():
    # Allow both GET ?keyword=foo (for SSE/EventSource) and POST {"keyword": "foo"}
    keyword = request.args.get("keyword") or (request.json or {}).get("keyword")
    if not keyword:
        return jsonify({"error": "Keyword required"}), 400
    return Response(
        stream_with_context(run_market_analysis_stream(keyword)),
        mimetype="text/event-stream",
    )

if __name__ == "__main__":
    app.run(host='0.0.0.0', port=5000)
