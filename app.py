from flask import Flask, request, jsonify, send_file
import subprocess
import json
import os
import uuid
import tempfile

app = Flask(__name__)

# Directory to store generated PPT files temporarily
OUTPUT_DIR = tempfile.gettempdir()

@app.route("/", methods=["GET"])
def health():
    return jsonify({"status": "PPT Webhook is running!"})

@app.route("/generate-ppt", methods=["POST"])
def generate_ppt():
    try:
        # Handle both JSON object and JSON string inputs
        raw = request.get_data(as_text=True)
        try:
            data = json.loads(raw)
        except Exception:
            return jsonify({"error": "Could not parse request body as JSON"}), 400

        # If data is still a string (double encoded), parse again
        if isinstance(data, str):
            try:
                data = json.loads(data)
            except Exception:
                return jsonify({"error": "Double-encoded JSON could not be parsed"}), 400

        if not data:
            return jsonify({"error": "No JSON body received"}), 400

        # Validate required fields
        if "slides" not in data or "ppt_title" not in data:
            return jsonify({"error": "Missing required fields: ppt_title, slides"}), 400

        # Generate a unique filename
        file_id = str(uuid.uuid4())
        output_filename = f"presentation_{file_id}.pptx"
        output_path = os.path.join(OUTPUT_DIR, output_filename)

        # Write the slide data to a temp JSON file for Node to read
        json_path = os.path.join(OUTPUT_DIR, f"slidedata_{file_id}.json")
        with open(json_path, "w") as f:
            json.dump(data, f)

        # Call the Node.js PPT builder script
        result = subprocess.run(
            ["node", "build_ppt.js", json_path, output_path],
            capture_output=True,
            text=True,
            timeout=60
        )

        # Clean up the temp JSON file
        if os.path.exists(json_path):
            os.remove(json_path)

        if result.returncode != 0:
            return jsonify({
                "error": "PPT generation failed",
                "details": result.stderr
            }), 500

        if not os.path.exists(output_path):
            return jsonify({"error": "PPT file was not created"}), 500

        # Return the file directly as a download
        return send_file(
            output_path,
            as_attachment=True,
            download_name=f"{data['ppt_title'].replace(' ', '_')}.pptx",
            mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )

    except subprocess.TimeoutExpired:
        return jsonify({"error": "PPT generation timed out"}), 504
    except Exception as e:
        return jsonify({"error": str(e)}), 500


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
