from flask import Flask, jsonify
import scraper  # calls scraper.main()

app = Flask(__name__)

@app.get("/")
def run():
    try:
        scraper.main()
        return jsonify({"status": "ok"}), 200
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8080)
