from gps_inter_risk import app
from pathlib import Path

if __name__ == "__main__":
    app.run(debug=False, use_reloader=False, threaded=False, host="127.0.0.1", port=5001)


