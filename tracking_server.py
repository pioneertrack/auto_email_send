from flask import Flask, request, Response
import csv
from datetime import datetime
import os

app = Flask(__name__)
MAP_FILE = "tracking_map.csv"
LOG_FILE = "tracking_log.csv"

@app.route("/track")
def track():
    uid = request.args.get("uid")
    if not uid:
        return Response(status=400)
    remote = request.remote_addr
    ua = request.headers.get("User-Agent", "")
    ts = datetime.utcnow().isoformat()
    # append to log
    try:
        exists = os.path.exists(LOG_FILE)
        with open(LOG_FILE, "a", newline='', encoding="utf-8") as lf:
            writer = csv.writer(lf)
            if not exists:
                writer.writerow(["uid", "remote", "user_agent", "timestamp"])
            writer.writerow([uid, remote, ua, ts])
    except Exception:
        pass
    # optionally return a 1x1 transparent GIF or empty 204
    # We'll return a 1x1 GIF so some mail clients register as an image load
    gif = (b"GIF89a\x01\x00\x01\x00\x80\x00\x00\x00\x00\x00\xff\xff\xff!\xf9\x04\x01\x00\x00\x00\x00,\x00\x00\x00\x00\x01\x00\x01\x00\x00\x02\x02D\x01\x00;")
    return Response(gif, mimetype="image/gif")

@app.route("/map")
def get_map():
    if not os.path.exists(MAP_FILE):
        return Response("No map file", status=404)
    with open(MAP_FILE, "r", encoding="utf-8") as mf:
        return Response(mf.read(), mimetype="text/csv")

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
