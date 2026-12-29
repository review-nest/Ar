import io
import re
import base64
from urllib.parse import urlparse
from urllib.request import urlopen
from flask import Flask, render_template, request, send_file, jsonify
from google_play_scraper import reviews, Sort, app as play_app

app = Flask(__name__)
# badi PDF ko bhi server accept kare
app.config["MAX_FORM_MEMORY_SIZE"] = 50 * 1024 * 1024

MAX_FETCH = 50000


def extract_package_id(text):
    m = re.search(r"id=([a-zA-Z0-9_.]+)", text)
    return m.group(1) if m else text


def match_keyword(comment, keyword):
    if all(not ch.isalnum() for ch in keyword):
        m = re.search(r"([^\w\s]+)$", comment)
        return bool(m) and m.group(1) == keyword
    pattern = r"(?<!\w)" + re.escape(keyword.lower()) + r"(?!\w)"
    return re.search(pattern, comment.lower()) is not None


def fetch_reviews(package, date, rating, keywords):
    data, token, scanned = [], None, 0
    while scanned < MAX_FETCH:
        try:
            result, token = reviews(package, lang="en", country="in",
                                    sort=Sort.NEWEST, count=200,
                                    continuation_token=token)
        except Exception as e:
            print("Fetch error:", e)
            break
        if not result:
            break
        for r in result:
            scanned += 1
            day = r["at"].strftime("%Y-%m-%d")
            if day < date:
                return data
            if day != date:
                continue
            if rating and str(r.get("score")) != rating:
                continue
            text = str(r.get("content") or "").strip()
            if keywords and not any(match_keyword(text, k) for k in keywords):
                continue
            data.append({"name": r.get("userName") or "User",
                         "rating": r.get("score") or 0,
                         "date": day,
                         "avatar": r.get("userImage"),
                         "text": text})
        if token is None or getattr(token, "token", True) is None:
            break
    return data


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/reviews", methods=["POST"])
def get_reviews():
    package = extract_package_id(request.form.get("package", "").strip())
    date = request.form.get("date", "")
    if not package or not date:
        return jsonify(error="Link aur date dono bharein."), 400
    try:
        info = play_app(package, lang="en", country="in")
    except Exception:
        return jsonify(error="App nahi mila. Link check karein."), 404
    keywords = [k.strip() for k in request.form.get("keyword", "").splitlines() if k.strip()]
    rating = request.form.get("rating", "")
    data = fetch_reviews(package, date, rating, keywords)
    return jsonify(title=info.get("title", package), icon=info.get("icon"),
                   package=package, date=date, reviews=data,
                   filters={"rating": rating, "keywords": ", ".join(keywords)})


# Play Store ki photos apne server se, taaki PDF mein bhi aa sakein
@app.route("/img")
def image():
    url = request.args.get("url", "")
    u = urlparse(url)
    if u.scheme != "https" or not (u.hostname or "").endswith(".googleusercontent.com"):
        return "Invalid image", 400
    try:
        with urlopen(url, timeout=10) as r:
            kind = r.headers.get_content_type()
            body = r.read(2 * 1024 * 1024)
    except Exception:
        return "Image not found", 404
    if kind not in ("image/png", "image/jpeg", "image/webp", "image/gif"):
        return "Invalid image", 400
    return send_file(io.BytesIO(body), mimetype=kind, max_age=86400)


@app.route("/download-pdf", methods=["POST"])
def download_pdf():
    try:
        pdf = base64.b64decode(request.form.get("data", "").split(",")[-1])
    except Exception:
        return "Invalid PDF", 400
    if not pdf.startswith(b"%PDF"):
        return "Invalid PDF", 400
    name = re.sub(r"[^\w\-]+", "_", request.form.get("name", "")).strip("_") or "reviews"
    return send_file(io.BytesIO(pdf), mimetype="application/pdf",
                     as_attachment=True, download_name=name + ".pdf")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
