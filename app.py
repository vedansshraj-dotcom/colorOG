from datetime import datetime
import json
import os
from pathlib import Path
import tempfile
import urllib.error
import urllib.request
import uuid
import zipfile
from flask import Flask, jsonify, render_template_string, request, send_from_directory
from werkzeug.utils import secure_filename
from color_engine import process_workbook

BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"
ENV_PATH = BASE_DIR / ".env"
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)


def load_local_env(env_path: Path) -> None:
    if not env_path.exists():
        return
    for raw in env_path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        key = k.strip()
        val = v.strip().strip('"').strip("'")
        if key:
            os.environ[key] = val


load_local_env(ENV_PATH)

app = Flask(__name__, static_folder="static")

HTML = """
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>VAT Color Studio</title>
  <link rel="stylesheet" href="/static/style.css">
</head>
<body>
  <div class="container">
    <div class="header">
      <div>
        <h1>VAT Excel Color Studio</h1>
        <p class="subtitle">Drop one or more .xlsx files, speak or type temporary rules in Hinglish/English, download sheets or ZIP</p>
      </div>
    </div>

    <form class="card" method="post" enctype="multipart/form-data">
      <div class="dropzone" id="dropZone">
        <div><strong>Drag &amp; drop multiple .xlsx files here</strong> or click to browse</div>
        <input id="fileInput" type="file" name="files" accept=".xlsx" multiple hidden>
        <div class="file-list" id="fileList"></div>
      </div>

      <div class="grid-2">
        <div>
          <div class="label-row">
            <label for="rules">Extra rules (temporary for this batch)</label>
            <button type="button" class="mic-btn" id="micBtn" aria-pressed="false" title="Bolne ke liye dabao">
              <svg width="14" height="14" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true">
                <path d="M12 14a3 3 0 0 0 3-3V5a3 3 0 0 0-6 0v6a3 3 0 0 0 3 3zm5-3a5 5 0 0 1-10 0H5a7 7 0 0 0 6 6.92V21h2v-3.08A7 7 0 0 0 19 11h-2z"/>
              </svg>
              <span id="micLabel">Mike</span>
              <span class="eq-bars" aria-hidden="true"><span></span><span></span><span></span></span>
            </button>
          </div>
          <textarea id="rules" name="rules" placeholder="Example:&#10;dark_blue ko black kar de&#10;amount ko 1.2 se divide karke VAT Net column bana de&#10;har mahine stripe ka sum end column me likh de">{{ rules_text }}</textarea>
          <div class="voice-status" id="voiceStatus"></div>
        </div>
      </div>

      <div class="actions">
        <button type="submit">Process &amp; Generate Downloads</button>
        <span class="hint">Supports batch .xlsx uploads; originals stay untouched in uploads/</span>
      </div>
    </form>

    {% if results %}
    <div class="card results">
      <div class="results-head">
        <h2 style="margin:0;">Processed Files ({{ results|length }})</h2>
        {% if zip_file %}
        <a class="zip-btn" href="/download/{{ zip_file }}" download>Download All (.ZIP)</a>
        {% endif %}
      </div>
      {% for r in results %}
      <div class="result-item">
        <a href="/download/{{ r.output_file }}" download>{{ r.output_file }}</a>
        <span class="badge {% if r.rule_source == 'fallback' %}fallback{% endif %}">{{ r.rule_source }}</span>
        <div class="meta">Counts: {{ r.counts }}</div>
        <div class="meta">Added columns: {{ r.added_columns }}</div>
        {% if r.groq_error %}
        <div class="meta" style="color:var(--warn);">Groq note: {{ r.groq_error[:140] }}</div>
        {% endif %}
      </div>
      {% endfor %}
    </div>
    {% endif %}
  </div>

  <script>
    const dz = document.getElementById("dropZone");
    const fi = document.getElementById("fileInput");
    const fl = document.getElementById("fileList");
    let queuedFiles = [];

    function syncInputFiles() {
      const dt = new DataTransfer();
      queuedFiles.forEach(f => dt.items.add(f));
      fi.files = dt.files;
      renderList();
    }

    function renderList() {
      if (!queuedFiles.length) {
        fl.innerHTML = "";
        return;
      }
      fl.innerHTML = queuedFiles.map(f => '<span class="file-chip">' + f.name + '</span>').join("");
    }

    dz.onclick = e => {
      if (e.target === fi) return;
      fi.value = "";
      fi.click();
    };
    dz.ondragover = e => { e.preventDefault(); dz.classList.add("dragover"); };
    dz.ondragleave = () => dz.classList.remove("dragover");
    dz.ondrop = e => {
      e.preventDefault();
      dz.classList.remove("dragover");
      const incoming = [...e.dataTransfer.files].filter(f => f.name.toLowerCase().endsWith(".xlsx"));
      const seen = new Set(queuedFiles.map(f => f.name + ":" + f.size));
      incoming.forEach(f => {
        const k = f.name + ":" + f.size;
        if (!seen.has(k)) {
          seen.add(k);
          queuedFiles.push(f);
        }
      });
      syncInputFiles();
    };
    fi.onchange = () => {
      queuedFiles = [...fi.files];
      renderList();
    };

    const micBtn = document.getElementById("micBtn");
    const micLabel = document.getElementById("micLabel");
    const voiceStatus = document.getElementById("voiceStatus");
    const rulesBox = document.getElementById("rules");
    const SpeechRec = window.SpeechRecognition || window.webkitSpeechRecognition;
    const hasRecorder = Boolean(navigator.mediaDevices && navigator.mediaDevices.getUserMedia && window.MediaRecorder);

    let mode = null; // "speech" | "whisper"
    let listening = false;
    let committed = "";
    let rec = null;
    let mediaRecorder = null;
    let audioChunks = [];
    let audioStream = null;

    function setUi(state, msg) {
      listening = state === "listening";
      micBtn.classList.toggle("listening", state === "listening");
      micBtn.classList.toggle("transcribing", state === "transcribing");
      micBtn.disabled = state === "transcribing";
      micBtn.setAttribute("aria-pressed", listening ? "true" : "false");
      micLabel.textContent =
        state === "listening" ? "Stop" :
        state === "transcribing" ? "Transcribing..." : "Mike";

      voiceStatus.classList.toggle("active", state === "listening");
      voiceStatus.classList.toggle("processing", state === "transcribing");
      if (msg) voiceStatus.textContent = msg;
    }

    function appendRuleText(text) {
      const clean = (text || "").trim();
      if (!clean) return;
      const current = rulesBox.value;
      const sep = current && !current.endsWith(String.fromCharCode(10)) && !current.endsWith(" ") ? "\n" : "";
      rulesBox.value = current + (sep === "\n" ? String.fromCharCode(10) : sep) + clean;
      committed = rulesBox.value;
    }

    async function startWhisperRecording() {
      if (!hasRecorder) {
        setUi("idle", "Is browser mein mic recording supported nahi hai.");
        return;
      }
      try {
        audioStream = await navigator.mediaDevices.getUserMedia({ audio: true });
        audioChunks = [];
        mediaRecorder = new MediaRecorder(audioStream);
        mediaRecorder.ondataavailable = e => {
          if (e.data && e.data.size > 0) audioChunks.push(e.data);
        };
        mediaRecorder.onstop = async () => {
          if (audioStream) {
            audioStream.getTracks().forEach(t => t.stop());
            audioStream = null;
          }
          const blob = new Blob(audioChunks, { type: mediaRecorder.mimeType || "audio/webm" });
          if (!blob.size) {
            setUi("idle", "Koi audio capture nahi hua.");
            return;
          }
          setUi("transcribing", "Whisper se text bana raha hoon...");
          try {
            const fd = new FormData();
            fd.append("audio", blob, "voice.webm");
            const resp = await fetch("/transcribe", { method: "POST", body: fd });
            const data = await resp.json();
            if (!resp.ok || data.error) {
              setUi("idle", "Transcribe error: " + (data.error || resp.status));
              return;
            }
            appendRuleText(data.text);
            setUi("idle", data.text ? "Likha gaya: " + data.text : "Koi speech detect nahi hui.");
          } catch (err) {
            setUi("idle", "Transcribe failed: " + err.message);
          }
        };
        mode = "whisper";
        mediaRecorder.start();
        setUi("listening", "REC — Recording ON (Whisper)... bol ke Stop dabao.");
      } catch (err) {
        setUi("idle", "Mic permission/device error: " + err.message);
      }
    }

    function startSpeechRecognition() {
      rec = new SpeechRec();
      rec.lang = "hi-IN";
      rec.continuous = true;
      rec.interimResults = true;
      rec.maxAlternatives = 1;
      committed = rulesBox.value;
      mode = "speech";

      rec.onstart = () => setUi("listening", "LIVE — Sun raha hoon... jo bolo likhta jayega.");
      rec.onresult = event => {
        let finalChunk = "";
        let interimChunk = "";
        for (let i = event.resultIndex; i < event.results.length; i++) {
          const text = event.results[i][0].transcript;
          if (event.results[i].isFinal) finalChunk += text + " ";
          else interimChunk += text;
        }
        if (finalChunk.trim()) {
          const sep = committed && !committed.endsWith(String.fromCharCode(10)) && !committed.endsWith(" ") ? "\n" : "";
          committed = committed + (sep === "\n" ? String.fromCharCode(10) : sep) + finalChunk.trim();
        }
        const previewSep = committed && interimChunk.trim() ? "\n" : "";
        rulesBox.value = committed + (interimChunk.trim() ? (previewSep === "\n" ? String.fromCharCode(10) : previewSep) + interimChunk.trim() : "");
        voiceStatus.textContent = (finalChunk || interimChunk || "").trim()
          ? "LIVE — Likha gaya: " + (finalChunk || interimChunk).trim()
          : "LIVE — Sun raha hoon...";
      };
      rec.onerror = event => {
        if (event.error === "no-speech") return;
        listening = false;
        if ((event.error === "network" || event.error === "service-not-allowed") && hasRecorder) {
          setUi("transcribing", "Chrome speech blocked — Whisper recording pe switch kar raha hoon...");
          startWhisperRecording();
          return;
        }
        const hints = {
          "not-allowed": "Chrome mic permission blocked hai — address bar ke icon se Allow karo.",
          "audio-capture": "Windows mein koi active mic/input device nahi mila.",
          "network": "Chrome speech server reach nahi ho raha."
        };
        setUi("idle", hints[event.error] || ("Mike error: " + event.error));
      };
      rec.onend = () => {
        if (listening && mode === "speech") {
          try { rec.start(); return; } catch (_) {}
        }
        setUi("idle");
      };

      try {
        rec.start();
      } catch (err) {
        if (hasRecorder) startWhisperRecording();
        else setUi("idle", "Mike start nahi hua: " + err.message);
      }
    }

    if (!SpeechRec && !hasRecorder) {
      micBtn.disabled = true;
      micLabel.textContent = "Mike N/A";
      voiceStatus.textContent = "Chrome / Edge open karo voice typing ke liye.";
    } else {
      micBtn.onclick = () => {
        if (listening) {
          listening = false;
          if (mode === "whisper" && mediaRecorder && mediaRecorder.state !== "inactive") {
            setUi("transcribing", "Audio bhej raha hoon...");
            mediaRecorder.stop();
          } else if (mode === "speech" && rec) {
            rec.stop();
            setUi("idle", "Mike band.");
          }
          mode = null;
          return;
        }
        if (SpeechRec) startSpeechRecognition();
        else startWhisperRecording();
      };
    }
  </script>
</body>
</html>
"""


@app.route("/transcribe", methods=["POST"])
def transcribe():
    load_local_env(ENV_PATH)
    api_key = (os.environ.get("GROQ_API_KEY") or "").strip()
    if not api_key:
        return jsonify({"error": "GROQ_API_KEY missing"}), 400

    audio = request.files.get("audio")
    if not audio:
        return jsonify({"error": "No audio received"}), 400

    suffix = Path(audio.filename or "voice.webm").suffix or ".webm"
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        audio.save(tmp.name)
        tmp_path = Path(tmp.name)

    try:
        boundary = f"----WebKitFormBoundary{uuid.uuid4().hex}"
        file_bytes = tmp_path.read_bytes()
        body = (
            f"--{boundary}\r\n"
            f'Content-Disposition: form-data; name="file"; filename="voice{suffix}"\r\n'
            f"Content-Type: application/octet-stream\r\n\r\n"
        ).encode("utf-8") + file_bytes + (
            f"\r\n--{boundary}\r\n"
            f'Content-Disposition: form-data; name="model"\r\n\r\n'
            f"whisper-large-v3-turbo\r\n"
            f"--{boundary}--\r\n"
        ).encode("utf-8")

        req = urllib.request.Request(
            "https://api.groq.com/openai/v1/audio/transcriptions",
            data=body,
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": f"multipart/form-data; boundary={boundary}",
                "User-Agent": "vat-color-studio/1.3",
            },
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=35) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        return jsonify({"text": (data.get("text") or "").strip()})
    except urllib.error.HTTPError as e:
        detail = e.read().decode("utf-8", errors="ignore")[:200]
        return jsonify({"error": f"Groq HTTP {e.code}: {detail}"}), 502
    except Exception as e:
        return jsonify({"error": str(e)}), 500
    finally:
        tmp_path.unlink(missing_ok=True)


@app.route("/", methods=["GET", "POST"])
def index():
    load_local_env(ENV_PATH)
    results = []
    zip_file = None
    rules_text = ""
    if request.method == "POST":
        rules_text = request.form.get("rules", "")
        uploaded = [f for f in request.files.getlist("files") if f and f.filename.lower().endswith(".xlsx")]

        for idx, f in enumerate(uploaded, start=1):
            safe = secure_filename(f.filename) or f"workbook_{idx}.xlsx"
            in_path = UPLOAD_DIR / safe
            f.save(in_path)
            out_name = f"{in_path.stem}_colored.xlsx"
            out_path = OUTPUT_DIR / out_name
            res = process_workbook(in_path, out_path, rules_text)
            results.append(res)

        if len(results) > 1:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            zip_name = f"vat_colored_batch_{stamp}.zip"
            zip_path = OUTPUT_DIR / zip_name
            with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for r in results:
                    fp = OUTPUT_DIR / r["output_file"]
                    if fp.exists():
                        zf.write(fp, arcname=r["output_file"])
            zip_file = zip_name

    return render_template_string(HTML, results=results, zip_file=zip_file, rules_text=rules_text)


@app.route("/favicon.ico")
def favicon():
    return ("", 204)


@app.route("/download/<path:filename>")
def download(filename):
    return send_from_directory(OUTPUT_DIR, filename, as_attachment=True)


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)
