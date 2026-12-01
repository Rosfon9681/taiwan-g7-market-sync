import base64
import json
import os
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

# === 請設定你的專屬解密密碼（不會出現在網頁原始碼中）===
# 優先讀取 GitHub Actions 環境變數，本機執行時使用預設密碼
DECRYPT_PASSWORD = os.environ["DECRYPT_PWD"]
SOURCE_HTML = "台股與G7量化預測與歷史回測互動網頁.html"
LAYOUT_STATE_FILE = "layout_release_state.json"

with open(SOURCE_HTML, "rb") as f:
  plaintext = f.read()

layout_meta = {
    "tracked_version": "2026.12.01-v12-public-script-fixed",
    "user_decision": "pending",
    "push_public_layout": False,
    "layout_status_label": "待確認中",
    "changelog": [],
}
if os.path.exists(LAYOUT_STATE_FILE):
  try:
    with open(LAYOUT_STATE_FILE, "r", encoding="utf-8") as lf:
      layout_meta = json.load(lf)
  except Exception:
    pass

salt = os.urandom(16)
iv = os.urandom(12)
kdf = PBKDF2HMAC(
    algorithm=hashes.SHA256(), length=32, salt=salt, iterations=200000
)
key = kdf.derive(DECRYPT_PASSWORD.encode("utf-8"))
ciphertext = AESGCM(key).encrypt(iv, plaintext, None)

payload = json.dumps({
    "salt": base64.b64encode(salt).decode(),
    "iv": base64.b64encode(iv).decode(),
    "data": base64.b64encode(ciphertext).decode(),
    "layout_meta": layout_meta,
})

gate_html = f"""<!DOCTYPE html>
<html lang="zh-TW">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>AES-256 加密安全閘門 | 台股與 G7 量化系統</title>
  <script src="https://cdn.jsdelivr.net/npm/@emailjs/browser@4/dist/email.min.js"></script>
  <style>
    body {{ font-family: system-ui, sans-serif; background: #0f172a; color: #f8fafc; display: flex; justify-content: center; align-items: center; height: 100vh; margin: 0; }}
    .card {{ background: #1e293b; padding: 2rem; border-radius: 12px; box-shadow: 0 10px 25px rgba(0,0,0,.5); width: 90%; max-width: 380px; text-align: center; }}
    input {{ width: 100%; padding: 12px; margin: 10px 0; border-radius: 8px; border: 1px solid #475569; background: #0f172a; color: #fff; font-size: 1rem; text-align: center; box-sizing: border-box; }}
    button {{ width: 100%; padding: 12px; border: none; border-radius: 8px; background: #3b82f6; color: #fff; font-size: 1rem; font-weight: bold; cursor: pointer; margin-top: 8px; }}
    button.secondary {{ background: #334155; font-size: 0.85rem; }}
    .status {{ font-size: 0.85rem; color: #94a3b8; margin-top: 12px; min-height: 1.2em; }}
  </style>
</head>
<body>
  <div class="card">
    <h2>🛡️ 雙因子加密驗證</h2>
    <p style="font-size: 0.85rem; color: #cbd5e1;">需同時輸入信箱動態 OTP 與固定解密密碼</p>
    <input type="text" id="otpInput" placeholder="1. 輸入信箱 8 位動態 OTP" maxlength="8" autocomplete="off">
    <input type="password" id="pwdInput" placeholder="2. 輸入個人固定解密密碼" autocomplete="off">
    <button onclick="unlockDashboard()">解密並載入儀表板</button>
    <button class="secondary" onclick="sendOTP(true)">重新發送動態 OTP 至信箱</button>
    <div class="status" id="statusMsg">正在發送動態 OTP 至您的信箱...</div>
  </div>
  <script id="encrypted-payload" type="application/json">{payload}</script>
  <script>
    const MASTER_SECRET = "Rosfon9735_G7_Quant_2026_SecretKey";
    const EMAILJS_PUBLIC_KEY = "heo6Pc5NFLSEG1D_o";
    const EMAILJS_SERVICE_ID = "service_7nim61h";
    const EMAILJS_TEMPLATE_ID = "template_xw3s4hr";
    emailjs.init(EMAILJS_PUBLIC_KEY);

    function getTimeWindow(o = 0) {{ return Math.floor(Date.now() / 300000) + o; }}
    async function generateOTP(w) {{
      const b = new TextEncoder().encode(MASTER_SECRET + ":" + w);
      const h = await crypto.subtle.digest("SHA-256", b);
      return Array.from(new Uint8Array(h)).map(x => x.toString(36).padStart(2, "0")).join("").toUpperCase().replace(/[^A-Z0-9]/g, "").slice(0, 8);
    }}

    async function sendOTP(force = false) {{
      const c = getTimeWindow(0), l = sessionStorage.getItem("lastSentWindow"), s = document.getElementById("statusMsg");
      if (!force && l === String(c)) {{ s.innerText = "本時段 OTP 已寄出，請至 stevenliou941121@gmail.com 收信"; return; }}
      const code = await generateOTP(c), exp = new Date((c + 1) * 300000).toLocaleTimeString("zh-TW", {{ hour: "2-digit", minute: "2-digit" }});
      emailjs.send(EMAILJS_SERVICE_ID, EMAILJS_TEMPLATE_ID, {{ passcode: code, expire_time: exp, time: exp }}).then(() => {{
        sessionStorage.setItem("lastSentWindow", String(c));
        s.style.color = "#4ade80"; s.innerText = "已寄出動態 OTP（有效期至 " + exp + "）";
      }}).catch(() => {{ s.style.color = "#f87171"; s.innerText = "OTP 發送失敗，請檢查網路"; }});
    }}

    const b64ToBuf = b64 => Uint8Array.from(atob(b64), c => c.charCodeAt(0));

    async function unlockDashboard() {{
      const otp = document.getElementById("otpInput").value.trim().toUpperCase();
      const pwd = document.getElementById("pwdInput").value;
      const s = document.getElementById("statusMsg");
      const v1 = await generateOTP(getTimeWindow(0)), v2 = await generateOTP(getTimeWindow(-1));

      if (otp !== v1 && !(Date.now() % 300000 < 30000 && otp === v2)) {{
        s.style.color = "#f87171"; s.innerText = "動態 OTP 錯誤或已過期"; return;
      }}
      try {{
        s.style.color = "#94a3b8"; s.innerText = "正在執行 AES-256 解密...";
        const payload = JSON.parse(document.getElementById("encrypted-payload").textContent);
        const keyMat = await crypto.subtle.importKey("raw", new TextEncoder().encode(pwd), "PBKDF2", false, ["deriveKey"]);
        const aesKey = await crypto.subtle.deriveKey({{ name: "PBKDF2", salt: b64ToBuf(payload.salt), iterations: 200000, hash: "SHA-256" }}, keyMat, {{ name: "AES-GCM", length: 256 }}, false, ["decrypt"]);
        const decBuf = await crypto.subtle.decrypt({{ name: "AES-GCM", iv: b64ToBuf(payload.iv) }}, aesKey, b64ToBuf(payload.data));
        const htmlStr = new TextDecoder().decode(decBuf);
        document.open(); document.write(htmlStr); document.close();
      }} catch (e) {{
        s.style.color = "#f87171"; s.innerText = "固定解密密碼錯誤，無法還原網頁內容";
      }}
    }}
    window.addEventListener("DOMContentLoaded", () => sendOTP(false));
  </script>
</body>
</html>"""

with open("index.html", "w", encoding="utf-8") as f:
  f.write(gate_html)
print("AES-256 加密 index.html 生成完畢！")
