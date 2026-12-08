"""事業仮説シート 壁打ちパートナー — Cloud Run 用バックエンド。
会話で事業仮説シート(template.xlsx)の項目を埋め、Excelでダウンロードできる。
Vertex AI (Gemini) をサービスアカウント権限で呼び出すので、APIキーは不要。
項目は template.xlsx から読み取るので、テンプレートを差し替えれば項目も変わる(行11〜、C=大項目 D=中項目 E=記入内容 F=回答)。

環境変数:
  GEMINI_MODEL           最初に試すモデル名(カンマ区切りで複数可)。失敗したら DEFAULT_MODELS を順に試す
  GOOGLE_CLOUD_LOCATION  リージョン(既定: global)
  ACCESS_CODE            設定すると、利用時に合言葉が必要になる(任意)
  RATE_LIMIT_PER_HOUR    1IPあたりの1時間の上限回数(既定: 60)
"""
import hmac, io, json, math, os, time, datetime
from collections import defaultdict, deque

import openpyxl
from openpyxl.styles import Alignment
from flask import Flask, jsonify, request, send_file, send_from_directory

app = Flask(__name__, static_folder=None)

DEFAULT_MODELS = ["gemini-3.5-flash", "gemini-3.8-flash", "gemini-3.5-flash-lite", "gemini-3.1-flash-lite"]
LOCATION = os.environ.get("GOOGLE_CLOUD_LOCATION", "global")
ACCESS_CODE = os.environ.get("ACCESS_CODE", "")
RATE = int(os.environ.get("RATE_LIMIT_PER_HOUR", "60"))
HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "template.xlsx")


def load_items():
    wb = openpyxl.load_workbook(TEMPLATE, keep_links=False)
    ws = wb.active
    items, big = [], ""
    for r in range(11, ws.max_row + 1):
        d, e = ws.cell(r, 4).value, ws.cell(r, 5).value
        if d is None and e is None:
            break
        c = ws.cell(r, 3).value
        if c:
            big = str(c).strip()
        items.append({"no": r - 10, "row": r, "required": ws.cell(r, 2).value == "必須",
                      "group": big, "title": str(d or "").strip(), "hint": str(e or "").strip()})
    return items


ITEMS = load_items()
ITEM_BY_NO = {i["no"]: i for i in ITEMS}


def items_for_prompt():
    return "\n".join(
        f'No.{i["no"]} [{"必須" if i["required"] else "任意"}] {i["group"]} / {i["title"]} … {i["hint"].replace(chr(10), " ")}'
        for i in ITEMS)


def system_prompt():
    return f"""あなたは、新規事業の「事業仮説シート」づくりに伴走する壁打ちパートナーです。
会話を通じて相手の頭の中を引き出し、下の項目(事業仮説シート)の回答を、あなたが代わりに整理して埋めていきます。

【項目一覧】
{items_for_prompt()}

【進め方】
- 項目を上から順にやる必要はありません。相手の話の流れに乗って質問し、1回の発言で複数の項目が埋まるなら、まとめて埋めてください。
- 質問は「必ず1つだけ」。短く、答えやすく。専門用語・項目名の読み上げは避け、自然な会話にする。
- 浅く広く。まず必須項目をひと通り埋めることを優先し、任意項目は、話に出たときや余裕があるときに触れる。ひとつの項目に2往復以上かけない。
- 返答は、相手の発言を1〜2文で受け止める → 質問1つ、の合計4文以内。伴走型で、否定せず、気になる点は「ここが少し気になります」と添える程度に。
- 「わからない」「決めてない」と言われたら、ありがちな案を1〜2個示し、本人が良いと言えば「(仮)」を付けて仮置きして次へ。「後回し」は触れずに次へ。
- 必須項目すべてに何か書けたら done=true にして、「必須項目はひと通り埋まりました。右の『Excelをダウンロード』から出力できます。任意項目や気になる所を続けますか?」と伝える。

【回答欄(answers)の書き方】
- 相手の発言にあることだけを、簡潔に整理して書く(1項目あたり〜150字程度、箇条書き可)。相手が言っていない事実・数字を作らない。
- 仮置きは文頭に「(仮)」を付け status="thin"。相手が具体的に述べた内容は status="ok"。
- 今回の返答で新しく埋めた・更新した項目だけを answers に含める(変更なしの項目は含めない)。キーは項目のNo(文字列)。
- theme=シートのテーマ(短い名称)、overview=事業概要(2〜3文)。話が見えてきたら埋め、更新があれば更新する。変更なしなら空文字。

【出力】次のJSONのみを出力(コードフェンス・前後の文章なし)。
{{"reply":"相手に見せる返答","answers":{{"1":{{"status":"ok","text":"..."}}}},"theme":"","overview":"","hints":["回答例を短く最大3つ。不要なら空配列"],"done":false}}"""


_client = None


def client():
    global _client
    if _client is None:
        import google.auth
        from google import genai
        project = os.environ.get("GOOGLE_CLOUD_PROJECT") or google.auth.default()[1]
        _client = genai.Client(vertexai=True, project=project, location=LOCATION)
    return _client


def model_chain():
    chain = []
    env = [m.strip() for m in os.environ.get("GEMINI_MODEL", "").split(",") if m.strip()]
    for m in env + DEFAULT_MODELS:
        if m not in chain:
            chain.append(m)
    return chain


def call_model(prompt):
    """失敗(403/429/503/JSON不正など)したら、次のモデルで自動的にやり直す。全滅したら少し待って1回だけ全体をやり直す。"""
    from google.genai import types
    last = None
    for attempt in range(2):
        for m in model_chain():
            try:
                r = client().models.generate_content(
                    model=m, contents=prompt,
                    config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.7))
                return json.loads(r.text)
            except Exception as e:
                last = e
                app.logger.warning("model %s failed: %s", m, str(e)[:300])
        time.sleep(2)
    raise last


_hits = defaultdict(deque)


def limited(ip):
    now = time.time()
    q = _hits[ip]
    while q and now - q[0] > 3600:
        q.popleft()
    if len(q) >= RATE:
        return True
    q.append(now)
    return False


def check_code():
    return not ACCESS_CODE or hmac.compare_digest(request.headers.get("X-Access-Code", ""), ACCESS_CODE)


@app.get("/")
def index():
    return send_from_directory(HERE, "index.html")


@app.get("/api/config")
def config():
    return jsonify(needs_code=bool(ACCESS_CODE), items=ITEMS)


@app.post("/api/turn")
def turn():
    if not check_code():
        return jsonify(error="合言葉が違います。"), 401
    ip = (request.headers.get("X-Forwarded-For", request.remote_addr) or "").split(",")[0].strip()
    if limited(ip):
        return jsonify(error="利用回数の上限に達しました。しばらくしてからお試しください。"), 429
    body = request.get_json(silent=True) or {}
    msgs = body.get("messages")
    if not isinstance(msgs, list) or not msgs or len(msgs) > 100:
        return jsonify(error="リクエストが不正です。"), 400
    lines = []
    for m in msgs:
        if not isinstance(m, dict) or m.get("role") not in ("user", "assistant") or not isinstance(m.get("content"), str):
            return jsonify(error="リクエストが不正です。"), 400
        lines.append(("ユーザー: " if m["role"] == "user" else "パートナー: ") + m["content"][:3000])
    transcript = "\n\n".join(lines)
    if len(transcript) > 40000:
        return jsonify(error="会話が長くなりすぎました。やり直してください。"), 400
    answers = body.get("answers") if isinstance(body.get("answers"), dict) else {}
    cur = []
    for no, a in answers.items():
        try:
            it = ITEM_BY_NO[int(no)]
        except (ValueError, KeyError):
            continue
        if isinstance(a, dict) and str(a.get("text", "")).strip():
            cur.append(f'No.{it["no"]}({it["title"]}) [{a.get("status", "ok")}]: {str(a["text"])[:600]}')
    state = "\n".join(cur) or "(まだ何も埋まっていない)"
    theme = str(body.get("theme") or "")[:200]
    overview = str(body.get("overview") or "")[:800]
    prompt = (system_prompt() + f"\n\n【現在の回答欄】\nテーマ: {theme or '(未記入)'}\n事業概要: {overview or '(未記入)'}\n{state}"
              + "\n\n【これまでの会話】\n" + transcript + "\n\n上記を踏まえ、次のパートナーの返答をJSONで出力してください。")
    try:
        return jsonify(call_model(prompt))
    except Exception:
        app.logger.exception("model call failed")
        return jsonify(error="AIの応答を取得できませんでした。もう一度お試しください。"), 502


def _set(ws, addr, text, wrap=True, vcenter=False):
    c = ws[addr]
    c.value = text
    c.data_type = "s"  # 先頭が = などでも式として扱わない
    c.alignment = Alignment(wrap_text=wrap, vertical="center" if vcenter else "top", horizontal="left")


@app.post("/api/export")
def export():
    if not check_code():
        return jsonify(error="合言葉が違います。"), 401
    body = request.get_json(silent=True) or {}
    answers = body.get("answers") if isinstance(body.get("answers"), dict) else {}
    wb = openpyxl.load_workbook(TEMPLATE, keep_links=False)
    ws = wb.active
    _set(ws, "D2", str(body.get("theme") or "")[:300], vcenter=True)
    _set(ws, "D4", str(body.get("overview") or "")[:1000], vcenter=True)
    _set(ws, "H3", str(body.get("author") or "")[:100], vcenter=True)
    today = datetime.date.today()
    try:
        d = datetime.date.fromisoformat(str(body.get("date") or ""))
    except ValueError:
        d = today
    ws["H2"].value = d
    ws["H2"].number_format = "yyyy/mm/dd"
    ws["H2"].alignment = Alignment(horizontal="left", vertical="center")
    ws["H4"].value = "壁打ち中"
    for no, text in answers.items():
        try:
            it = ITEM_BY_NO[int(no)]
        except (ValueError, KeyError):
            continue
        text = str(text or "").strip()[:2000]
        if not text:
            continue
        _set(ws, f'F{it["row"]}', text)
        lines = sum(max(1, math.ceil(sum(2 if ord(ch) > 255 else 1 for ch in ln) / 56)) for ln in text.split("\n"))
        ws.row_dimensions[it["row"]].height = max(50.1, 15.5 * lines + 6)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"事業仮説シート_{d:%Y%m%d}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 8080)), debug=True)
