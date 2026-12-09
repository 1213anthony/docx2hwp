"""Upload page: Word (docx) in, template-styled HWPX out. Needs no Hangul, so it runs on any server.

Settings (environment variables):
  TEMPLATE_HWPX   path of the default template (.hwpx); default /etc/secrets/template.hwpx
                  (or the same path + ".b64" holding the file as base64 text)
  APP_PASSWORD    if set, the page asks for this password
  PROFILE         profile name or JSON path (default rne2026)

Run locally:   python -m docx2hwp.web          (http://127.0.0.1:8000)
On a server:   gunicorn docx2hwp.web:app
"""
from __future__ import annotations

import base64
import hmac
import json
import os
import shutil
import tempfile
import urllib.parse
import zipfile

from flask import Flask, Response, request, send_file

from .builder import BuildError, Builder

PROFILE_DIR = os.path.join(os.path.dirname(__file__), "profiles")
MAX_MB = 60

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_MB * 1024 * 1024


def _profile() -> dict:
    name = os.environ.get("PROFILE", "rne2026")
    path = name if os.path.isfile(name) else os.path.join(PROFILE_DIR, name + ".json")
    with open(path, encoding="utf-8") as f:
        return json.load(f)


_decoded: dict[str, str] = {}


def _default_template() -> str | None:
    """The default template: TEMPLATE_HWPX itself, or TEMPLATE_HWPX + '.b64' holding it as base64
    text (hosts such as Render only take secret files as pasted text)."""
    p = os.environ.get("TEMPLATE_HWPX", "/etc/secrets/template.hwpx")
    if os.path.isfile(p):
        return p
    b64 = p + ".b64"
    if not os.path.isfile(b64):
        return None
    if b64 not in _decoded:
        with open(b64, encoding="ascii", errors="ignore") as f:
            data = base64.b64decode("".join(f.read().split()))
        out = os.path.join(tempfile.gettempdir(), "docx2hwp_template.hwpx")
        with open(out, "wb") as f:
            f.write(data)
        if not _is_zip_with(out, "Contents/section0.xml"):
            return None
        _decoded[b64] = out
    return _decoded[b64]


def _password_ok(given: str) -> bool:
    want = os.environ.get("APP_PASSWORD", "")
    return not want or hmac.compare_digest(given.encode(), want.encode())


def _error(msg: str, code: int = 400) -> Response:
    return Response(msg, status=code, mimetype="text/plain; charset=utf-8")


def _is_zip_with(path: str, member: str) -> bool:
    try:
        with zipfile.ZipFile(path) as z:
            return member in z.namelist()
    except zipfile.BadZipFile:
        return False


@app.get("/")
def index():
    html = PAGE.replace("{{HAS_TEMPLATE}}", "true" if _default_template() else "false") \
               .replace("{{NEEDS_PASSWORD}}", "true" if os.environ.get("APP_PASSWORD") else "false") \
               .replace("{{MAX_MB}}", str(MAX_MB))
    return Response(html, mimetype="text/html; charset=utf-8")


@app.post("/convert")
def convert():
    if not _password_ok(request.form.get("password", "")):
        return _error("비밀번호가 틀렸습니다.", 403)
    doc = request.files.get("docx")
    if not doc or not doc.filename:
        return _error("Word 파일(.docx)을 골라 주세요.")
    tmp = tempfile.mkdtemp(prefix="docx2hwp_web_")
    try:
        src = os.path.join(tmp, "in.docx")
        doc.save(src)
        if not _is_zip_with(src, "word/document.xml"):
            return _error("올린 파일이 Word(.docx) 파일이 아닙니다. .doc 파일이면 Word에서 .docx로 저장해 주세요.")

        tpl_up = request.files.get("template")
        if tpl_up and tpl_up.filename:
            tpl = os.path.join(tmp, "template.hwpx")
            tpl_up.save(tpl)
            if not _is_zip_with(tpl, "Contents/section0.xml"):
                return _error("양식 파일은 .hwpx여야 합니다. 한글에서 양식을 열고 [다른 이름으로 저장 → HWPX]로 저장해 올려 주세요.")
        else:
            tpl = _default_template()
            if not tpl:
                return _error("서버에 기본 양식이 없습니다. 양식(.hwpx)을 함께 올려 주세요.")

        out = os.path.join(tmp, "out.hwpx")
        try:
            b = Builder(tpl, src, _profile(), split_title="estimate")
            stats = b.build(out)
        except BuildError as e:
            return _error(f"양식 처리 실패: {e}", 422)
        except Exception as e:  # unexpected docx shapes: report instead of a blank 500
            app.logger.exception("convert failed")
            return _error(f"변환 중 오류가 났습니다 ({type(e).__name__}: {e}). 이 Word 파일 모양은 아직 처리하지 못합니다.", 500)

        stem = os.path.splitext(os.path.basename(doc.filename))[0] or "보고서"
        resp = send_file(out, mimetype="application/hwp+zip", as_attachment=True,
                         download_name=f"{stem}_양식적용.hwpx")
        resp.headers["X-Stats"] = urllib.parse.quote(json.dumps(stats))
        resp.headers["X-Warnings"] = urllib.parse.quote(json.dumps(b.warnings, ensure_ascii=False))
        resp.headers["X-Split-Title"] = "1" if b.split_title else "0"
        resp.call_on_close(lambda: shutil.rmtree(tmp, ignore_errors=True))
        tmp = None  # removed after the response is sent
        return resp
    finally:
        if tmp:
            shutil.rmtree(tmp, ignore_errors=True)


@app.errorhandler(413)
def too_big(_):
    return _error(f"파일이 너무 큽니다 (최대 {MAX_MB}MB).", 413)


PAGE = r"""<!doctype html>
<html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Word → 한글 양식 변환</title>
<style>
 :root{color-scheme:light dark;--fg:#1d1d1f;--sub:#6e6e73;--line:#d2d2d7;--bg:#fff;--card:#f5f5f7;--accent:#2563eb;--bad:#c0262d;--ok:#18794e}
 @media(prefers-color-scheme:dark){:root{--fg:#f5f5f7;--sub:#a1a1a6;--line:#3a3a3c;--bg:#111;--card:#1c1c1e;--accent:#60a5fa;--bad:#ff6b6b;--ok:#4ade80}}
 body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.6 system-ui,-apple-system,"Malgun Gothic",sans-serif}
 main{max-width:560px;margin:48px auto;padding:0 20px}
 h1{font-size:24px;margin:0 0 4px} p.sub{color:var(--sub);margin:0 0 28px}
 .drop{display:block;border:2px dashed var(--line);border-radius:14px;padding:36px 20px;text-align:center;cursor:pointer;background:var(--card)}
 .drop.over{border-color:var(--accent)} .drop b{display:block;font-size:17px} .drop span{color:var(--sub);font-size:14px}
 input[type=file]{display:none}
 label.f{display:block;margin:18px 0 6px;font-size:14px;color:var(--sub)}
 input[type=password]{width:100%;box-sizing:border-box;padding:10px 12px;border:1px solid var(--line);border-radius:10px;background:var(--bg);color:var(--fg);font-size:16px}
 button{margin-top:22px;width:100%;padding:13px;border:0;border-radius:10px;background:var(--accent);color:#fff;font-size:16px;font-weight:600;cursor:pointer}
 button:disabled{opacity:.5;cursor:default}
 .tpl{margin-top:18px;font-size:14px;color:var(--sub)} .tpl a{color:var(--accent);cursor:pointer}
 #msg{margin-top:20px;white-space:pre-wrap} .bad{color:var(--bad)} .ok{color:var(--ok)}
 ul{padding-left:20px;margin:6px 0} .note{margin-top:32px;font-size:13px;color:var(--sub);border-top:1px solid var(--line);padding-top:14px}
</style></head><body><main>
<h1>Word → 한글 양식 변환</h1>
<p class="sub">Word 보고서(.docx)를 올리면 양식의 글꼴·크기·자간·문단 모양을 그대로 쓴 한글 파일(.hwpx)로 바꿔 드립니다.</p>
<form id="f">
 <label class="drop" id="drop"><input type="file" id="docx" accept=".docx"><b id="dname">Word 파일을 끌어다 놓거나 눌러서 고르세요</b><span>.docx, 최대 {{MAX_MB}}MB</span></label>
 <div class="tpl" id="tplbox"></div>
 <input type="file" id="tpl" accept=".hwpx">
 <div id="pwbox" hidden><label class="f" for="pw">비밀번호</label><input type="password" id="pw" autocomplete="current-password"></div>
 <button id="go" disabled>변환하기</button>
</form>
<div id="msg"></div>
<div class="note">결과는 <b>.hwpx</b>(한글 표준 형식)입니다. 한글에서 바로 열리며, .hwp가 필요하면 한글에서 [파일 → 다른 이름으로 저장 → 한글 문서(*.hwp)]로 저장하세요.<br>
올린 파일은 변환 직후 서버에서 지워집니다. 제출 전에 한글에서 쪽 나눔과 그림 위치를 한 번 훑어보세요.</div>
</main><script>
const HAS_TEMPLATE={{HAS_TEMPLATE}}, NEEDS_PASSWORD={{NEEDS_PASSWORD}};
const $=id=>document.getElementById(id); let docx=null;
if(NEEDS_PASSWORD){$("pwbox").hidden=false;$("pw").value=localStorage.getItem("pw")||""}
function savedTpl(){try{return JSON.parse(localStorage.getItem("tpl")||"null")}catch(e){return null}}
function drawTpl(){const t=savedTpl();
 $("tplbox").innerHTML = t ? `양식: <b>${t.name}</b> (내가 올린 양식) · <a id="tc">바꾸기</a> · <a id="tr">${HAS_TEMPLATE?"기본 양식 쓰기":"지우기"}</a>`
  : HAS_TEMPLATE ? `양식: 기본 양식(2026 RnE) · <a id="tc">다른 양식(.hwpx) 쓰기</a>`
  : `<span class="bad">양식(.hwpx)이 필요합니다.</span> <a id="tc">양식 고르기</a>`;
 $("tc").onclick=()=>$("tpl").click(); if($("tr"))$("tr").onclick=()=>{localStorage.removeItem("tpl");drawTpl();ready()};}
$("tpl").onchange=()=>{const f=$("tpl").files[0]; if(!f)return; const r=new FileReader();
 r.onload=()=>{try{localStorage.setItem("tpl",JSON.stringify({name:f.name,data:r.result}))}catch(e){alert("양식 파일이 너무 커서 브라우저에 저장하지 못했습니다.")} drawTpl();ready()}; r.readAsDataURL(f)};
function pick(f){if(!f)return; if(!/\.docx$/i.test(f.name)){show("bad",".docx 파일만 올릴 수 있습니다.");return} docx=f;$("dname").textContent=f.name;show("","");ready()}
function ready(){$("go").disabled=!(docx&&(HAS_TEMPLATE||savedTpl()))}
function show(c,t){$("msg").className=c;$("msg").textContent=t}
$("docx").onchange=()=>pick($("docx").files[0]);
const d=$("drop"); d.ondragover=e=>{e.preventDefault();d.classList.add("over")}; d.ondragleave=()=>d.classList.remove("over");
d.ondrop=e=>{e.preventDefault();d.classList.remove("over");pick(e.dataTransfer.files[0])};
$("f").onsubmit=async e=>{e.preventDefault(); $("go").disabled=true; show("","변환 중입니다... (그림이 많으면 1분쯤 걸릴 수 있습니다)");
 const fd=new FormData(); fd.append("docx",docx); fd.append("password",$("pw").value);
 const t=savedTpl(); if(t){fd.append("template",await (await fetch(t.data)).blob(),t.name)}
 try{const r=await fetch("convert",{method:"POST",body:fd});
  if(!r.ok){show("bad",await r.text());return}
  if(NEEDS_PASSWORD)localStorage.setItem("pw",$("pw").value);
  const blob=await r.blob(), cd=r.headers.get("Content-Disposition")||"", m=cd.match(/filename\*=UTF-8''([^;]+)/i);
  const name=m?decodeURIComponent(m[1]):"result.hwpx", a=document.createElement("a");
  a.href=URL.createObjectURL(blob); a.download=name; a.click(); setTimeout(()=>URL.revokeObjectURL(a.href),10000);
  const s=JSON.parse(decodeURIComponent(r.headers.get("X-Stats")||"%7B%7D")), w=JSON.parse(decodeURIComponent(r.headers.get("X-Warnings")||"%5B%5D"));
  $("msg").className="ok"; $("msg").innerHTML=`완료: <b>${name.replace(/</g,"&lt;")}</b> 를 내려받았습니다.<br>그림 ${s.figures}, 표 ${s.tables}, 수식 ${s.equations}, 참고 문헌 ${s.references}`
   + (w.length?`<div class="bad" style="margin-top:8px">확인할 것:<ul>${w.map(x=>"<li>"+x.replace(/</g,"&lt;")+"</li>").join("")}</ul></div>`:"");
 }catch(err){show("bad","서버에 연결하지 못했습니다. 잠시 뒤 다시 시도하세요. (무료 서버는 처음 깨어날 때 1분쯤 걸립니다)")}
 finally{ready()}};
drawTpl();ready();
</script></body></html>
"""


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", 8000)))
