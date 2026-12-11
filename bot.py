"""Telegram bot: any MCQ PDF -> AppX bulk-upload .docx (Question/Type/4 Options/Answer/Solution/Marks table).
Env: TELEGRAM_TOKEN, GEMINI_API_KEY.  Run: python bot.py   (long polling)
Deps: pip install requests pymupdf pillow python-docx
"""
import os, io, json, time, re, base64, tempfile, traceback, requests
import pymupdf as fitz
from PIL import Image
import docx
from docx.shared import Inches

TOKEN = os.environ.get('TELEGRAM_TOKEN', '__SAVED_KEY__'); GKEY = os.environ.get('GEMINI_API_KEY', 'x')
TG = f'https://api.telegram.org/bot{TOKEN}'
MODEL = os.environ.get('GEMINI_MODEL', 'gemini-flash-latest')
DPI = 200

PROMPT = """You read one page of an Indian exam MCQ PDF (Hindi and/or English, any layout, may be scanned).
Return JSON only: {"questions":[...], "answer_key":{"<qnum>":"A|B|C|D"}}.
Each question: {"num":"<number as printed>","q":"full question text exactly as printed, keep Hindi and English both if both present, separate languages with a newline",
"opts":["A text","B text","C text","D text"],"ans":"A|B|C|D or empty if not shown on this page","sol":"explanation if printed else empty",
"q_img":[ymin,xmin,ymax,xmax] or null  (box of a diagram/figure that belongs to the question, coordinates 0-1000),
"opt_img":[box or null, box or null, box or null, box or null] (if options are pictures),
"partial":true if the question is cut off at the top or bottom of the page, "doubt":"short note if text/answer unclear else empty"}.
If the page is only an answer key, put it in answer_key and leave questions empty. Do not include option letters like (A) in option text. Copy text exactly; do not translate."""

def tg(method, **kw):
    return requests.post(f'{TG}/{method}', timeout=120, **kw).json()

MODELS = [m for m in [os.environ.get('GEMINI_MODEL'), 'gemini-flash-latest', 'gemini-3.5-flash', 'gemini-3-flash-preview', 'gemini-flash-lite-latest', 'gemini-3.1-flash-lite'] if m]

def gemini(png):
    body = {"contents": [{"parts": [{"text": PROMPT}, {"inline_data": {"mime_type": "image/png", "data": base64.b64encode(png).decode()}}]}],
            "generationConfig": {"response_mime_type": "application/json", "temperature": 0}}
    err = ''
    for rnd in range(3):
        for mdl in MODELS:
            url = f'https://generativelanguage.googleapis.com/v1beta/models/{mdl}:generateContent'
            try:
                r = requests.post(url, json=body, headers={'x-goog-api-key': GKEY}, timeout=180)
            except Exception as e:
                err = str(e); continue
            if r.status_code == 200:
                try:
                    t = r.json()['candidates'][0]['content']['parts'][0]['text']
                    return json.loads(t)
                except Exception as e:
                    err = f'{mdl} bad json {e}'; continue
            err = f'{mdl} {r.status_code}: {r.text[:150]}'
        time.sleep(10 * (rnd + 1))
    raise RuntimeError('Gemini error ' + err)

def crop(img, box, tmp, name):
    if not box: return None
    W, H = img.size; y0, x0, y1, x1 = box
    b = (max(0, int(x0 * W / 1000) - 8), max(0, int(y0 * H / 1000) - 8), min(W, int(x1 * W / 1000) + 8), min(H, int(y1 * H / 1000) + 8))
    if b[2] - b[0] < 20 or b[3] - b[1] < 20: return None
    p = os.path.join(tmp, name); img.crop(b).save(p); return p

def convert(pdf_path, tmp, progress=None):
    doc = fitz.open(pdf_path); Qs, key, doubts = [], {}, []
    for pi, page in enumerate(doc):
        pix = page.get_pixmap(dpi=DPI); png = pix.tobytes('png')
        img = Image.open(io.BytesIO(png)).convert('RGB')
        data = gemini(png)
        key.update({str(k).strip(): v for k, v in (data.get('answer_key') or {}).items()})
        for j, q in enumerate(data.get('questions') or []):
            q['qimg'] = crop(img, q.get('q_img'), tmp, f'p{pi}_{j}_q.png')
            q['oimgs'] = [crop(img, b, tmp, f'p{pi}_{j}_o{k}.png') for k, b in enumerate(((q.get('opt_img') or []) + [None] * 4)[:4])]
            q['page'] = pi + 1
            if q.get('partial') and Qs and str(Qs[-1].get('num')) == str(q.get('num')):
                prev = Qs[-1]  # merge split question
                prev['opts'] = [a or b for a, b in zip(prev.get('opts', [''] * 4), q.get('opts', [''] * 4))]
                prev['ans'] = prev.get('ans') or q.get('ans'); continue
            Qs.append(q)
        if progress: progress(pi + 1, len(doc))
    for q in Qs:
        if not q.get('ans'): q['ans'] = key.get(str(q.get('num')).strip(), '')
        opts = (q.get('opts') or []) + [''] * 4; q['opts'] = opts[:4]
        q['oimgs'] = ((q.get('oimgs') or []) + [None] * 4)[:4]
        if q['ans'] not in ('A', 'B', 'C', 'D'): doubts.append(f"Q{q.get('num')} (page {q['page']}): answer nahi mila")
        elif q.get('doubt'): doubts.append(f"Q{q.get('num')} (page {q['page']}): {q['doubt']}")
    return Qs, doubts

def build_docx(Qs, out, pos='1', neg='0'):
    d = docx.Document()
    labels = ['Question', 'Type', 'Option', 'Option', 'Option', 'Option', 'Answer', 'Solution', 'Positive Marks', 'Negative Marks']
    for q in Qs:
        t = d.add_table(rows=10, cols=2); t.style = 'Table Grid'
        for r, l in zip(t.rows, labels): r.cells[0].text = l
        c = t.rows[0].cells[1]; c.text = q.get('q', '')
        if q.get('qimg'): c.add_paragraph().add_run().add_picture(q['qimg'], width=Inches(3))
        t.rows[1].cells[1].text = 'multiple_choice'
        for k in range(4):
            cc = t.rows[2 + k].cells[1]; cc.text = q['opts'][k] or ''
            if q['oimgs'][k]: cc.add_paragraph().add_run().add_picture(q['oimgs'][k], width=Inches(1.5))
        a = q.get('ans'); t.rows[6].cells[1].text = str('ABCD'.index(a) + 1) if a in ('A', 'B', 'C', 'D') else ''
        t.rows[7].cells[1].text = q.get('sol') or ''
        t.rows[8].cells[1].text = pos; t.rows[9].cells[1].text = neg
        d.add_paragraph()
    d.save(out)

def handle(msg):
    chat = msg['chat']['id']; doc = msg.get('document')
    if not doc or not doc.get('file_name', '').lower().endswith('.pdf'):
        tg('sendMessage', data={'chat_id': chat, 'text': 'PDF bhejiye. Main use AppX test Word (.docx) me badal dunga.'}); return
    if doc.get('file_size', 0) > 20 * 1024 * 1024:
        tg('sendMessage', data={'chat_id': chat, 'text': 'PDF 20 MB se chhoti honi chahiye (Telegram limit).'}); return
    m = tg('sendMessage', data={'chat_id': chat, 'text': 'PDF mil gayi, padh raha hoon...'})['result']['message_id']
    fp = tg('getFile', data={'file_id': doc['file_id']})['result']['file_path']
    with tempfile.TemporaryDirectory() as tmp:
        pdf = os.path.join(tmp, 'in.pdf')
        open(pdf, 'wb').write(requests.get(f'https://api.telegram.org/file/bot{TOKEN}/{fp}', timeout=120).content)
        def prog(i, n): tg('editMessageText', data={'chat_id': chat, 'message_id': m, 'text': f'Page {i}/{n} ho gaya...'})
        try:
            Qs, doubts = convert(pdf, tmp, prog)
        except Exception as e:
            traceback.print_exc(); tg('sendMessage', data={'chat_id': chat, 'text': f'Error: {e}'}); return
        if not Qs:
            tg('sendMessage', data={'chat_id': chat, 'text': 'Is PDF me koi MCQ nahi mila.'}); return
        base = os.path.splitext(doc['file_name'])[0]; parts = [Qs[i:i + 100] for i in range(0, len(Qs), 100)]
        for n, part in enumerate(parts, 1):
            out = os.path.join(tmp, f'{base}_AppX' + (f'_{n}' if len(parts) > 1 else '') + '.docx')
            build_docx(part, out)
            tg('sendDocument', data={'chat_id': chat, 'caption': f'{len(part)} questions'}, files={'document': open(out, 'rb')})
        txt = f'Total {len(Qs)} questions.'
        if doubts: txt += '\n\nCheck kar lein:\n' + '\n'.join(doubts[:40])
        tg('sendMessage', data={'chat_id': chat, 'text': txt})

def main():
    off = 0
    end = time.time() + int(os.environ.get('MAX_RUNTIME', '0') or 0)
    while not os.environ.get('MAX_RUNTIME') or time.time() < end:
        try:
            r = requests.get(f'{TG}/getUpdates', params={'offset': off, 'timeout': 50}, timeout=60).json()
            for u in r.get('result', []):
                off = u['update_id'] + 1
                if 'message' in u:
                    if time.time() > end - 900 and os.environ.get('MAX_RUNTIME'):
                        tg('sendMessage', data={'chat_id': u['message']['chat']['id'], 'text': 'Bot restart hone wala hai, kripya ye PDF 20 minute baad dobara bhejein.'}); continue
                    try: handle(u['message'])
                    except Exception: traceback.print_exc()
        except Exception:
            traceback.print_exc(); time.sleep(5)

if __name__ == '__main__':
    main()
