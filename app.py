import os
import glob
import sqlite3
import json
import csv
import io
import secrets
import subprocess
from datetime import datetime
from functools import wraps
from flask import (Flask, render_template, request, redirect, url_for,
                   session, flash, send_from_directory, Response)
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash

try:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    PPTX_AVAILABLE = True
except ImportError:
    PPTX_AVAILABLE = False

from urllib.parse import quote_plus

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'spital_marinescu_edu_2024_static_key')
app.jinja_env.filters['urlencode'] = quote_plus
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
app.config['UPLOAD_FOLDER'] = os.path.join(BASE_DIR, 'uploads')
app.config['MAX_CONTENT_LENGTH'] = 500 * 1024 * 1024  # 500MB

ALLOWED_PPT = {'ppt', 'pptx'}
ALLOWED_VIDEO = {'mp4', 'avi', 'mov', 'wmv', 'mkv', 'webm'}
ALLOWED_PDF = {'pdf'}
ADMIN_PASSWORD = os.environ.get('ADMIN_PASSWORD', 'Marinescu2024!')

LUNI_RO = {
    0: 'Trimestrial',
    1: 'Ianuarie', 2: 'Februarie', 3: 'Martie', 4: 'Aprilie',
    5: 'Mai', 6: 'Iunie', 7: 'Iulie', 8: 'August',
    9: 'Septembrie', 10: 'Octombrie', 11: 'Noiembrie', 12: 'Decembrie'
}

TRIMESTRE = {1: 'Trimestrul I', 2: 'Trimestrul II', 3: 'Trimestrul III', 4: 'Trimestrul IV'}

SECTII = [
    'Medicină Internă I',
    'Medicină Internă II',
    'CPU',
    'ATI',
    'Chirurgie',
    'Boli Infecțioase',
    'Obstetrică Ginecologie',
    'Neonatologie',
    'Dermatologie',
    'Neurologie',
    'Pediatrie',
    'Psihiatrie III',
    'Psihiatrie IV',
    'Altele',
]

FUNCTII = [
    'Asistent Medical Șef',
    'Asistent Medical Coordonator',
    'Asistent Medical',
    'Infirmier/Infirmieră',
    'Brancardier',
    'Îngrijitor de Curățenie',
    'Registrator Medical',
    'Spălătoreasă',
    'Bucătăreasă',
    'Altele',
]


# ─────────────── DATABASE ───────────────

def get_db():
    db = sqlite3.connect(os.path.join(BASE_DIR, 'educatie.db'))
    db.row_factory = sqlite3.Row
    return db


def init_db():
    db = get_db()
    db.executescript('''
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            nume TEXT NOT NULL,
            functie TEXT NOT NULL,
            sectie TEXT NOT NULL,
            tip_personal TEXT NOT NULL DEFAULT 'medical',
            activ INTEGER DEFAULT 1,
            must_change_password INTEGER DEFAULT 0,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            last_login TEXT
        );

        CREATE TABLE IF NOT EXISTS teme (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            titlu TEXT NOT NULL,
            descriere TEXT,
            luna INTEGER NOT NULL,
            an INTEGER NOT NULL,
            tip_personal TEXT DEFAULT 'ambele',
            fisier_ppt TEXT,
            fisier_video TEXT,
            slides_json TEXT,
            activa INTEGER DEFAULT 1,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS intrebari (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tema_id INTEGER NOT NULL,
            intrebare TEXT NOT NULL,
            raspuns_a TEXT NOT NULL,
            raspuns_b TEXT NOT NULL,
            raspuns_c TEXT NOT NULL,
            raspuns_d TEXT NOT NULL,
            raspuns_corect TEXT NOT NULL,
            FOREIGN KEY (tema_id) REFERENCES teme(id)
        );

        CREATE TABLE IF NOT EXISTS sesiuni (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tema_id INTEGER NOT NULL,
            user_id INTEGER,
            nume TEXT NOT NULL,
            functie TEXT NOT NULL,
            sectie TEXT NOT NULL,
            tip_personal TEXT,
            scor INTEGER,
            raspunsuri TEXT,
            completat INTEGER DEFAULT 0,
            tentativa INTEGER DEFAULT 1,
            data TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (tema_id) REFERENCES teme(id),
            FOREIGN KEY (user_id) REFERENCES users(id)
        );
    ''')
    db.commit()
    # Migrări pentru DB existent
    for migration in [
        'ALTER TABLE sesiuni ADD COLUMN tentativa INTEGER DEFAULT 1',
        'ALTER TABLE sesiuni ADD COLUMN user_id INTEGER',
        'ALTER TABLE teme ADD COLUMN fisier_pdf TEXT',
        'ALTER TABLE teme ADD COLUMN trimestrial INTEGER DEFAULT 0',
        'ALTER TABLE sesiuni ADD COLUMN trimestru INTEGER DEFAULT 0',
    ]:
        try:
            db.execute(migration)
            db.commit()
        except Exception:
            pass
    # Tabel vizualizări (urmărire parcurgere material)
    db.execute('''
        CREATE TABLE IF NOT EXISTS vizualizari (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            tema_id INTEGER NOT NULL,
            data TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(user_id, tema_id),
            FOREIGN KEY (user_id) REFERENCES users(id),
            FOREIGN KEY (tema_id) REFERENCES teme(id)
        )
    ''')
    db.commit()
    db.close()


def allowed_file(filename, allowed_set):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in allowed_set


# ─────────────── SLIDE RENDERER (python-pptx + Pillow) ───────────────

import io as _io
try:
    from PIL import Image as PILImage, ImageDraw, ImageFont
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

SLIDE_PX_W = 1280
SLIDE_PX_H = 720

_font_cache = {}
def _get_font(size_px, bold=False):
    key = (size_px, bold)
    if key in _font_cache:
        return _font_cache[key]
    # Fonturi cu suport Unicode complet (diacritice românești ă â î ș ț)
    # Separate liste pentru bold și normal; Arial Unicode acoperă toate caracterele
    bold_candidates = [
        '/Library/Fonts/Arial Bold.ttf',
        '/Library/Fonts/Arial.ttf',           # fallback bold cu Arial normal
        '/Library/Fonts/Arial Unicode.ttf',   # suport Unicode complet
        '/System/Library/Fonts/Helvetica.ttc',
        '/System/Library/Fonts/SFNS.ttf',
    ]
    normal_candidates = [
        '/Library/Fonts/Arial Unicode.ttf',   # primul — suport Unicode complet
        '/Library/Fonts/Arial.ttf',
        '/System/Library/Fonts/Helvetica.ttc',
        '/System/Library/Fonts/SFNS.ttf',
    ]
    candidates = bold_candidates if bold else normal_candidates
    font = None
    for path in candidates:
        if os.path.exists(path):
            try:
                font = ImageFont.truetype(path, max(8, size_px))
                break
            except Exception:
                pass
    if font is None:
        font = ImageFont.load_default()
    _font_cache[key] = font
    return font

def _ex(emu, sw): return int(emu / sw * SLIDE_PX_W) if sw else 0
def _ey(emu, sh): return int(emu / sh * SLIDE_PX_H) if sh else 0

def _safe_rgb(color_obj):
    try:
        c = color_obj.rgb
        return (c.r, c.g, c.b)
    except Exception:
        return None

def _get_shape_image_blob(shape):
    """Extrage blob imagine din shape cu fill PICTURE sau shape PICTURE."""
    # Direct picture shape
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        try:
            return shape.image.blob
        except Exception:
            pass
    # Shape cu fill picture (FREEFORM, AUTO_SHAPE cu imagine ca fill)
    try:
        from pptx.oxml.ns import qn
        R_EMBED = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'
        for tag in ('a:blipFill', 'p:blipFill'):
            blipFill = shape._element.find('.//' + qn(tag))
            if blipFill is not None:
                blip = blipFill.find(qn('a:blip'))
                if blip is not None:
                    rId = blip.get(R_EMBED)
                    if rId:
                        part = shape.part.related_part(rId)
                        return part.blob
    except Exception:
        pass
    return None

def _paste_image(canvas, blob, l, t, w, h):
    """Paste imagine pe canvas la poziția dată."""
    try:
        im = PILImage.open(_io.BytesIO(blob)).convert('RGBA')
        im = im.resize((max(1, w), max(1, h)), PILImage.LANCZOS)
        layer = PILImage.new('RGBA', canvas.size, (0, 0, 0, 0))
        layer.paste(im, (l, t))
        return PILImage.alpha_composite(canvas.convert('RGBA'), layer).convert('RGB')
    except Exception:
        return canvas

def _get_bg_image_blob(obj):
    """Încearcă să extragă imaginea de fundal dintr-un slide/layout/master."""
    try:
        from pptx.oxml.ns import qn
        R_EMBED = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'
        bg = obj.background
        bgPr = bg._element.find('.//' + qn('p:bgPr'))
        if bgPr is None:
            return None
        blipFill = bgPr.find(qn('a:blipFill'))
        if blipFill is None:
            return None
        blip = blipFill.find(qn('a:blip'))
        if blip is None:
            return None
        rId = blip.get(R_EMBED)
        if not rId:
            return None
        part = obj.part.related_part(rId)
        return part.blob
    except Exception:
        return None


def _get_bg_solid_color(obj):
    """Extrage culoarea solidă de fundal direct din XML."""
    try:
        from pptx.oxml.ns import qn
        bg = obj.background
        # bg._element este p:cSld → căutare recursivă
        bgPr = bg._element.find('.//' + qn('p:bgPr'))
        if bgPr is None:
            return None
        solidFill = bgPr.find(qn('a:solidFill'))
        if solidFill is None:
            return None
        srgb = solidFill.find(qn('a:srgbClr'))
        if srgb is not None:
            val = srgb.get('val', '')
            if len(val) == 6:
                return (int(val[0:2],16), int(val[2:4],16), int(val[4:6],16))
    except Exception:
        pass
    return None

def _render_slide_to_png(slide, prs, out_path):
    if not PIL_AVAILABLE or not PPTX_AVAILABLE:
        return False
    sw = prs.slide_width
    sh = prs.slide_height

    img = PILImage.new('RGB', (SLIDE_PX_W, SLIDE_PX_H), '#FFFFFF')

    # ── Fundal slide (culoare solidă sau imagine) ──
    bg_color = None
    bg_drawn = False
    # Încearcă imagine de fundal din slide → layout → master
    for src in [slide, slide.slide_layout, slide.slide_layout.slide_master]:
        blob = _get_bg_image_blob(src)
        if blob:
            img = _paste_image(img, blob, 0, 0, SLIDE_PX_W, SLIDE_PX_H)
            bg_drawn = True
            break
    if not bg_drawn:
        # Culoare solidă din XML direct
        for src in [slide, slide.slide_layout, slide.slide_layout.slide_master]:
            c = _get_bg_solid_color(src)
            if c:
                bg_color = c
                draw_tmp = ImageDraw.Draw(img)
                draw_tmp.rectangle([(0,0),(SLIDE_PX_W,SLIDE_PX_H)], fill=c)
                bg_drawn = True
                break
    if not bg_drawn:
        # Fallback: prin fill API
        for src in [slide.background.fill,
                    slide.slide_layout.background.fill,
                    slide.slide_layout.slide_master.background.fill]:
            try:
                ft = str(src.type)
                if 'SOLID' in ft:
                    c = _safe_rgb(src.fore_color)
                    if c:
                        bg_color = c
                        draw_tmp = ImageDraw.Draw(img)
                        draw_tmp.rectangle([(0,0),(SLIDE_PX_W,SLIDE_PX_H)], fill=c)
                        break
            except Exception:
                pass

    draw = ImageDraw.Draw(img)

    # ── Forme ──
    for shape in slide.shapes:
        try:
            l = _ex(shape.left  or 0, sw)
            t = _ey(shape.top   or 0, sh)
            w = _ex(shape.width or 0, sw)
            h = _ey(shape.height or 0, sh)
        except Exception:
            continue

        # Imagine în shape (PICTURE sau fill imagine)
        blob = _get_shape_image_blob(shape)
        if blob:
            img = _paste_image(img, blob, l, t, max(1,w), max(1,h))
            draw = ImageDraw.Draw(img)
            continue  # nu desena text peste imaginea formei

        # Culoare solidă fill formă
        try:
            ft = str(shape.fill.type)
            if 'SOLID' in ft:
                c = _safe_rgb(shape.fill.fore_color)
                if c:
                    draw.rectangle([(l,t),(l+w,t+h)], fill=c)
        except Exception:
            pass

        # Text
        if not shape.has_text_frame:
            continue
        y_cur = t + 4
        for para in shape.text_frame.paragraphs:
            line = para.text
            if not line.strip():
                y_cur += 4
                continue

            # Dimensiune font: convertim pt → EMU → px
            fsize_pt = 18.0
            try:
                for run in para.runs:
                    if run.font.size:
                        fsize_pt = run.font.size.pt
                        break
                    # Moștenire din placeholder
                    if shape.placeholder_format:
                        pass
            except Exception:
                pass
            # Corect: 1pt = 12700 EMU; scalăm la SLIDE_PX_H
            fsize_px = max(9, int(fsize_pt * 12700 / sh * SLIDE_PX_H))
            fsize_px = min(fsize_px, 96)

            bold = False
            try:
                bold = any(r.font.bold for r in para.runs if r.font.bold)
            except Exception:
                pass

            # Culoare text
            txt_color = (30, 30, 30)
            try:
                c = _safe_rgb(para.runs[0].font.color)
                if c and c != (0,0,0):
                    txt_color = c
                elif bg_color and sum(bg_color) < 300:
                    txt_color = (255, 255, 255)
            except Exception:
                if bg_color and sum(bg_color) < 300:
                    txt_color = (255, 255, 255)

            font = _get_font(fsize_px, bold)

            # Word-wrap
            words = line.split()
            wrapped, cur = [], ''
            for word in words:
                test = (cur + ' ' + word).strip()
                try:
                    tw = draw.textlength(test, font=font)
                except Exception:
                    tw = len(test) * fsize_px * 0.55
                if tw <= max(1, w - 12):
                    cur = test
                else:
                    if cur: wrapped.append(cur)
                    cur = word
            if cur: wrapped.append(cur)

            for wl in wrapped:
                if y_cur + fsize_px > t + h + 4:
                    break
                draw.text((l + 8, y_cur), wl, fill=txt_color, font=font)
                y_cur += fsize_px + 3
            y_cur += 3

    img.save(out_path, 'PNG', optimize=True)
    return True


def extract_pptx_slides(pptx_path, tema_id):
    """Renderizează fiecare slide ca imagine PNG și returnează lista pentru slides_json."""
    if not PPTX_AVAILABLE or not PIL_AVAILABLE:
        return None
    slides_folder = os.path.join(app.config['UPLOAD_FOLDER'], 'slides', str(tema_id))
    os.makedirs(slides_folder, exist_ok=True)
    # Curăță imaginile vechi
    for f in glob.glob(os.path.join(slides_folder, 'slide_*.png')):
        os.remove(f)
    try:
        prs = Presentation(pptx_path)
        slides_data = []
        for idx, slide in enumerate(prs.slides):
            out_path = os.path.join(slides_folder, f'slide_{idx:03d}.png')
            ok = _render_slide_to_png(slide, prs, out_path)
            if ok:
                slides_data.append({'index': idx, 'image': f'slide_{idx:03d}.png'})
        return slides_data if slides_data else None
    except Exception as e:
        print(f'Eroare render slide-uri: {e}')
        return None


# ─────────────── DECORATORI ───────────────

def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('user_id'):
            flash('Trebuie să te autentifici pentru a accesa platforma.', 'warning')
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated


def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('admin'):
            return redirect(url_for('admin_login'))
        return f(*args, **kwargs)
    return decorated


def get_current_user():
    if session.get('user_id'):
        db = get_db()
        user = db.execute('SELECT * FROM users WHERE id = ?', (session['user_id'],)).fetchone()
        db.close()
        return user
    return None


# ─────────────── AUTENTIFICARE PERSONAL ───────────────

@app.route('/')
def index():
    if session.get('user_id'):
        return redirect(url_for('teme_lista'))
    return redirect(url_for('login'))


@app.route('/login', methods=['GET', 'POST'])
def login():
    if session.get('user_id'):
        return redirect(url_for('teme_lista'))
    if request.method == 'POST':
        username = request.form.get('username', '').strip().lower()
        password = request.form.get('password', '')
        if not username or not password:
            flash('Introduceți numele de utilizator și parola!', 'danger')
            return render_template('login.html')
        db = get_db()
        user = db.execute(
            'SELECT * FROM users WHERE LOWER(username) = ? AND activ = 1', (username,)
        ).fetchone()
        if user and check_password_hash(user['password_hash'], password):
            session['user_id'] = user['id']
            session['user_name'] = user['nume']
            session['user_tip'] = user['tip_personal']
            db.execute('UPDATE users SET last_login = ? WHERE id = ?',
                       (datetime.now().strftime('%Y-%m-%d %H:%M:%S'), user['id']))
            db.commit()
            db.close()
            if user['must_change_password']:
                flash('Vă rugăm să schimbați parola implicită!', 'warning')
                return redirect(url_for('change_password'))
            return redirect(url_for('teme_lista'))
        db.close()
        flash('Nume utilizator sau parolă incorectă!', 'danger')
    return render_template('login.html')


@app.route('/logout')
def logout():
    session.clear()
    flash('Ai fost deconectat.', 'info')
    return redirect(url_for('login'))


@app.route('/inregistrare', methods=['GET', 'POST'])
def inregistrare():
    if session.get('user_id'):
        return redirect(url_for('teme_lista'))
    if request.method == 'POST':
        username   = request.form.get('username', '').strip().lower()
        parola     = request.form.get('parola', '')
        confirma   = request.form.get('confirma', '')
        nume       = request.form.get('nume', '').strip()
        functie    = request.form.get('functie', '').strip()
        if functie == 'Altele':
            functie = request.form.get('functie_alt', '').strip() or 'Altele'
        sectie     = request.form.get('sectie', '').strip()
        if sectie == 'Altele':
            sectie = request.form.get('sectie_alt', '').strip() or 'Altele'
        tip        = request.form.get('tip_personal', 'medical').strip()

        erori = []
        if not all([username, parola, confirma, nume, functie, sectie]):
            erori.append('Toate câmpurile sunt obligatorii!')
        if len(parola) < 6:
            erori.append('Parola trebuie să aibă minimum 6 caractere!')
        if parola != confirma:
            erori.append('Parolele nu coincid!')
        if not username.replace('.', '').replace('-', '').replace('_', '').isalnum():
            erori.append('Username-ul poate conține doar litere, cifre, punct, liniuță!')

        if not erori:
            db = get_db()
            if db.execute('SELECT id FROM users WHERE username=?', (username,)).fetchone():
                erori.append(f'Username-ul "{username}" este deja folosit. Alege altul.')
            else:
                db.execute(
                    '''INSERT INTO users (username, password_hash, nume, functie, sectie,
                       tip_personal, activ, must_change_password) VALUES (?,?,?,?,?,?,1,0)''',
                    (username, generate_password_hash(parola, method='pbkdf2:sha256'),
                     nume, functie, sectie, tip)
                )
                db.commit()
                db.close()
                flash(f'Contul tău a fost creat! Poți să te autentifici acum.', 'success')
                return redirect(url_for('login'))
            db.close()

        for e in erori:
            flash(e, 'danger')
    return render_template('inregistrare.html', sectii=SECTII, functii=FUNCTII)


@app.route('/schimba-parola', methods=['GET', 'POST'])
@login_required
def change_password():
    user = get_current_user()
    if request.method == 'POST':
        parola_veche = request.form.get('parola_veche', '')
        parola_noua = request.form.get('parola_noua', '')
        parola_confirma = request.form.get('parola_confirma', '')
        if not check_password_hash(user['password_hash'], parola_veche):
            flash('Parola curentă este incorectă!', 'danger')
            return render_template('change_password.html', user=user)
        if len(parola_noua) < 6:
            flash('Parola nouă trebuie să aibă minimum 6 caractere!', 'danger')
            return render_template('change_password.html', user=user)
        if parola_noua != parola_confirma:
            flash('Parolele nu coincid!', 'danger')
            return render_template('change_password.html', user=user)
        db = get_db()
        db.execute('UPDATE users SET password_hash = ?, must_change_password = 0 WHERE id = ?',
                   (generate_password_hash(parola_noua, method='pbkdf2:sha256'), user['id']))
        db.commit()
        db.close()
        flash('Parola a fost schimbată cu succes!', 'success')
        return redirect(url_for('teme_lista'))
    return render_template('change_password.html', user=user)


# ─────────────── TEME ───────────────

@app.route('/teme')
@login_required
def teme_lista():
    user = get_current_user()
    db = get_db()
    teme = db.execute('''
        SELECT t.*,
               COUNT(DISTINCT i.id) as nr_intrebari,
               MAX(CASE WHEN s.completat=1 AND s.scor>=3 THEN 1 ELSE 0 END) as admis_user,
               COUNT(DISTINCT CASE WHEN s.completat=1 THEN s.id END) as nr_tentative_user,
               MAX(CASE WHEN s.completat=1 THEN s.scor ELSE NULL END) as scor_maxim,
               (SELECT s2.id FROM sesiuni s2 WHERE s2.tema_id=t.id AND s2.user_id=? AND s2.completat=1 AND s2.scor>=3 ORDER BY s2.scor DESC, s2.data DESC LIMIT 1) as sesiune_admis_id,
               (SELECT s3.id FROM sesiuni s3 WHERE s3.tema_id=t.id AND s3.user_id=? AND s3.completat=1 ORDER BY s3.data DESC LIMIT 1) as ultima_sesiune_id
        FROM teme t
        LEFT JOIN intrebari i ON i.tema_id = t.id
        LEFT JOIN sesiuni s ON s.tema_id = t.id AND s.user_id = ?
        WHERE t.activa = 1 AND (t.tip_personal = 'ambele' OR t.tip_personal = ?)
        GROUP BY t.id
        ORDER BY t.trimestrial DESC, t.an DESC, t.luna DESC
    ''', (user['id'], user['id'], user['id'], user['tip_personal'])).fetchall()

    # Calculează statusul per trimestru pentru temele trimestriale
    trim_status = {}
    for tema in teme:
        if tema['trimestrial']:
            rows = db.execute('''
                SELECT trimestru,
                       MAX(CASE WHEN completat=1 AND scor>=3 THEN 1 ELSE 0 END) as admis,
                       COUNT(CASE WHEN completat=1 THEN 1 END) as nr,
                       (SELECT s2.id FROM sesiuni s2 WHERE s2.tema_id=? AND s2.user_id=?
                        AND s2.trimestru=s.trimestru AND s2.completat=1 AND s2.scor>=3
                        ORDER BY s2.scor DESC LIMIT 1) as sesiune_admis_id
                FROM sesiuni s
                WHERE tema_id=? AND user_id=? AND trimestru > 0
                GROUP BY trimestru
            ''', (tema['id'], user['id'], tema['id'], user['id'])).fetchall()
            trim_status[tema['id']] = {r['trimestru']: {'admis': r['admis'], 'nr': r['nr'], 'sesiune_admis_id': r['sesiune_admis_id']} for r in rows}

    db.close()
    return render_template('teme_lista.html', teme=teme, luni=LUNI_RO, user=user,
                           trim_status=trim_status, trimestre=TRIMESTRE)


@app.route('/tema/<int:tema_id>')
@login_required
def tema_view(tema_id):
    user = get_current_user()
    db = get_db()
    tema = db.execute('SELECT * FROM teme WHERE id = ? AND activa = 1', (tema_id,)).fetchone()
    if not tema:
        flash('Tema nu a fost găsită!', 'danger')
        db.close()
        return redirect(url_for('teme_lista'))

    # Trimestru selectat (pentru teme trimestriale)
    trimestru = request.args.get('trimestru', 0, type=int)

    if tema['trimestrial'] and trimestru == 0:
        # Nu s-a selectat trimestrul — redirect cu trimestrul curent ca default
        from datetime import date
        luna_curenta = date.today().month
        trim_implicit = (luna_curenta - 1) // 3 + 1
        db.close()
        return redirect(url_for('tema_view', tema_id=tema_id, trimestru=trim_implicit))

    # Sesiune admis: pentru trimestriale — per trimestru; pentru lunare — oricare
    if tema['trimestrial'] and trimestru:
        sesiune_admis = db.execute(
            'SELECT * FROM sesiuni WHERE tema_id=? AND user_id=? AND trimestru=? AND completat=1 AND scor>=3 ORDER BY scor DESC LIMIT 1',
            (tema_id, user['id'], trimestru)
        ).fetchone()
        nr_tentative = db.execute(
            'SELECT COUNT(*) as cnt FROM sesiuni WHERE tema_id=? AND user_id=? AND trimestru=? AND completat=1',
            (tema_id, user['id'], trimestru)
        ).fetchone()['cnt']
        ultima_sesiune = db.execute(
            'SELECT * FROM sesiuni WHERE tema_id=? AND user_id=? AND trimestru=? AND completat=1 ORDER BY data DESC LIMIT 1',
            (tema_id, user['id'], trimestru)
        ).fetchone()
    else:
        sesiune_admis = db.execute(
            'SELECT * FROM sesiuni WHERE tema_id=? AND user_id=? AND completat=1 AND scor>=3 ORDER BY scor DESC LIMIT 1',
            (tema_id, user['id'])
        ).fetchone()
        nr_tentative = db.execute(
            'SELECT COUNT(*) as cnt FROM sesiuni WHERE tema_id=? AND user_id=? AND completat=1',
            (tema_id, user['id'])
        ).fetchone()['cnt']
        ultima_sesiune = db.execute(
            'SELECT * FROM sesiuni WHERE tema_id=? AND user_id=? AND completat=1 ORDER BY data DESC LIMIT 1',
            (tema_id, user['id'])
        ).fetchone()

    nr_intrebari = db.execute(
        'SELECT COUNT(*) as cnt FROM intrebari WHERE tema_id = ?', (tema_id,)
    ).fetchone()['cnt']
    slides = None
    if tema['slides_json']:
        try:
            slides = json.loads(tema['slides_json'])
        except Exception:
            slides = None
    # Marchează automat ca parcurs când utilizatorul deschide pagina temei
    db.execute('INSERT OR IGNORE INTO vizualizari (user_id, tema_id) VALUES (?, ?)',
               (user['id'], tema_id))
    db.commit()
    db.close()
    return render_template('tema_view.html', tema=tema, slides=slides,
                           luni=LUNI_RO, sesiune_admis=sesiune_admis,
                           ultima_sesiune=ultima_sesiune,
                           nr_tentative=nr_tentative, max_tentative=MAX_TENTATIVE,
                           material_parcurs=True, trimestru=trimestru,
                           trimestre=TRIMESTRE, user=user, nr_intrebari=nr_intrebari)


MAX_TENTATIVE = 3

@app.route('/quiz/<int:tema_id>', methods=['GET', 'POST'])
@login_required
def quiz(tema_id):
    user = get_current_user()
    db = get_db()
    tema = db.execute('SELECT * FROM teme WHERE id = ? AND activa = 1', (tema_id,)).fetchone()
    if not tema:
        db.close()
        return redirect(url_for('teme_lista'))

    # Trimestru (din GET sau POST)
    trimestru = request.args.get('trimestru', 0, type=int) or \
                request.form.get('trimestru', 0, type=int)

    # Pentru teme trimestriale fără trimestru selectat — redirect
    if tema['trimestrial'] and trimestru == 0:
        db.close()
        return redirect(url_for('tema_view', tema_id=tema_id))

    # Numără tentativele completate (per trimestru dacă e trimestrială)
    if tema['trimestrial']:
        nr_tentative = db.execute(
            'SELECT COUNT(*) as cnt FROM sesiuni WHERE tema_id=? AND user_id=? AND trimestru=? AND completat=1',
            (tema_id, user['id'], trimestru)
        ).fetchone()['cnt']
        admis = db.execute(
            'SELECT * FROM sesiuni WHERE tema_id=? AND user_id=? AND trimestru=? AND completat=1 AND scor>=3 ORDER BY scor DESC LIMIT 1',
            (tema_id, user['id'], trimestru)
        ).fetchone()
    else:
        nr_tentative = db.execute(
            'SELECT COUNT(*) as cnt FROM sesiuni WHERE tema_id=? AND user_id=? AND completat=1',
            (tema_id, user['id'])
        ).fetchone()['cnt']
        admis = db.execute(
            'SELECT * FROM sesiuni WHERE tema_id=? AND user_id=? AND completat=1 AND scor>=3 ORDER BY scor DESC LIMIT 1',
            (tema_id, user['id'])
        ).fetchone()

    # Verifică dacă materialul a fost parcurs
    material_parcurs = db.execute(
        'SELECT id FROM vizualizari WHERE user_id=? AND tema_id=?',
        (user['id'], tema_id)
    ).fetchone() is not None
    if not material_parcurs:
        db.close()
        flash('Trebuie să parcurgi integral materialul înainte de a susține evaluarea!', 'warning')
        return redirect(url_for('tema_view', tema_id=tema_id, trimestru=trimestru))

    # A obținut deja ADMIS (pentru acest trimestru)?
    if admis:
        db.close()
        return redirect(url_for('rezultat', sesiune_id=admis['id']))

    # A epuizat toate tentativele?
    if nr_tentative >= MAX_TENTATIVE:
        if tema['trimestrial']:
            best = db.execute(
                'SELECT * FROM sesiuni WHERE tema_id=? AND user_id=? AND trimestru=? AND completat=1 ORDER BY scor DESC LIMIT 1',
                (tema_id, user['id'], trimestru)
            ).fetchone()
        else:
            best = db.execute(
                'SELECT * FROM sesiuni WHERE tema_id=? AND user_id=? AND completat=1 ORDER BY scor DESC LIMIT 1',
                (tema_id, user['id'])
            ).fetchone()
        db.close()
        flash(f'Ai utilizat toate cele {MAX_TENTATIVE} încercări disponibile.', 'warning')
        return redirect(url_for('rezultat', sesiune_id=best['id']))

    # Selectează random 5 întrebări din bancă
    import random as _random
    toate_intrebarile = db.execute(
        'SELECT * FROM intrebari WHERE tema_id = ?', (tema_id,)
    ).fetchall()
    if len(toate_intrebarile) < 5:
        flash('Quiz-ul nu este complet configurat pentru această temă!', 'warning')
        db.close()
        return redirect(url_for('tema_view', tema_id=tema_id, trimestru=trimestru or None))
    intrebari = _random.sample(list(toate_intrebarile), 5)

    tentativa_curenta = nr_tentative + 1

    if request.method == 'POST':
        raspunsuri = {}
        scor = 0
        for intr in intrebari:
            corecte_set = set(intr['raspuns_corect'].split(','))
            multiple = len(corecte_set) > 1
            if multiple:
                date_list = sorted(request.form.getlist(f'raspuns_{intr["id"]}'))
                dat = ','.join(date_list)
            else:
                dat = request.form.get(f'raspuns_{intr["id"]}', '')
            ok = set(dat.split(',')) == corecte_set if dat else False
            raspunsuri[str(intr['id'])] = {
                'dat': dat, 'corect': intr['raspuns_corect'], 'ok': ok, 'multiple': multiple
            }
            if ok:
                scor += 1
        sesiune_id = db.execute(
            '''INSERT INTO sesiuni
               (tema_id, user_id, nume, functie, sectie, tip_personal, scor, raspunsuri,
                completat, tentativa, trimestru, data)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?, ?)''',
            (tema_id, user['id'], user['nume'], user['functie'], user['sectie'],
             user['tip_personal'], scor, json.dumps(raspunsuri, ensure_ascii=False),
             tentativa_curenta, trimestru, datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
        ).lastrowid
        db.commit()
        db.close()
        return redirect(url_for('rezultat', sesiune_id=sesiune_id))
    db.close()
    return render_template('quiz.html', tema=tema, intrebari=intrebari, luni=LUNI_RO, user=user,
                           tentativa_curenta=tentativa_curenta, max_tentative=MAX_TENTATIVE,
                           trimestru=trimestru, trimestre=TRIMESTRE)


@app.route('/rezultat/<int:sesiune_id>')
def rezultat(sesiune_id):
    if not session.get('user_id') and not session.get('admin'):
        return redirect(url_for('login'))
    db = get_db()
    sesiune = db.execute(
        'SELECT s.*, t.titlu, t.luna, t.an FROM sesiuni s JOIN teme t ON t.id = s.tema_id WHERE s.id = ?',
        (sesiune_id,)
    ).fetchone()
    if not sesiune:
        db.close()
        return redirect(url_for('teme_lista'))
    intrebari = db.execute(
        'SELECT * FROM intrebari WHERE tema_id = ?', (sesiune['tema_id'],)
    ).fetchall()
    raspunsuri = json.loads(sesiune['raspunsuri']) if sesiune['raspunsuri'] else {}
    calificativ = 'ADMIS' if sesiune['scor'] >= 3 else 'RESPINS'
    # Arată răspunsurile corecte doar dacă: ADMIS sau toate tentativele epuizate
    nr_tentative_user = 0
    if sesiune['user_id']:
        nr_tentative_user = db.execute(
            'SELECT COUNT(*) as cnt FROM sesiuni WHERE tema_id=? AND user_id=? AND completat=1',
            (sesiune['tema_id'], sesiune['user_id'])
        ).fetchone()['cnt']
    arata_raspunsuri = (calificativ == 'ADMIS') or (nr_tentative_user >= MAX_TENTATIVE)
    db.close()
    return render_template('rezultat.html', sesiune=sesiune, intrebari=intrebari,
                           raspunsuri=raspunsuri, luni=LUNI_RO,
                           calificativ=calificativ,
                           arata_raspunsuri=arata_raspunsuri,
                           tentative_ramase=max(0, MAX_TENTATIVE - nr_tentative_user))


@app.route('/proces_verbal/<int:sesiune_id>')
def proces_verbal(sesiune_id):
    if not session.get('user_id') and not session.get('admin'):
        return redirect(url_for('login'))
    db = get_db()
    sesiune = db.execute(
        'SELECT s.*, t.titlu, t.luna, t.an FROM sesiuni s JOIN teme t ON t.id = s.tema_id WHERE s.id = ?',
        (sesiune_id,)
    ).fetchone()
    if not sesiune:
        db.close()
        return redirect(url_for('teme_lista'))
    db.close()
    try:
        data_obj = datetime.strptime(sesiune['data'], '%Y-%m-%d %H:%M:%S')
        data_formatata = data_obj.strftime('%d.%m.%Y')
    except Exception:
        data_formatata = str(sesiune['data'])[:10] if sesiune['data'] else ''
    return render_template('proces_verbal.html', sesiune=sesiune, luni=LUNI_RO,
                           data_formatata=data_formatata,
                           calificativ='ADMIS' if sesiune['scor'] >= 3 else 'RESPINS',
                           sesiune_nr=f"{sesiune_id:04d}")


# ─────────────── SERVE UPLOADS ───────────────

@app.route('/uploads/slides/<int:tema_id>/<filename>')
@login_required
def serve_slide_image(tema_id, filename):
    folder = os.path.join(app.config['UPLOAD_FOLDER'], 'slides', str(tema_id))
    return send_from_directory(folder, filename)


@app.route('/uploads/videos/<filename>')
@login_required
def serve_video(filename):
    return send_from_directory(os.path.join(app.config['UPLOAD_FOLDER'], 'videos'), filename)


@app.route('/uploads/pptx/<filename>')
@login_required
def serve_pptx(filename):
    return send_from_directory(os.path.join(app.config['UPLOAD_FOLDER'], 'pptx'), filename)


@app.route('/uploads/pdf/<filename>')
@login_required
def serve_pdf(filename):
    return send_from_directory(
        os.path.join(app.config['UPLOAD_FOLDER'], 'pdf'), filename,
        mimetype='application/pdf'
    )


@app.route('/tema/<int:tema_id>/parcurs', methods=['POST'])
@login_required
def marcare_parcurs(tema_id):
    """Marchează materialul ca parcurs integral de utilizatorul curent."""
    user = get_current_user()
    db = get_db()
    try:
        db.execute(
            'INSERT OR IGNORE INTO vizualizari (user_id, tema_id) VALUES (?, ?)',
            (user['id'], tema_id)
        )
        db.commit()
    except Exception:
        pass
    db.close()
    return ('', 204)


# ─────────────── ADMIN LOGIN ───────────────

@app.route('/admin/login', methods=['GET', 'POST'])
def admin_login():
    if request.method == 'POST':
        if request.form.get('password') == ADMIN_PASSWORD:
            session['admin'] = True
            return redirect(url_for('admin_dashboard'))
        flash('Parolă incorectă!', 'danger')
    return render_template('admin/login.html')


@app.route('/admin/logout')
def admin_logout():
    session.pop('admin', None)
    return redirect(url_for('admin_login'))


# ─────────────── ADMIN DASHBOARD ───────────────

@app.route('/admin')
@admin_required
def admin_dashboard():
    db = get_db()
    teme = db.execute('''
        SELECT t.*, COUNT(DISTINCT i.id) as nr_intrebari,
               COUNT(DISTINCT s.id) as nr_completari
        FROM teme t
        LEFT JOIN intrebari i ON i.tema_id = t.id
        LEFT JOIN sesiuni s ON s.tema_id = t.id AND s.completat = 1
        GROUP BY t.id ORDER BY t.an DESC, t.luna DESC
    ''').fetchall()
    stats = db.execute('''
        SELECT
            (SELECT COUNT(*) FROM teme) as total_teme,
            (SELECT COUNT(*) FROM users WHERE activ = 1) as total_users,
            COUNT(DISTINCT s.id) as total_sesiuni,
            COALESCE(AVG(s.scor), 0) as medie_scor
        FROM sesiuni s WHERE s.completat = 1
    ''').fetchone()
    db.close()
    return render_template('admin/dashboard.html', teme=teme, stats=stats, luni=LUNI_RO)


# ─────────────── ADMIN — GESTIONARE UTILIZATORI ───────────────

@app.route('/admin/utilizatori')
@admin_required
def admin_users():
    db = get_db()
    users = db.execute(
        'SELECT *, (SELECT COUNT(*) FROM sesiuni WHERE user_id = users.id AND completat=1) as nr_evaluari FROM users ORDER BY sectie, nume'
    ).fetchall()
    db.close()
    return render_template('admin/users.html', users=users)


@app.route('/admin/utilizatori/add', methods=['GET', 'POST'])
@admin_required
def admin_add_user():
    if request.method == 'POST':
        username = request.form.get('username', '').strip().lower()
        nume = request.form.get('nume', '').strip()
        functie = request.form.get('functie', '').strip()
        if functie == 'Altele':
            functie = request.form.get('functie_alt', '').strip() or 'Altele'
        sectie = request.form.get('sectie', '').strip()
        if sectie == 'Altele':
            sectie = request.form.get('sectie_alt', '').strip() or 'Altele'
        tip_personal = request.form.get('tip_personal', 'medical')
        parola = request.form.get('parola', '').strip()
        must_change = 1 if request.form.get('must_change') else 0

        if not all([username, nume, functie, sectie, parola]):
            flash('Toate câmpurile obligatorii trebuie completate!', 'danger')
            return render_template('admin/add_user.html', sectii=SECTII, functii=FUNCTII)

        if len(parola) < 6:
            flash('Parola trebuie să aibă minimum 6 caractere!', 'danger')
            return render_template('admin/add_user.html', sectii=SECTII, functii=FUNCTII)

        db = get_db()
        existing = db.execute('SELECT id FROM users WHERE username = ?', (username,)).fetchone()
        if existing:
            db.close()
            flash(f'Username "{username}" există deja!', 'danger')
            return render_template('admin/add_user.html', sectii=SECTII, functii=FUNCTII)

        db.execute(
            '''INSERT INTO users (username, password_hash, nume, functie, sectie, tip_personal, must_change_password)
               VALUES (?, ?, ?, ?, ?, ?, ?)''',
            (username, generate_password_hash(parola, method='pbkdf2:sha256'), nume, functie, sectie, tip_personal, must_change)
        )
        db.commit()
        db.close()
        flash(f'Contul pentru "{nume}" a fost creat! Username: {username}', 'success')
        return redirect(url_for('admin_users'))
    return render_template('admin/add_user.html', sectii=SECTII, functii=FUNCTII)


@app.route('/admin/utilizatori/<int:user_id>/edit', methods=['GET', 'POST'])
@admin_required
def admin_edit_user(user_id):
    db = get_db()
    user = db.execute('SELECT * FROM users WHERE id = ?', (user_id,)).fetchone()
    if not user:
        db.close()
        return redirect(url_for('admin_users'))
    if request.method == 'POST':
        nume = request.form.get('nume', '').strip()
        functie = request.form.get('functie', '').strip()
        if functie == 'Altele':
            functie = request.form.get('functie_alt', '').strip() or 'Altele'
        sectie = request.form.get('sectie', '').strip()
        if sectie == 'Altele':
            sectie = request.form.get('sectie_alt', '').strip() or 'Altele'
        tip_personal = request.form.get('tip_personal', 'medical')
        activ = 1 if request.form.get('activ') else 0
        db.execute(
            'UPDATE users SET nume=?, functie=?, sectie=?, tip_personal=?, activ=? WHERE id=?',
            (nume, functie, sectie, tip_personal, activ, user_id)
        )
        # Reset parola dacă e completată
        parola_noua = request.form.get('parola_noua', '').strip()
        if parola_noua:
            if len(parola_noua) < 6:
                db.close()
                flash('Parola nouă trebuie să aibă minimum 6 caractere!', 'danger')
                return render_template('admin/edit_user.html', user=user, sectii=SECTII, functii=FUNCTII)
            db.execute(
                'UPDATE users SET password_hash=?, must_change_password=1 WHERE id=?',
                (generate_password_hash(parola_noua, method='pbkdf2:sha256'), user_id)
            )
        db.commit()
        db.close()
        flash(f'Contul "{nume}" a fost actualizat!', 'success')
        return redirect(url_for('admin_users'))
    db.close()
    return render_template('admin/edit_user.html', user=user, sectii=SECTII, functii=FUNCTII)


@app.route('/admin/utilizatori/<int:user_id>/toggle', methods=['POST'])
@admin_required
def admin_toggle_user(user_id):
    db = get_db()
    user = db.execute('SELECT activ, nume FROM users WHERE id = ?', (user_id,)).fetchone()
    if user:
        new_status = 0 if user['activ'] else 1
        db.execute('UPDATE users SET activ = ? WHERE id = ?', (new_status, user_id))
        db.commit()
        status_text = 'activat' if new_status else 'dezactivat'
        flash(f'Contul "{user["nume"]}" a fost {status_text}.', 'success')
    db.close()
    return redirect(url_for('admin_users'))


@app.route('/admin/utilizatori/<int:user_id>/delete', methods=['POST'])
@admin_required
def admin_delete_user(user_id):
    db = get_db()
    user = db.execute('SELECT nume FROM users WHERE id = ?', (user_id,)).fetchone()
    if user:
        db.execute('DELETE FROM users WHERE id = ?', (user_id,))
        db.commit()
        flash(f'Contul "{user["nume"]}" a fost șters.', 'success')
    db.close()
    return redirect(url_for('admin_users'))


@app.route('/admin/utilizatori/import', methods=['POST'])
@admin_required
def admin_import_users():
    """Import utilizatori din CSV (username;parola;nume;functie;sectie;tip_personal)"""
    f = request.files.get('csv_file')
    if not f or not f.filename.endswith('.csv'):
        flash('Selectați un fișier CSV valid!', 'danger')
        return redirect(url_for('admin_users'))
    content = f.read().decode('utf-8-sig')
    reader = csv.DictReader(io.StringIO(content), delimiter=';')
    db = get_db()
    added = 0
    errors = []
    for row in reader:
        try:
            username = row.get('username', '').strip().lower()
            parola = row.get('parola', '').strip()
            nume = row.get('nume', '').strip()
            functie = row.get('functie', '').strip()
            sectie = row.get('sectie', '').strip()
            tip = row.get('tip_personal', 'medical').strip()
            if not all([username, parola, nume, functie, sectie]):
                errors.append(f'Rând incomplet: {username}')
                continue
            existing = db.execute('SELECT id FROM users WHERE username = ?', (username,)).fetchone()
            if existing:
                errors.append(f'Există deja: {username}')
                continue
            db.execute(
                'INSERT INTO users (username, password_hash, nume, functie, sectie, tip_personal, must_change_password) VALUES (?,?,?,?,?,?,1)',
                (username, generate_password_hash(parola, method='pbkdf2:sha256'), nume, functie, sectie, tip)
            )
            added += 1
        except Exception as e:
            errors.append(str(e))
    db.commit()
    db.close()
    flash(f'{added} conturi importate cu succes!' + (f' Erori: {", ".join(errors)}' if errors else ''), 'success' if added else 'warning')
    return redirect(url_for('admin_users'))


# ─────────────── ADMIN — TEME ───────────────

@app.route('/admin/tema/add', methods=['GET', 'POST'])
@admin_required
def admin_add_tema():
    if request.method == 'POST':
        titlu = request.form.get('titlu', '').strip()
        descriere = request.form.get('descriere', '').strip()
        luna = int(request.form.get('luna', 1))
        an = int(request.form.get('an', datetime.now().year))
        tip_personal = request.form.get('tip_personal', 'ambele')
        activa = 1 if request.form.get('activa') else 0
        if not titlu:
            flash('Titlul este obligatoriu!', 'danger')
            return render_template('admin/add_tema.html', luni=LUNI_RO, an_curent=datetime.now().year)
        db = get_db()
        tema_id = db.execute(
            'INSERT INTO teme (titlu, descriere, luna, an, tip_personal, activa) VALUES (?, ?, ?, ?, ?, ?)',
            (titlu, descriere, luna, an, tip_personal, activa)
        ).lastrowid
        db.commit()
        fisier_ppt = None
        fisier_video = None
        fisier_pdf = None
        slides_json = None
        if 'fisier_ppt' in request.files:
            f = request.files['fisier_ppt']
            if f and f.filename and allowed_file(f.filename, ALLOWED_PPT):
                fn = f"{tema_id}_{secure_filename(f.filename)}"
                ppt_path = os.path.join(app.config['UPLOAD_FOLDER'], 'pptx', fn)
                f.save(ppt_path)
                fisier_ppt = fn
                slides_data = extract_pptx_slides(ppt_path, tema_id)
                if slides_data:
                    slides_json = json.dumps(slides_data, ensure_ascii=False)
        if 'fisier_pdf' in request.files:
            f = request.files['fisier_pdf']
            if f and f.filename and allowed_file(f.filename, ALLOWED_PDF):
                fn = f"{tema_id}_{secure_filename(f.filename)}"
                os.makedirs(os.path.join(app.config['UPLOAD_FOLDER'], 'pdf'), exist_ok=True)
                f.save(os.path.join(app.config['UPLOAD_FOLDER'], 'pdf', fn))
                fisier_pdf = fn
        if 'fisier_video' in request.files:
            f = request.files['fisier_video']
            if f and f.filename and allowed_file(f.filename, ALLOWED_VIDEO):
                fn = f"{tema_id}_{secure_filename(f.filename)}"
                f.save(os.path.join(app.config['UPLOAD_FOLDER'], 'videos', fn))
                fisier_video = fn
        db.execute('UPDATE teme SET fisier_ppt=?, fisier_pdf=?, fisier_video=?, slides_json=? WHERE id=?',
                   (fisier_ppt, fisier_pdf, fisier_video, slides_json, tema_id))
        db.commit()
        db.close()
        flash(f'Tema "{titlu}" a fost adăugată! Configurează acum quiz-ul.', 'success')
        return redirect(url_for('admin_quiz', tema_id=tema_id))
    return render_template('admin/add_tema.html', luni=LUNI_RO, an_curent=datetime.now().year)


@app.route('/admin/tema/<int:tema_id>/reextract', methods=['POST'])
@admin_required
def admin_reextract_slides(tema_id):
    """Reextrage slide-urile PPT ca imagini (foloseşte PowerPoint)."""
    db = get_db()
    tema = db.execute('SELECT * FROM teme WHERE id = ?', (tema_id,)).fetchone()
    if not tema or not tema['fisier_ppt']:
        flash('Tema nu are fișier PPT încărcat.', 'warning')
        db.close()
        return redirect(url_for('admin_edit_tema', tema_id=tema_id))
    ppt_path = os.path.join(app.config['UPLOAD_FOLDER'], 'pptx', tema['fisier_ppt'])
    if not os.path.exists(ppt_path):
        flash('Fișierul PPT nu a fost găsit pe disc.', 'danger')
        db.close()
        return redirect(url_for('admin_edit_tema', tema_id=tema_id))
    slides_data = extract_pptx_slides(ppt_path, tema_id)
    if slides_data:
        db.execute('UPDATE teme SET slides_json=? WHERE id=?',
                   (json.dumps(slides_data, ensure_ascii=False), tema_id))
        db.commit()
        flash(f'Slide-urile au fost re-extrase cu succes ({len(slides_data)} slide-uri).', 'success')
    else:
        flash('Eroare la re-extragerea slide-urilor.', 'danger')
    db.close()
    return redirect(url_for('admin_edit_tema', tema_id=tema_id))


@app.route('/admin/tema/<int:tema_id>/edit', methods=['GET', 'POST'])
@admin_required
def admin_edit_tema(tema_id):
    db = get_db()
    tema = db.execute('SELECT * FROM teme WHERE id = ?', (tema_id,)).fetchone()
    if not tema:
        db.close()
        flash('Tema nu a fost găsită!', 'danger')
        return redirect(url_for('admin_dashboard'))
    if request.method == 'POST':
        titlu = request.form.get('titlu', '').strip()
        descriere = request.form.get('descriere', '').strip()
        luna = int(request.form.get('luna', 1))
        an = int(request.form.get('an', datetime.now().year))
        tip_personal = request.form.get('tip_personal', 'ambele')
        activa = 1 if request.form.get('activa') else 0
        fisier_ppt = tema['fisier_ppt']
        fisier_pdf = tema['fisier_pdf'] if 'fisier_pdf' in tema.keys() else None
        fisier_video = tema['fisier_video']
        slides_json = tema['slides_json']
        if 'fisier_ppt' in request.files:
            f = request.files['fisier_ppt']
            if f and f.filename and allowed_file(f.filename, ALLOWED_PPT):
                fn = f"{tema_id}_{secure_filename(f.filename)}"
                ppt_path = os.path.join(app.config['UPLOAD_FOLDER'], 'pptx', fn)
                f.save(ppt_path)
                fisier_ppt = fn
                slides_data = extract_pptx_slides(ppt_path, tema_id)
                if slides_data:
                    slides_json = json.dumps(slides_data, ensure_ascii=False)
        if 'fisier_pdf' in request.files:
            f = request.files['fisier_pdf']
            if f and f.filename and allowed_file(f.filename, ALLOWED_PDF):
                fn = f"{tema_id}_{secure_filename(f.filename)}"
                os.makedirs(os.path.join(app.config['UPLOAD_FOLDER'], 'pdf'), exist_ok=True)
                f.save(os.path.join(app.config['UPLOAD_FOLDER'], 'pdf', fn))
                fisier_pdf = fn
        if 'fisier_video' in request.files:
            f = request.files['fisier_video']
            if f and f.filename and allowed_file(f.filename, ALLOWED_VIDEO):
                fn = f"{tema_id}_{secure_filename(f.filename)}"
                f.save(os.path.join(app.config['UPLOAD_FOLDER'], 'videos', fn))
                fisier_video = fn
        db.execute(
            'UPDATE teme SET titlu=?, descriere=?, luna=?, an=?, tip_personal=?, activa=?, fisier_ppt=?, fisier_pdf=?, fisier_video=?, slides_json=? WHERE id=?',
            (titlu, descriere, luna, an, tip_personal, activa, fisier_ppt, fisier_pdf, fisier_video, slides_json, tema_id)
        )
        db.commit()
        db.close()
        flash('Tema a fost actualizată!', 'success')
        return redirect(url_for('admin_dashboard'))
    db.close()
    return render_template('admin/edit_tema.html', tema=tema, luni=LUNI_RO, an_curent=datetime.now().year)


@app.route('/admin/tema/<int:tema_id>/delete', methods=['POST'])
@admin_required
def admin_delete_tema(tema_id):
    db = get_db()
    db.execute('DELETE FROM intrebari WHERE tema_id = ?', (tema_id,))
    db.execute('DELETE FROM teme WHERE id = ?', (tema_id,))
    db.commit()
    db.close()
    flash('Tema a fost ștearsă!', 'success')
    return redirect(url_for('admin_dashboard'))


@app.route('/admin/tema/<int:tema_id>/toggle', methods=['POST'])
@admin_required
def admin_toggle_tema(tema_id):
    db = get_db()
    tema = db.execute('SELECT activa FROM teme WHERE id = ?', (tema_id,)).fetchone()
    if tema:
        db.execute('UPDATE teme SET activa = ? WHERE id = ?',
                   (0 if tema['activa'] else 1, tema_id))
        db.commit()
    db.close()
    return redirect(url_for('admin_dashboard'))


def _generate_questions_local(text, nr_intrebari=10):
    """Generează întrebări corecte și complete din text, fără API extern."""
    import re, random as _rnd

    def curata(s):
        s = re.sub(r'^\[Slide \d+\]\s*', '', s)
        s = re.sub(r'^\[Pagina \d+\]\s*', '', s)
        s = re.sub(r'^Art\.\s*\d+[\.\s]*(?:\(\d+\))?\s*', '', s)   # Art.5. (1)
        s = re.sub(r'^\d+[\.\)\-]\s*', '', s)
        s = re.sub(r'\s+', ' ', s).strip().strip('.')
        return s

    def trunchiere_curata(s, max_len=150):
        """Trunchiază la limita unui cuvânt, fără a lăsa text incomplet."""
        s = s.strip()
        if len(s) <= max_len:
            return s
        s = s[:max_len]
        # Trunchiază la ultimul spațiu
        idx = s.rfind(' ')
        if idx > max_len * 0.6:
            s = s[:idx]
        return s.strip().rstrip(',;:')

    # ── Extrage propoziții complete ──
    linii_brute = re.split(r'\n', text)
    propozitii = []
    for linie in linii_brute:
        linie = curata(linie)
        if len(linie) < 25 or len(linie) > 280:
            continue
        if re.match(r'^\d+\s*/\s*\d+$', linie):          # "3 / 48"
            continue
        if re.match(r'^[A-ZĂÂÎȘȚ\s\-–—©®]{4,}$', linie): # titluri majuscule
            continue
        if linie.startswith('http') or linie.startswith('www'):
            continue
        if re.match(r'^Art\.\s*\d+', linie):               # linii care mai conțin Art.
            continue
        propozitii.append(linie)

    propozitii = list(dict.fromkeys(propozitii))

    if len(propozitii) < 6:
        return []

    intrebari = []
    folosite = set()

    # ────────────────────────────────────────────────
    # TIP A: „SUBIECT este/reprezintă/înseamnă RĂSPUNS"
    # Întrebare: „Ce este/reprezintă SUBIECT?"
    # Răspuns corect: RĂSPUNS
    # Distractori: alte RĂSPUNSURI din text
    # ────────────────────────────────────────────────
    cuvinte_respinse_sub = re.compile(
        r'\b(nu|nicio|niciun|nimeni|fiecare|orice|dacă|când|care|că|și|sau|dar|'
        r'pentru că|deoarece|totuși|astfel|deci|prin urmare|DE CE|ESTE|SUNT)\b',
        re.IGNORECASE
    )

    def sub_valid(sub):
        """Returnează True dacă subiectul este o sintagmă validă pentru o întrebare."""
        sub = sub.strip()
        if len(sub) < 3 or len(sub) > 60:
            return False
        if len(sub.split()) > 7:
            return False
        if cuvinte_respinse_sub.search(sub):
            return False
        # Respinge dacă conține exclusiv majuscule (titlu de secțiune)
        if re.match(r'^[A-ZĂÂÎȘȚ\s\-–—]+$', sub):
            return False
        # Respinge dacă ultimul cuvânt e prepoziție/conjuncție
        ultim = sub.split()[-1].lower()
        if ultim in ('nu', 'de', 'în', 'la', 'cu', 'pe', 'și', 'sau', 'că', 'să'):
            return False
        return True

    pat_def = re.compile(
        r'^(?P<sub>[A-ZĂÂÎȘȚ][^,;:]{3,55}?)\s+(?P<verb>este|reprezintă|înseamnă|constă în|'
        r'se definește ca|are rolul de a|se caracterizează prin|este definit ca|este cunoscut ca)'
        r'\s+(?P<def>.{15,200})$',
        re.IGNORECASE
    )
    definitii = {}
    for p in propozitii:
        m = pat_def.match(p)
        if m:
            sub = m.group('sub').strip().rstrip(',;:')
            if not sub_valid(sub):
                continue
            verb = m.group('verb').strip()
            defn = m.group('def').strip().rstrip('.;')
            # Respinge definiții care sunt doar titluri sau liste de cuvinte cu ·
            if '·' in defn or re.match(r'^[A-ZĂÂÎȘȚ\s\-–—·]+$', defn):
                continue
            if len(defn) < 15:
                continue
            if sub.lower() not in definitii:
                definitii[sub.lower()] = (sub, verb, defn, p)

    subiecte = list(definitii.keys())
    _rnd.shuffle(subiecte)
    for cheie in subiecte:
        if len(intrebari) >= nr_intrebari:
            break
        sub, verb, defn, fraza_orig = definitii[cheie]
        if fraza_orig in folosite:
            continue
        alte_def = [definitii[k][2] for k in definitii if k != cheie and definitii[k][2] != defn]
        completare = [p for p in propozitii if p not in folosite and p != fraza_orig and len(p) > 20]
        pool = list(dict.fromkeys(alte_def + completare))
        if len(pool) < 3:
            continue
        distractori = _rnd.sample(pool[:30], 3)
        corect = trunchiere_curata(defn)
        variante = [corect] + [trunchiere_curata(d) for d in distractori]
        _rnd.shuffle(variante)
        litera = ['a', 'b', 'c', 'd'][variante.index(corect)]
        intrebari.append({
            'intrebare': f'Ce {verb} {sub}?',
            'raspuns_a': variante[0], 'raspuns_b': variante[1],
            'raspuns_c': variante[2], 'raspuns_d': variante[3],
            'raspuns_corect': litera,
        })
        folosite.add(fraza_orig)

    # ────────────────────────────────────────────────
    # TIP B: Propoziții cu verb-cheie → întrebare despre subiect
    # „Accesul venos se realizează prin canulare" →
    # „Cum se realizează accesul venos?" / corect: „prin canulare"
    # ────────────────────────────────────────────────
    pat_actiune = re.compile(
        r'^(?P<sub>.{5,60}?)\s+(?P<verb>se realizează|se efectuează|se administrează|se aplică|'
        r'se verifică|se utilizează|se face|se montează|se introduce|se asigură|se previne|'
        r'trebuie să|trebuie verificat|este obligatori|este necesar să|se interzice|'
        r'se recomandă|se impune|se calculează|se măsoară)\s+(?P<rest>.{10,180})$',
        re.IGNORECASE
    )
    actiuni = []
    for p in propozitii:
        m = pat_actiune.match(p)
        if m and p not in folosite:
            actiuni.append((m.group('sub').strip(), m.group('verb').strip(), m.group('rest').strip().rstrip('.;'), p))
    _rnd.shuffle(actiuni)
    intrebari_verb = {
        'se realizează': 'Cum se realizează {}?',
        'se efectuează': 'Cum se efectuează {}?',
        'se administrează': 'Cum se administrează {}?',
        'se aplică': 'Cum se aplică {}?',
        'se verifică': 'Ce se verifică la {}?',
        'se utilizează': 'Cum se utilizează {}?',
        'se face': 'Cum se face {}?',
        'se montează': 'Cum se montează {}?',
        'se introduce': 'Cum se introduce {}?',
        'se asigură': 'Cum se asigură {}?',
        'se previne': 'Cum se previne {}?',
        'trebuie să': 'Ce trebuie să facă {} conform protocolului?',
        'trebuie verificat': 'Ce trebuie verificat la {}?',
        'este obligatori': 'Ce este obligatoriu pentru {}?',
        'este necesar să': 'Ce este necesar pentru {}?',
        'se interzice': 'Ce se interzice în cazul {}?',
        'se recomandă': 'Ce se recomandă pentru {}?',
        'se impune': 'Ce se impune în cazul {}?',
        'se calculează': 'Cum se calculează {}?',
        'se măsoară': 'Cum se măsoară {}?',
    }
    for sub, verb, rest, fraza_orig in actiuni:
        if len(intrebari) >= nr_intrebari:
            break
        if fraza_orig in folosite:
            continue
        # Respinge subiecte prea lungi sau cu virgule
        if ',' in sub or len(sub.split()) > 7:
            continue
        template = intrebari_verb.get(verb.lower(), 'Ce se întâmplă cu {} conform materialului?')
        intrebare_text = template.format(sub)
        corect = trunchiere_curata(rest)
        candidati = [trunchiere_curata(p) for p in propozitii if p not in folosite and p != fraza_orig and len(p) > 15]
        alte_rest = [trunchiere_curata(r) for s, v, r, fo in actiuni if fo != fraza_orig and r != rest]
        pool = list(dict.fromkeys(alte_rest + candidati))
        if len(pool) < 3:
            continue
        distractori = _rnd.sample(pool[:30], 3)
        variante = [corect] + distractori
        _rnd.shuffle(variante)
        litera = ['a', 'b', 'c', 'd'][variante.index(corect)]
        intrebari.append({
            'intrebare': intrebare_text,
            'raspuns_a': variante[0], 'raspuns_b': variante[1],
            'raspuns_c': variante[2], 'raspuns_d': variante[3],
            'raspuns_corect': litera,
        })
        folosite.add(fraza_orig)

    # ────────────────────────────────────────────────
    # TIP C: Completare lacună cu termeni specifici domeniului
    # Scoate un substantiv important din propoziție
    # ────────────────────────────────────────────────
    pat_substantiv = re.compile(
        r'\b([A-ZĂÂÎȘȚ][a-zăâîșț]{4,30}(?:\s+[a-zăâîșț]{3,20}){0,2})\b'
    )
    # Colectează toți termenii din text pentru distractori
    toti_termenii = list(set(pat_substantiv.findall(text)))
    toti_termenii = [t for t in toti_termenii if 5 <= len(t) <= 50
                     and not re.match(r'^(Slide|Pagina|Partea|Capitolul|Anexa)$', t)]

    propozitii_lacuna = [p for p in propozitii if p not in folosite and len(p) > 45]
    _rnd.shuffle(propozitii_lacuna)
    for fraza in propozitii_lacuna:
        if len(intrebari) >= nr_intrebari:
            break
        termeni_in_fraza = pat_substantiv.findall(fraza)
        termeni_in_fraza = [t for t in termeni_in_fraza if 5 <= len(t) <= 50
                            and t in toti_termenii]
        if not termeni_in_fraza:
            continue
        # Alege termenul cel mai lung (mai specific)
        termen = max(termeni_in_fraza, key=len)
        fraza_lacuna = fraza.replace(termen, '___________', 1)
        if fraza_lacuna == fraza:
            continue
        alte_d = [t for t in toti_termenii if t != termen and t not in fraza]
        if len(alte_d) < 3:
            continue
        distractori = _rnd.sample(alte_d[:50], 3)
        variante = [termen] + distractori
        _rnd.shuffle(variante)
        litera = ['a', 'b', 'c', 'd'][variante.index(termen)]
        intrebari.append({
            'intrebare': f'Completați spațiul: „{fraza_lacuna[:200]}"',
            'raspuns_a': variante[0], 'raspuns_b': variante[1],
            'raspuns_c': variante[2], 'raspuns_d': variante[3],
            'raspuns_corect': litera,
        })
        folosite.add(fraza)

    # ────────────────────────────────────────────────
    # TIP D: Fallback — „Care afirmație este corectă?"
    # Doar dacă nu s-au generat suficiente întrebări
    # ────────────────────────────────────────────────
    ramase = [p for p in propozitii if p not in folosite and len(p) > 30]
    _rnd.shuffle(ramase)
    for fraza in ramase:
        if len(intrebari) >= nr_intrebari:
            break
        candidati = [p[:200] for p in propozitii if p not in folosite and p != fraza and len(p) > 20]
        if len(candidati) < 3:
            continue
        distractori = _rnd.sample(candidati[:40], 3)
        corect = trunchiere_curata(fraza, 180)
        variante = [corect] + [trunchiere_curata(d, 180) for d in distractori]
        _rnd.shuffle(variante)
        litera = ['a', 'b', 'c', 'd'][variante.index(corect)]
        intrebari.append({
            'intrebare': 'Care dintre următoarele afirmații din materialul de instruire este corectă?',
            'raspuns_a': variante[0], 'raspuns_b': variante[1],
            'raspuns_c': variante[2], 'raspuns_d': variante[3],
            'raspuns_corect': litera,
        })
        folosite.add(fraza)

    _rnd.shuffle(intrebari)
    return intrebari[:nr_intrebari]


def _extract_text_from_pptx(pptx_path):
    """Extrage textul dintr-un fișier PPTX."""
    if not PPTX_AVAILABLE:
        return ''
    try:
        prs = Presentation(pptx_path)
        parts = []
        for i, slide in enumerate(prs.slides, 1):
            slide_texts = []
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for para in shape.text_frame.paragraphs:
                        t = para.text.strip()
                        if t:
                            slide_texts.append(t)
            if slide_texts:
                parts.append(f'[Slide {i}]\n' + '\n'.join(slide_texts))
        return '\n\n'.join(parts)
    except Exception:
        return ''


def _extract_text_from_pdf(pdf_path):
    """Extrage textul dintr-un fișier PDF."""
    try:
        import pypdf
        reader = pypdf.PdfReader(pdf_path)
        parts = []
        for i, page in enumerate(reader.pages, 1):
            t = page.extract_text() or ''
            t = t.strip()
            if t:
                parts.append(f'[Pagina {i}]\n{t}')
        return '\n\n'.join(parts)
    except Exception:
        return ''


@app.route('/admin/tema/<int:tema_id>/generate_quiz_ai', methods=['POST'])
@admin_required
def admin_generate_quiz_ai(tema_id):
    """Generează întrebări de quiz automat cu Google Gemini din textul temei."""
    db = get_db()
    tema = db.execute('SELECT * FROM teme WHERE id = ?', (tema_id,)).fetchone()
    if not tema:
        db.close()
        return json.dumps({'error': 'Tema nu a fost găsită.'}), 404, {'Content-Type': 'application/json'}

    # Extrage textul din PDF sau PPT
    text = ''
    pdf_col = 'fisier_pdf' if 'fisier_pdf' in tema.keys() else None
    if pdf_col and tema[pdf_col]:
        pdf_path = os.path.join(app.config['UPLOAD_FOLDER'], 'pdf', tema[pdf_col])
        if os.path.exists(pdf_path):
            text = _extract_text_from_pdf(pdf_path)
    if not text and tema['fisier_ppt']:
        ppt_path = os.path.join(app.config['UPLOAD_FOLDER'], 'pptx', tema['fisier_ppt'])
        if os.path.exists(ppt_path):
            text = _extract_text_from_pptx(ppt_path)

    if not text or len(text.strip()) < 50:
        db.close()
        return json.dumps({'error': 'Nu s-a putut extrage text suficient din materialul temei. Asigurați-vă că există un fișier PDF sau PPT cu text.'}), 400, {'Content-Type': 'application/json'}

    api_key = request.form.get('api_key', '').strip() or os.environ.get('GEMINI_API_KEY', '') or os.environ.get('OPENAI_API_KEY', '')
    nr_intrebari = int(request.form.get('nr_intrebari', 10))
    nr_intrebari = max(5, min(20, nr_intrebari))

    # ── Fără cheie API → generator local ──
    if not api_key:
        intrebari_generate = _generate_questions_local(text, nr_intrebari)
        if not intrebari_generate:
            db.close()
            return json.dumps({'error': 'Textul din prezentare este prea scurt sau nu conține propoziții complete. Adaugă un PDF/PPT cu mai mult conținut.'}), 400, {'Content-Type': 'application/json'}
        db.execute('DELETE FROM intrebari WHERE tema_id = ?', (tema_id,))
        salvate = 0
        for q in intrebari_generate:
            db.execute(
                'INSERT INTO intrebari (tema_id, intrebare, raspuns_a, raspuns_b, raspuns_c, raspuns_d, raspuns_corect) VALUES (?, ?, ?, ?, ?, ?, ?)',
                (tema_id, q['intrebare'], q['raspuns_a'], q['raspuns_b'], q['raspuns_c'], q['raspuns_d'], q['raspuns_corect'])
            )
            salvate += 1
        db.commit()
        db.close()
        return json.dumps({'ok': True, 'salvate': salvate, 'mesaj': f'{salvate} întrebări noi generate și salvate (cele vechi au fost înlocuite)!'}), 200, {'Content-Type': 'application/json'}

    prompt = f"""Ești un expert în educație medicală. Pe baza materialului de instruire de mai jos, generează exact {nr_intrebari} întrebări de verificare a cunoștințelor, în limba română.

MATERIAL:
{text[:6000]}

Generează exact {nr_intrebari} întrebări. Fiecare întrebare trebuie să aibă 4 variante de răspuns (a, b, c, d) și cel puțin un răspuns corect.

Răspunde EXCLUSIV cu un JSON valid, fără alt text înainte sau după. Formatul exact:
{{
  "intrebari": [
    {{
      "intrebare": "Textul întrebării?",
      "raspuns_a": "Prima variantă",
      "raspuns_b": "A doua variantă",
      "raspuns_c": "A treia variantă",
      "raspuns_d": "A patra variantă",
      "raspuns_corect": "a"
    }}
  ]
}}

Regulă: "raspuns_corect" poate fi o literă singură ("a", "b", "c" sau "d") sau mai multe separate prin virgulă ("a,c") dacă sunt mai multe răspunsuri corecte. Asigură-te că întrebările testează cunoștințe concrete din material."""

    try:
        if api_key.startswith('sk-'):
            from openai import OpenAI as _OpenAI
            client = _OpenAI(api_key=api_key)
            resp = client.chat.completions.create(
                model='gpt-4o-mini',
                messages=[{'role': 'user', 'content': prompt}],
                max_tokens=4096,
                temperature=0.7
            )
            raw = resp.choices[0].message.content.strip()
        else:
            import google.generativeai as genai
            genai.configure(api_key=api_key)
            modele = ['gemini-2.0-flash-lite', 'gemini-1.5-flash', 'gemini-2.0-flash']
            response = None
            last_err = None
            for model_name in modele:
                try:
                    model = genai.GenerativeModel(model_name)
                    response = model.generate_content(prompt)
                    break
                except Exception as e:
                    last_err = e
                    continue
            if response is None:
                raise Exception(str(last_err))
            raw = response.text.strip()
        if raw.startswith('```'):
            raw = raw.split('```')[1]
            if raw.startswith('json'):
                raw = raw[4:]
        data = json.loads(raw)
        intrebari_generate = data.get('intrebari', [])
    except json.JSONDecodeError as e:
        db.close()
        return json.dumps({'error': f'Răspuns invalid de la AI (JSON malformat): {str(e)}'}), 500, {'Content-Type': 'application/json'}
    except Exception as e:
        db.close()
        return json.dumps({'error': f'Eroare la apelul API: {str(e)}'}), 500, {'Content-Type': 'application/json'}

    db.execute('DELETE FROM intrebari WHERE tema_id = ?', (tema_id,))
    salvate = 0
    for q in intrebari_generate:
        intr = str(q.get('intrebare', '')).strip()
        a = str(q.get('raspuns_a', '')).strip()
        b = str(q.get('raspuns_b', '')).strip()
        c = str(q.get('raspuns_c', '')).strip()
        d = str(q.get('raspuns_d', '')).strip()
        corect = str(q.get('raspuns_corect', '')).strip().lower()
        if all([intr, a, b, c, d, corect]):
            db.execute(
                'INSERT INTO intrebari (tema_id, intrebare, raspuns_a, raspuns_b, raspuns_c, raspuns_d, raspuns_corect) VALUES (?, ?, ?, ?, ?, ?, ?)',
                (tema_id, intr, a, b, c, d, corect)
            )
            salvate += 1
    db.commit()
    db.close()
    return json.dumps({'ok': True, 'salvate': salvate, 'mesaj': f'{salvate} întrebări generate și salvate în banca de întrebări!'}), 200, {'Content-Type': 'application/json'}


@app.route('/admin/intrebare/<int:intrebare_id>/delete', methods=['POST'])
@admin_required
def admin_delete_intrebare(intrebare_id):
    db = get_db()
    intr = db.execute('SELECT tema_id FROM intrebari WHERE id = ?', (intrebare_id,)).fetchone()
    tema_id = intr['tema_id'] if intr else None
    db.execute('DELETE FROM intrebari WHERE id = ?', (intrebare_id,))
    db.commit()
    db.close()
    flash('Întrebarea a fost ștearsă.', 'info')
    return redirect(url_for('admin_quiz', tema_id=tema_id) if tema_id else url_for('admin_dashboard'))


@app.route('/admin/tema/<int:tema_id>/quiz', methods=['GET', 'POST'])
@admin_required
def admin_quiz(tema_id):
    db = get_db()
    tema = db.execute('SELECT * FROM teme WHERE id = ?', (tema_id,)).fetchone()
    if not tema:
        db.close()
        return redirect(url_for('admin_dashboard'))
    if request.method == 'POST':
        # Adaugă o singură întrebare nouă în bancă
        intr = request.form.get('intrebare', '').strip()
        a = request.form.get('a', '').strip()
        b = request.form.get('b', '').strip()
        c = request.form.get('c', '').strip()
        d = request.form.get('d', '').strip()
        corecte_list = sorted(request.form.getlist('corect'))
        corect = ','.join(corecte_list)
        if all([intr, a, b, c, d, corect]):
            db.execute(
                'INSERT INTO intrebari (tema_id, intrebare, raspuns_a, raspuns_b, raspuns_c, raspuns_d, raspuns_corect) VALUES (?, ?, ?, ?, ?, ?, ?)',
                (tema_id, intr, a, b, c, d, corect)
            )
            db.commit()
            flash('Întrebare adăugată în bancă!', 'success')
        else:
            flash('Completează toate câmpurile și selectează cel puțin un răspuns corect.', 'warning')
        db.close()
        return redirect(url_for('admin_quiz', tema_id=tema_id))
    intrebari = db.execute('SELECT * FROM intrebari WHERE tema_id = ?', (tema_id,)).fetchall()
    db.close()
    return render_template('admin/quiz.html', tema=tema, intrebari=intrebari, luni=LUNI_RO)


# ─────────────── ADMIN — RAPOARTE ───────────────

@app.route('/admin/rapoarte')
@admin_required
def admin_rapoarte():
    db = get_db()
    tema_id = request.args.get('tema_id', type=int)
    sectie = request.args.get('sectie', '').strip()
    query = 'SELECT s.*, t.titlu, t.luna, t.an FROM sesiuni s JOIN teme t ON t.id = s.tema_id WHERE s.completat = 1'
    params = []
    if tema_id:
        query += ' AND s.tema_id = ?'
        params.append(tema_id)
    if sectie:
        query += ' AND s.sectie LIKE ?'
        params.append(f'%{sectie}%')
    query += ' ORDER BY s.data DESC'
    sesiuni = db.execute(query, params).fetchall()
    teme = db.execute('SELECT id, titlu, luna, an FROM teme ORDER BY an DESC, luna DESC').fetchall()
    sectii = db.execute('SELECT DISTINCT sectie FROM sesiuni ORDER BY sectie').fetchall()
    db.close()
    return render_template('admin/rapoarte.html', sesiuni=sesiuni, teme=teme,
                           sectii=sectii, luni=LUNI_RO,
                           tema_id_filtru=tema_id, sectie_filtru=sectie)


@app.route('/admin/pv_sectie')
@admin_required
def admin_pv_sectie():
    tema_id = request.args.get('tema_id', type=int)
    sectie = request.args.get('sectie', '').strip()
    if not tema_id or not sectie:
        flash('Selectează o temă și o secție!', 'warning')
        return redirect(url_for('admin_rapoarte'))
    db = get_db()
    tema = db.execute('SELECT * FROM teme WHERE id = ?', (tema_id,)).fetchone()
    if not tema:
        db.close()
        flash('Tema nu a fost găsită!', 'danger')
        return redirect(url_for('admin_rapoarte'))
    # Cel mai bun rezultat per utilizator pentru această secție și temă
    participanti = db.execute('''
        SELECT s.nume, s.functie, s.sectie, s.tip_personal,
               MAX(s.scor) as scor_max,
               COUNT(s.id) as nr_tentative,
               MAX(s.tentativa) as ultima_tentativa,
               MAX(s.data) as ultima_data
        FROM sesiuni s
        WHERE s.tema_id = ? AND s.sectie = ? AND s.completat = 1
        GROUP BY COALESCE(s.user_id, 0), s.nume, s.functie
        ORDER BY s.sectie, s.nume
    ''', (tema_id, sectie)).fetchall()
    db.close()
    try:
        from datetime import datetime as dt
        data_azi = dt.now().strftime('%d.%m.%Y')
    except Exception:
        data_azi = ''
    nr_pv = f"{tema_id:03d}{abs(hash(sectie)) % 1000:03d}"
    return render_template('admin/pv_sectie.html',
                           tema=tema, sectie=sectie,
                           participanti=participanti,
                           luni=LUNI_RO, data_azi=data_azi,
                           nr_pv=nr_pv)


@app.route('/admin/rapoarte/export')
@admin_required
def admin_export_csv():
    db = get_db()
    sesiuni = db.execute('''
        SELECT s.data, s.nume, s.functie, s.sectie, s.tip_personal,
               t.titlu, t.luna, t.an, s.scor,
               CASE WHEN s.scor >= 3 THEN 'ADMIS' ELSE 'RESPINS' END as calificativ
        FROM sesiuni s JOIN teme t ON t.id = s.tema_id
        WHERE s.completat = 1 ORDER BY s.data DESC
    ''').fetchall()
    db.close()
    output = io.StringIO()
    writer = csv.writer(output, delimiter=';')
    writer.writerow(['Data', 'Nume', 'Funcție', 'Secție', 'Tip Personal',
                     'Temă', 'Luna', 'An', 'Scor (din 5)', 'Calificativ'])
    for s in sesiuni:
        writer.writerow([
            str(s['data'])[:10], s['nume'], s['functie'], s['sectie'], s['tip_personal'],
            s['titlu'], LUNI_RO.get(s['luna'], str(s['luna'])), s['an'],
            s['scor'], s['calificativ']
        ])
    output.seek(0)
    return Response(
        '\ufeff' + output.getvalue(),
        mimetype='text/csv; charset=utf-8',
        headers={'Content-Disposition': 'attachment; filename=raport_educatie_continua.csv'}
    )


# ─────────────── PORNIRE ───────────────

if __name__ == '__main__':
    init_db()
    for folder in ['pptx', 'videos', 'slides']:
        os.makedirs(os.path.join(app.config['UPLOAD_FOLDER'], folder), exist_ok=True)

    # Creează contul admin demo dacă nu există niciun utilizator
    db = get_db()
    if not db.execute('SELECT id FROM users LIMIT 1').fetchone():
        db.execute(
            'INSERT INTO users (username, password_hash, nume, functie, sectie, tip_personal) VALUES (?,?,?,?,?,?)',
            ('demo', generate_password_hash('demo1234', method='pbkdf2:sha256'),
             'Utilizator Demo', 'Asistent Medical', 'Cardiologie', 'medical')
        )
        db.commit()
        print("\n  ⚠  Cont demo creat: username=demo  parola=demo1234")
    db.close()

    port = int(os.environ.get('PORT', 5001))
    print("=" * 62)
    print("  SPITAL MUNICIPAL DR. GHEORGHE MARINESCU")
    print("  Platforma Educatie Continua")
    print("=" * 62)
    print(f"\n  Personal:  http://localhost:{port}")
    print(f"  Admin:     http://localhost:{port}/admin/login")
    print(f"  Parola admin: {ADMIN_PASSWORD}")
    print("\n  Apasa CTRL+C pentru a opri serverul\n")
    app.run(debug=False, host='0.0.0.0', port=port)
