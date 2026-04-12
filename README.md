# Platforma Educație Medicală Continuă
### Spital Municipal Dr. Gheorghe Marinescu — Târnăveni

Aplicație web internă pentru gestionarea și urmărirea programului de educație medicală continuă a personalului spitalicesc.

---

## Funcționalități

- **Autentificare** pe cont personal (utilizator) sau administrator
- **Teme lunare și trimestriale** cu prezentări PPT/PDF și suport video
- **Quiz automat** — 5 întrebări selectate aleator din banca de întrebări; 3 tentative per temă
- **Generare automată întrebări** din fișierul PPT/PDF (fără API extern)
- **Procese verbale** individuale și colective per secție
- **Rapoarte și export CSV**
- **Design responsive** — funcționează pe desktop și mobil
- **Teme trimestriale** cu selector trimestru (Trim. I–IV) pe aceeași temă

---

## Cerințe sistem

- Python 3.10+
- pip

---

## Instalare

```bash
# 1. Clonează repo-ul
git clone https://github.com/UTILIZATOR/educatie_continua.git
cd educatie_continua

# 2. Creează mediu virtual
python3 -m venv venv
source venv/bin/activate          # macOS / Linux
# venv\Scripts\activate           # Windows

# 3. Instalează dependențele
pip install -r requirements.txt

# 4. Configurează variabilele de mediu
cp .env.example .env
# Editează .env și setează SECRET_KEY și ADMIN_PASSWORD

# 5. Creează directoarele pentru fișiere uploadate
mkdir -p uploads/pptx uploads/pdf uploads/videos uploads/slides

# 6. Pornește aplicația
python app.py
```

Aplicația va fi disponibilă la `http://localhost:5001`

---

## Configurare `.env`

```env
SECRET_KEY=un_sir_lung_si_aleator_minim_32_caractere
ADMIN_PASSWORD=ParolaAdminPuternica!
PORT=5001
```

---

## Structură proiect

```
educatie_continua/
├── app.py                      # Aplicația Flask principală
├── requirements.txt
├── .env.example
├── static/
│   ├── css/style.css           # Design modern, responsive
│   └── js/app.js
├── templates/
│   ├── base.html               # Layout de bază cu navbar + mobile nav
│   ├── login.html
│   ├── teme_lista.html         # Lista teme (lunare + trimestriale)
│   ├── tema_view.html          # Viewer prezentare + evaluare
│   ├── quiz.html               # Evaluare quiz
│   ├── rezultat.html
│   ├── proces_verbal.html      # PV individual
│   └── admin/
│       ├── dashboard.html
│       ├── users.html
│       ├── quiz.html           # Gestiune bancă întrebări
│       ├── rapoarte.html
│       └── pv_sectie.html      # PV colectiv per secție
└── uploads/                    # Fișiere uploadate (excluse din git)
    ├── pptx/
    ├── pdf/
    ├── videos/
    └── slides/                 # PNG-uri generate din PPT
```

---

## Utilizare

### Administrator
- URL: `/admin/login`
- Parola: configurată în `.env` → `ADMIN_PASSWORD`
- Poate adăuga/edita teme, gestiona conturi, genera quiz-uri, vizualiza rapoarte și procese verbale

### Personal medical/nemedical
- Înregistrare la `/inregistrare` (contul este activat implicit)
- Parcurge prezentarea → susține evaluarea (max. 3 tentative)
- Notă minimă de promovare: **3/5 răspunsuri corecte**

---

## Baza de date

SQLite — fișierul `educatie.db` se creează automat la prima pornire.  
**Nu se include în git** (conține date personale ale angajaților).

---

## Deployment

Pentru producție se recomandă `gunicorn`:

```bash
gunicorn -w 4 -b 0.0.0.0:5001 app:app
```

---

*Întocmit: Director Îngrijiri Medicale — Spital Municipal Dr. Gheorghe Marinescu, Târnăveni*
