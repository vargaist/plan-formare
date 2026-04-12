#!/bin/bash
# ────────────────────────────────────────────────
#  Spital Municipal Dr. Gheorghe Marinescu
#  Platforma Educatie Continua — Script Pornire
# ────────────────────────────────────────────────

cd "$(dirname "$0")"

# Verifică Python
if ! command -v python3 &>/dev/null; then
    echo "EROARE: Python3 nu este instalat!"
    exit 1
fi

# Creează mediu virtual dacă nu există
if [ ! -d "venv" ]; then
    echo "→ Creare mediu virtual Python..."
    python3 -m venv venv
fi

# Activează mediul virtual
source venv/bin/activate

# Instalează dependențele
echo "→ Verificare / instalare pachete necesare..."
pip install -q -r requirements.txt

# Pornește aplicația
echo ""
echo "════════════════════════════════════════════════════"
echo "  SPITAL MUNICIPAL DR. GHEORGHE MARINESCU"
echo "  Platforma Educatie Continua"
echo "════════════════════════════════════════════════════"
echo ""
echo "  Personal:  http://localhost:5001"
echo "  Admin:     http://localhost:5001/admin/login"
echo "  Parola admin: Marinescu2024"
echo ""
echo "  Pe retea locala: http://$(hostname -I | awk '{print $1}'):5001"
echo ""
echo "  Apasă CTRL+C pentru a opri serverul"
echo "════════════════════════════════════════════════════"
echo ""

python3 app.py
