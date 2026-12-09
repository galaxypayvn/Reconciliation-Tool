#!/bin/bash
# Setup môi trường dev cho Reconciliation-Tool (macOS / Linux)
# Dùng: ./setup.sh
set -e
cd "$(dirname "$0")"

# 1. Tìm Python >= 3.11 (pandas 3.0.5 yêu cầu)
PY=""
for c in python3.13 python3.12 python3.11 python3; do
  if command -v "$c" >/dev/null 2>&1 && "$c" -c 'import sys; sys.exit(0 if sys.version_info >= (3,11) else 1)'; then
    PY="$c"; break
  fi
done
if [ -z "$PY" ]; then
  echo "❌ Cần Python >= 3.11. macOS: brew install python@3.12"
  exit 1
fi
echo "✅ Dùng $($PY --version)"

# 2. Virtualenv + package
[ -d .venv ] || "$PY" -m venv .venv
source .venv/bin/activate
python -m pip install -q --upgrade pip
python -m pip install -q -r requirements.txt
echo "✅ Đã cài requirements.txt"

# 3. Thư mục input (gitignore)
mkdir -p DAILY_RECON/UPC DAILY_RECON/WALLET DAILY_RECON/STATEMENT
echo "✅ Đã tạo DAILY_RECON/{UPC,WALLET,STATEMENT}"

# 4. Unit test
python -m unittest discover -s tests
echo
echo "🎉 Setup xong. Tiếp theo:"
echo "   source .venv/bin/activate"
echo "   # chép file đối soát vào DAILY_RECON/..."
echo "   python run_reconciliation.py"
