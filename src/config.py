# Загрузка реквизитов самозанятой из .env
# Файл .env не коммитится в git — там только твои данные

import os
from pathlib import Path
from dotenv import load_dotenv

# Папка проекта (корень, где лежат .env и main.py)
BASE_DIR = Path(__file__).resolve().parent.parent
load_dotenv(BASE_DIR / ".env")

# Реквизиты исполнителя (ты — самозанятая)
# Если .env нет — подставятся демо-значения, чтобы скрипты не падали
FULL_NAME = os.getenv("FULL_NAME", "Иванова Любовь Ивановна")
INN = os.getenv("INN", "123456789012")  # ИНН самозанятого
ADDRESS = os.getenv("ADDRESS", "г. Минск, ул. Примерная, д. 1")
# Для договора: "действующая на основании ... самозанятого"
BASIS = os.getenv("BASIS", "законодательства о самозанятости")
# Банк: счёт, банк, код и т.д. (в .env можно писать через \n для переносов)
BANK_DATA = os.getenv("BANK_DATA", "").replace("\\n", "\n").strip()

# Папка, куда сохранять сгенерированные договоры и акты
OUTPUT_DIR = BASE_DIR / "output"
# Папка с шаблонами .docx (образцы договора и акта)
TEMPLATES_DIR = BASE_DIR / "templates"
