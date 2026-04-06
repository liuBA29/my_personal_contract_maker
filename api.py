# HTTP API для n8n: генерация договора и акта по запросу от тула "Create Contract Tool"
# Запуск: из корня проекта →  uvicorn api:app --host 0.0.0.0 --port 8000
# Или: python run_api.py

from pathlib import Path
from typing import Any

from fastapi import FastAPI, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from src.config import OUTPUT_DIR, BASE_DIR
from src.document_generator import generate_contract, generate_act

app = FastAPI(title="Contract Generator API")

# Чтобы n8n (и браузер) могли дергать API с другого хоста
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# Статика до остальных маршрутов — так надёжнее отдаётся /static/... (в т.ч. в Docker)
app.mount(
    "/static",
    StaticFiles(directory=str(BASE_DIR / "static")),
    name="static",
)

# Шаблон заказчика по умолчанию
DEFAULT_CUSTOMER = {
    "org_name": "",
    "rep_position": "директора",
    "rep_name": "Иванов Иван Иванович",
    "basis": "Устава",
    "short_name": "И.И. Иванов",
    "table_name": "",
    "address": "г. Минск",
    "unp": "",
    "okpo": "",
    "iban": "",
}


def _work_list_to_list(work_list: Any) -> list[str]:
    if isinstance(work_list, list):
        return [str(w).strip() for w in work_list if w]
    s = (work_list or "").strip()
    if not s:
        return ["Услуги по договору"]
    return [w.strip() for w in s.replace(";", "\n").split("\n") if w.strip()]


def _norm_customer(raw: Any) -> dict[str, str]:
    if not raw or not isinstance(raw, dict):
        return DEFAULT_CUSTOMER.copy()
    c = DEFAULT_CUSTOMER.copy()
    for key in c:
        if key in raw and raw[key] is not None:
            c[key] = str(raw[key]).strip()
    if not c.get("table_name"):
        c["table_name"] = c.get("org_name") or "Заказчик"
    return c


@app.post("/api/generate")
async def api_generate(request: Request):
    """Принимает JSON от n8n Create Contract Tool. Тело может быть любым dict с полями contract_number, doc_date, location, total_cost, work_list, customer."""
    try:
        body = await request.json()
        if not isinstance(body, dict):
            raise HTTPException(status_code=400, detail="Body must be JSON object")
        contract_number = str(body.get("contract_number") or "1").strip()
        doc_date = str(body.get("doc_date") or "09.02.2026").strip()
        location = str(body.get("location") or "г. Минск").strip()
        total_cost = float(body.get("total_cost", 500))
        work_list = _work_list_to_list(body.get("work_list"))
        customer_dict = _norm_customer(body.get("customer"))
        act_date = doc_date

        path_contract = generate_contract(
            customer=customer_dict,
            work_list=work_list,
            contract_number=contract_number,
            doc_date=doc_date,
            location=location,
            total_cost=total_cost,
            payment_percent=100,
            is_prepay=True,
            save_dir=OUTPUT_DIR,
        )
        path_act = generate_act(
            customer=customer_dict,
            work_list=work_list,
            contract_number=contract_number,
            doc_date=doc_date,
            act_date=act_date,
            total_cost=total_cost,
            save_dir=OUTPUT_DIR,
        )

        contract_name = Path(path_contract).name
        act_name = Path(path_act).name
        return JSONResponse(
            status_code=200,
            content={
                "success": True,
                "message": f"Договор и акт созданы для {customer_dict.get('org_name') or 'заказчика'}.",
                "contract_path": path_contract,
                "act_path": path_act,
                "contract_file": contract_name,
                "act_file": act_name,
            },
        )
    except HTTPException:
        raise
    except Exception as e:
        return JSONResponse(
            status_code=500,
            content={"success": False, "error": str(e), "detail": str(e)},
        )


@app.get("/")
def index():
    """Веб-интерфейс: форма для создания договора и акта."""
    index_path = BASE_DIR / "static" / "index.html"
    if not index_path.exists():
        raise HTTPException(status_code=404, detail="static/index.html not found")
    return FileResponse(index_path, media_type="text/html")

@app.get("/files/{filename}")
def download_file(filename: str):
    """Скачать сгенерированный файл из output/ (только имя файла)."""
    if ".." in filename or "/" in filename or "\\" in filename:
        raise HTTPException(status_code=400, detail="Invalid filename")
    path = OUTPUT_DIR / filename
    if not path.is_file():
        raise HTTPException(status_code=404, detail="File not found")
    return FileResponse(path, filename=filename)

@app.get("/health")
def health():
    return {"status": "ok"}
