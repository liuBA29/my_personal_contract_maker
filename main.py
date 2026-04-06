# Генератор договоров и актов для самозанятой
# Запуск: из корня проекта →  python main.py

from src.config import OUTPUT_DIR
from src.document_generator import generate_contract, generate_act

# Пример данных заказчика (потом можно заменить на ввод или базу)
DEMO_CUSTOMER = {
    "org_name": 'ООО "Пример"',
    "rep_position": "директора",
    "rep_name": "Петрова Петра Петровича",
    "basis": "Устава",
    "short_name": "П.П. Петров",
    "table_name": 'ООО "Пример"',
    "address": "220000, г. Минск, ул. Примерная, д. 1",
    "unp": "123456789",
    "okpo": "12345678",
    "iban": "BY00 0000 0000 0000 0000 0000 0000",
}


def main():
    contract_number = "1"
    doc_date = "08.02.2025"
    act_date = "15.02.2025"
    location = "г. Минск, ул. Примерная, д. 1"
    work_list = [
        "Консультационные услуги",
        "Подготовка документов",
    ]
    total_cost = 500.00

    print("Генерация документов...")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    path_contract = generate_contract(
        customer=DEMO_CUSTOMER,
        work_list=work_list,
        contract_number=contract_number,
        doc_date=doc_date,
        location=location,
        total_cost=total_cost,
        payment_percent=100,
        is_prepay=True,
    )
    print(f"Договор сохранён: {path_contract}")

    path_act = generate_act(
        customer=DEMO_CUSTOMER,
        work_list=work_list,
        contract_number=contract_number,
        doc_date=doc_date,
        act_date=act_date,
        total_cost=total_cost,
    )
    print(f"Акт сохранён: {path_act}")

    print("\nГотово. Открой папку output/ и проверь файлы.")


if __name__ == "__main__":
    main()
