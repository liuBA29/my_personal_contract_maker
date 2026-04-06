# Генерация договора подряда и акта выполненных работ для самозанятой (исполнитель).
# Текст и оформление задаются только здесь (python-docx), без Word-шаблонов.

from pathlib import Path

from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from num2words import num2words

from src.config import (
    FULL_NAME,
    INN,
    ADDRESS,
    BASIS,
    BANK_DATA,
    OUTPUT_DIR,
)


def _style_doc(doc):
    """Общие стиль и поля для документов."""
    style = doc.styles["Normal"]
    style.font.name = "Courier New"
    style.font.size = Pt(10)
    for section in doc.sections:
        section.left_margin = Inches(0.7)
        section.right_margin = Inches(0.5)


def _customer_requisites(customer):
    parts = [customer.get("address", "")]
    if customer.get("unp"):
        parts.append(f"УНП: {customer['unp']}")
    if customer.get("okpo"):
        parts.append(f"ОКПО: {customer['okpo']}")
    if customer.get("iban"):
        parts.append(f"IBAN: {customer['iban']}")
    return "\n".join(p for p in parts if p).strip()


def _executor_requisites():
    return f"ИНН: {INN}\n{ADDRESS}\n{BANK_DATA}".strip() if BANK_DATA else f"ИНН: {INN}\n{ADDRESS}"


def _ru_genitive_for_days(n: int) -> str:
    """Родительный падеж числительного для контекста «N рабочих дней» (как 7(семи), 10(десяти))."""
    n = max(1, min(int(n), 365))
    if n <= 10:
        return (
            "одного",
            "двух",
            "трёх",
            "четырёх",
            "пяти",
            "шести",
            "семи",
            "восьми",
            "девяти",
            "десяти",
        )[n - 1]
    if n < 20:
        return (
            "одиннадцати",
            "двенадцати",
            "тринадцати",
            "четырнадцати",
            "пятнадцати",
            "шестнадцати",
            "семнадцати",
            "восемнадцати",
            "девятнадцати",
        )[n - 11]
    tens = (n // 10) * 10
    u = n % 10
    if n >= 100:
        return num2words(n, lang="ru", to="cardinal")
    tens_word = {
        20: "двадцати",
        30: "тридцати",
        40: "сорока",
        50: "пятидесяти",
        60: "шестидесяти",
        70: "семидесяти",
        80: "восьмидесяти",
        90: "девяноста",
    }.get(tens)
    if tens_word is None:
        return num2words(n, lang="ru", to="cardinal")
    if u == 0:
        return tens_word
    return f"{tens_word} {_ru_genitive_for_days(u)}"


def _work_days_duration_phrase(work_days: int) -> str:
    """Фрагмент «в течение … рабочих дней/дня» для п. 4."""
    n = max(1, min(int(work_days), 365))
    if n == 1:
        return "в течение одного рабочего дня"
    gw = _ru_genitive_for_days(n)
    if n % 100 in (11, 12, 13, 14):
        tail = "рабочих дней"
    elif n % 10 == 1:
        tail = "рабочего дня"
    elif n % 10 in (2, 3, 4):
        tail = "рабочих дня"
    else:
        tail = "рабочих дней"
    return f"в течение {n} ({gw}) {tail}"


def _paragraph_4_completion(work_days: int, is_prepay: bool, payment_percent: int = 100) -> str:
    """Полный текст пункта 4 договора."""
    dur = _work_days_duration_phrase(work_days)
    if is_prepay:
        pct = int(payment_percent) if payment_percent else 100
        body = (
            f"{dur} с момента поступления {pct}% предоплаты на счёт Исполнителя. "
            "Сроки могут быть продлены по согласованию сторон."
        )
    else:
        body = (
            f"{dur} с момента подписания настоящего договора. "
            "Окончание работ и их приёмка оформляются подписанием акта сдачи-приемки выполненных работ либо направлением "
            "Заказчиком мотивированного отказа от приемки работ в порядке и сроки, установленные настоящим договором. "
            "Сроки могут быть продлены по согласованию сторон."
        )
    return f"4. Окончание работ: {body}"


def _add_requisites_and_signatures(doc, customer, executor_short_name, customer_short_name):
    """Реквизиты сторон и подписи (общее для договора и акта)."""
    p = doc.add_paragraph("Реквизиты сторон:", style="Normal")
    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    p.runs[0].font.bold = True
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)

    table = doc.add_table(rows=1, cols=2)
    table.columns[0].width = Pt(200)
    table.columns[1].width = Pt(200)
    row_cells = table.rows[0].cells

    # Исполнитель (самозанятая)
    p_ex = row_cells[0].paragraphs[0]
    r1 = p_ex.add_run(f"{FULL_NAME}\n")
    r1.font.size = Pt(9)
    r1.bold = True
    r2 = p_ex.add_run(f"ИНН: {INN}\n{ADDRESS}\n{BANK_DATA}".strip())
    r2.font.size = Pt(9)

    # Заказчик
    p_cl = row_cells[1].paragraphs[0]
    r1 = p_cl.add_run(f"{customer.get('table_name', customer.get('org_name', ''))}\n")
    r1.font.size = Pt(9)
    r1.bold = True
    details = customer.get("address", "")
    if customer.get("unp"):
        details += f"\nУНП: {customer['unp']}"
    if customer.get("okpo"):
        details += f", ОКПО: {customer['okpo']}"
    if customer.get("iban"):
        details += f"\nIBAN: {customer['iban']}"
    r2 = p_cl.add_run(details.strip())
    r2.font.size = Pt(9)

    table.columns[0].width = Pt(150)
    table.columns[1].width = Pt(350)

    # Подписи
    sig = doc.add_table(rows=1, cols=2)
    sig.columns[0].width = Pt(150)
    sig.columns[1].width = Pt(450)
    sig.cell(0, 0).text = f"Исполнитель_________({executor_short_name})"
    sig.cell(0, 0).paragraphs[0].runs[0].font.size = Pt(9)
    sig.cell(0, 1).text = f"Заказчик_________({customer_short_name})"
    sig.cell(0, 1).paragraphs[0].runs[0].font.size = Pt(9)


def generate_contract(
    customer,
    work_list,
    contract_number,
    doc_date,
    total_cost,
    payment_percent=100,
    is_prepay=True,
    work_days=7,
    save_dir=None,
):
    """Генерирует договор подряда (docx) — типовой текст в коде.
    work_days — число рабочих дней для п. 4 (окончание работ); текст формулируется автоматически."""
    return _generate_contract_builtin(
        customer,
        work_list,
        contract_number,
        doc_date,
        total_cost,
        payment_percent,
        is_prepay,
        work_days,
        save_dir,
    )


def _generate_contract_builtin(
    customer,
    work_list,
    contract_number,
    doc_date,
    total_cost,
    payment_percent=100,
    is_prepay=True,
    work_days=7,
    save_dir=None,
):
    """Договор подряда — встроенный текст (типовой)."""
    doc = Document()
    _style_doc(doc)

    p = doc.add_paragraph(f"ДОГОВОР № {contract_number}", style="Normal")
    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    p.runs[0].font.size = Pt(11)
    p.runs[0].font.bold = True

    # Шапка: город и дата (не путать с отдельным пунктом договора про место выполнения работ)
    tbl = doc.add_table(rows=1, cols=2)
    tbl.cell(0, 0).text = "г. Минск"
    tbl.cell(0, 0).paragraphs[0].runs[0].font.size = Pt(10)
    tbl.cell(0, 1).text = doc_date
    tbl.cell(0, 1).paragraphs[0].paragraph_format.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    tbl.cell(0, 1).paragraphs[0].runs[0].font.size = Pt(10)

    # Преамбула: Заказчик (организация) + Исполнитель (самозанятая)
    org = customer.get("org_name", "")
    rep_pos = customer.get("rep_position", "")
    rep_name = customer.get("rep_name", "")
    cust_basis = customer.get("basis", "")
    p = doc.add_paragraph()
    p.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
    p.add_run(
        f"1. {org}, в лице {rep_pos} {rep_name}, действующего на основании {cust_basis}, "
        f"именуемое в дальнейшем ЗАКАЗЧИК, с одной стороны, и {FULL_NAME}, "
        f"действующая на основании {BASIS}, именуемая в дальнейшем ИСПОЛНИТЕЛЬ, "
        f"с другой стороны, заключили настоящий договор о нижеследующем:"
    ).font.size = Pt(10)
    p.paragraph_format.space_after = Pt(0)

    # п.1 Работы
    doc.add_paragraph(
        "1. ЗАКАЗЧИК поручает, а ИСПОЛНИТЕЛЬ принимает на себя выполнение следующих работ:",
        style="Normal",
    ).paragraph_format.space_after = Pt(0)
    for idx, work in enumerate(work_list, 1):
        doc.add_paragraph(f"1.{idx}. {work}.", style="Normal").paragraph_format.space_after = Pt(0)

    # п.2 Стоимость
    rubles = int(total_cost)
    sum_words = num2words(rubles, lang="ru", to="cardinal")
    doc.add_paragraph(
        f"2. Стоимость работ, согласно Приложению 1 к настоящему договору, составляет {total_cost:.2f} "
        f"({sum_words.capitalize()} белорусских рублей 00 коп.). Без НДС.",
        style="Normal",
    ).paragraph_format.space_after = Pt(0)

    # п.3 Оплата
    if is_prepay and payment_percent == 100:
        pay_text = (
            "3. Условия оплаты: Заказчик производит 100% предоплату работ в течение 5(пяти) рабочих дней "
            "с момента подписания сторонами настоящего договора."
        )
    elif is_prepay and payment_percent:
        pay_text = (
            f"3. Условия оплаты: Заказчик производит {payment_percent}% предоплату в течение 5(пяти) рабочих дней "
            "с момента подписания договора. Оставшаяся часть — в течение 5(пяти) банковских дней после подписания "
            "Акта сдачи-приемки работ (Приложение 2)."
        )
    else:
        pay_text = (
            "3. Условия оплаты: Заказчик производит оплату в течение 5(пяти) банковских дней после подписания "
            "сторонами Акта сдачи-приемки работ (Приложение 2)."
        )
    doc.add_paragraph(pay_text, style="Normal").paragraph_format.space_after = Pt(0)

    try:
        wd = int(work_days)
    except (TypeError, ValueError):
        wd = 7
    wd = max(1, min(wd, 365))
    term_text = _paragraph_4_completion(wd, is_prepay, payment_percent)
    doc.add_paragraph(term_text, style="Normal").paragraph_format.space_after = Pt(0)

    doc.add_paragraph(
        "5. Заказчик в день получения акта сдачи-приемки работ обязан вернуть Исполнителю подписанный акт "
        "или мотивированный отказ от приемки.",
        style="Normal",
    ).paragraph_format.space_after = Pt(0)

    doc.add_paragraph(
        "6. По всем остальным вопросам стороны руководствуются действующим законодательством Республики Беларусь.",
        style="Normal",
    ).paragraph_format.space_after = Pt(0)

    _add_requisites_and_signatures(
        doc,
        customer,
        executor_short_name=FULL_NAME,
        customer_short_name=customer.get("short_name", customer.get("rep_name", "")),
    )

    # Приложение 1 — протокол согласования цены
    doc.add_paragraph()
    p = doc.add_paragraph(f"Приложение 1 к ДОГОВОРУ № {contract_number} от {doc_date}", style="Normal")
    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    p.runs[0].font.bold = True
    p.runs[0].font.size = Pt(11)
    doc.add_paragraph("Протокол согласования договорной цены", style="Normal").alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    table.columns[0].width = Pt(50)
    table.columns[1].width = Pt(350)
    table.columns[2].width = Pt(100)
    hdr = table.rows[0].cells
    hdr[0].text, hdr[1].text, hdr[2].text = "№", "Наименование работ", "Стоимость, руб."
    for c in hdr:
        c.paragraphs[0].runs[0].font.bold = True
        c.paragraphs[0].runs[0].font.size = Pt(10)
        c.paragraphs[0].paragraph_format.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    num_works = len(work_list)
    price_per = total_cost / num_works if num_works else 0
    for idx, work in enumerate(work_list, 1):
        row = table.add_row().cells
        row[0].text = str(idx)
        row[1].text = work
        row[2].text = f"{price_per:.2f}"
        row[2].paragraphs[0].paragraph_format.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    row = table.add_row().cells
    row[0].text = "Итого:"
    row[1].merge(row[2])
    row[1].text = f"{total_cost:.2f}"
    row[1].paragraphs[0].paragraph_format.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    for r in row[1].paragraphs[0].runs:
        r.font.bold = True
        r.font.size = Pt(10)

    p2 = doc.add_paragraph(style="Normal")
    p2.add_run("Итого стоимость работ: ").font.bold = True
    p2.add_run(f"{sum_words.capitalize()} белорусских рублей 00 копеек.\n").font.size = Pt(10)
    p2.add_run("Без НДС.").font.size = Pt(10)

    sig2 = doc.add_table(rows=1, cols=2)
    sig2.cell(0, 0).text = f"Исполнитель_________({FULL_NAME})"
    sig2.cell(0, 0).paragraphs[0].runs[0].font.size = Pt(9)
    sig2.cell(0, 1).text = f"Заказчик_________({customer.get('short_name', '')})"
    sig2.cell(0, 1).paragraphs[0].runs[0].font.size = Pt(9)

    # Сохранение
    save_dir = Path(save_dir or OUTPUT_DIR)
    save_dir.mkdir(parents=True, exist_ok=True)
    file_path = save_dir / f"contract_{contract_number}.docx"
    doc.save(file_path)
    return str(file_path)


def generate_act(
    customer,
    work_list,
    contract_number,
    doc_date,
    act_date,
    total_cost,
    save_dir=None,
):
    """Генерирует акт сдачи-приемки работ (docx) — типовой текст в коде."""
    return _generate_act_builtin(
        customer, work_list, contract_number, doc_date, act_date, total_cost, save_dir,
    )


def _generate_act_builtin(
    customer,
    work_list,
    contract_number,
    doc_date,
    act_date,
    total_cost,
    save_dir=None,
):
    """Акт сдачи-приемки — встроенный текст (типовой)."""
    doc = Document()
    _style_doc(doc)

    p = doc.add_paragraph(
        f"Приложение 2 к ДОГОВОРУ № {contract_number}  (от {doc_date} года)",
        style="Normal",
    )
    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    p.runs[0].font.size = Pt(12)
    p.paragraph_format.space_after = Pt(0)

    p = doc.add_paragraph("Акт сдачи-приемки работ", style="Normal")
    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    p.runs[0].font.size = Pt(12)
    p.runs[0].font.bold = True

    tbl = doc.add_table(rows=1, cols=2)
    tbl.cell(0, 0).text = "г. Минск"
    tbl.cell(0, 0).paragraphs[0].runs[0].font.size = Pt(11)
    tbl.cell(0, 1).text = act_date
    tbl.cell(0, 1).paragraphs[0].paragraph_format.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    tbl.cell(0, 1).paragraphs[0].runs[0].font.size = Pt(11)

    org = customer.get("org_name", "")
    rep_pos = customer.get("rep_position", "")
    rep_name = customer.get("rep_name", "")
    cust_basis = customer.get("basis", "")

    p = doc.add_paragraph()
    p.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
    p.add_run(
        f"1. {org}, в лице {rep_pos} {rep_name}, действующего на основании {cust_basis}, именуемое в дальнейшем ЗАКАЗЧИК, "
        f"с одной стороны, и {FULL_NAME}, действующая на основании {BASIS}, именуемая в дальнейшем ИСПОЛНИТЕЛЬ, "
        f"с другой стороны, составили настоящий Акт о том, что выполненные Исполнителем работы:"
    ).font.size = Pt(11)
    p.paragraph_format.space_after = Pt(0)

    doc.add_paragraph("Работы:", style="Normal").paragraph_format.space_after = Pt(0)
    for idx, work in enumerate(work_list, 1):
        doc.add_paragraph(f"1.{idx}. {work}.", style="Normal").paragraph_format.space_after = Pt(0)
    doc.add_paragraph(
        f"удовлетворяют условиям Договора № {contract_number} от {doc_date} г.",
        style="Normal",
    ).paragraph_format.space_after = Pt(0)

    rubles = int(total_cost)
    sum_words = num2words(rubles, lang="ru", to="cardinal")
    doc.add_paragraph(
        f"2. Договорная цена выполненных работ составляет {total_cost:.2f} "
        f"({sum_words.capitalize()} белорусских рублей 00 коп.). Без НДС.",
        style="Normal",
    ).paragraph_format.space_after = Pt(0)

    doc.add_paragraph(
        "3. Исполнитель выполнил обязательства в полном объёме.",
        style="Normal",
    ).paragraph_format.space_after = Pt(0)
    doc.add_paragraph(
        "4. Заказчик выполненные работы принял, претензий не имеет.",
        style="Normal",
    ).paragraph_format.space_after = Pt(0)
    doc.add_paragraph(
        "5. Настоящий Акт составлен в 2(двух) экземплярах, один у Исполнителя, второй — у Заказчика.",
        style="Normal",
    ).paragraph_format.space_after = Pt(0)

    _add_requisites_and_signatures(
        doc,
        customer,
        executor_short_name=FULL_NAME,
        customer_short_name=customer.get("short_name", customer.get("rep_name", "")),
    )

    save_dir = Path(save_dir or OUTPUT_DIR)
    save_dir.mkdir(parents=True, exist_ok=True)
    file_path = save_dir / f"act_{contract_number}.docx"
    doc.save(file_path)
    return str(file_path)
