from fastapi import FastAPI, File, UploadFile, HTTPException, Form, BackgroundTasks
from fastapi.responses import FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
import pandas as pd
import numpy as np
import re
import os
import io
import tempfile
import smtplib
import time
from datetime import datetime
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
from typing import Optional, List
from pydantic import BaseModel, EmailStr
import uuid
import asyncio

# Импорты для работы с документами
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils.dataframe import dataframe_to_rows
    from openpyxl.utils import get_column_letter
    from docx import Document
    from docx.shared import Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    import mammoth
except ImportError:
    raise ImportError("Установите зависимости: pip install openpyxl python-docx mammoth")

app = FastAPI(
    title="Estimate Processing API",
    description="API для обработки сметных документов и массовой рассылки коммерческих запросов",
    version="1.0.0"
)

# Настройка CORS
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Глобальные переменные для хранения временных файлов
UPLOAD_DIR = "uploads"
OUTPUT_DIR = "outputs"

# Создаем директории если их нет
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)


# Pydantic модели
class ProcessingResult(BaseModel):
    project_name: str
    estimate_section: str
    filtered_rows_count: int
    output_files: List[str]


class EmailSettings(BaseModel):
    smtp_server: str = "mail.hosting.reg.ru"
    smtp_port: int = 465
    email: EmailStr = "info@embeddingbuild.ru"
    password: str = "Lyx9kf3qbRMKdWn"


class EmailCampaignRequest(BaseModel):
    subject: str = "Коммерческое предложение"
    email_settings: EmailSettings
    test_mode: bool = False


class EmailStatus(BaseModel):
    status: str
    total_sent: int = 0
    total_failed: int = 0
    total_skipped: int = 0
    message: str = ""


# Глобальный словарь для отслеживания статуса рассылок
email_campaigns = {}


def clean_header(s):
    """Очистка заголовка от переносов строк и дефисов переноса"""
    if not isinstance(s, str):
        return ''

    s = re.sub(r'-\s*\n\s*', '', s)
    s = re.sub(r'[\r\n]+', ' ', s)
    s = re.sub(r'\s+', ' ', s).strip()

    return s


def is_subheader(row):
    """Проверка является ли строка подзаголовком"""
    values = row.dropna().unique()
    return len(values) == 1


def find_col(columns, keywords):
    """Поиск колонки по ключевым словам"""
    for col in columns:
        for kw in keywords:
            if kw.lower() in col.lower():
                return col
    return None


def save_formatted_excel(df, filepath, project_name, estimate_section):
    """Сохраняет DataFrame в отформатированный Excel файл"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Отфильтрованные данные"

    # Стили
    header_font = Font(name='Arial', size=11, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    info_font = Font(name='Arial', size=10, bold=True)
    data_font = Font(name='Arial', size=10)
    data_alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)

    border_thin = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # Добавляем информацию о проекте
    ws['A1'] = "Наименование объекта:"
    ws['B1'] = project_name
    ws['A2'] = "Раздел сметы:"
    ws['B2'] = estimate_section

    for row in [1, 2]:
        ws[f'A{row}'].font = info_font
        ws[f'B{row}'].font = Font(name='Arial', size=10)

    start_row = 4

    # Добавляем заголовки
    for col_idx, header in enumerate(df.columns, 1):
        cell = ws.cell(row=start_row, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border_thin

    # Добавляем данные
    for row_idx, row in enumerate(dataframe_to_rows(df, index=False, header=False), start_row + 1):
        for col_idx, value in enumerate(row, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = data_font
            cell.alignment = data_alignment
            cell.border = border_thin

            if (row_idx - start_row) % 2 == 0:
                cell.fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')

    # Автоподбор ширины колонок
    for col_idx in range(1, len(df.columns) + 1):
        max_length = 0
        column_letter = get_column_letter(col_idx)

        header_length = len(str(df.columns[col_idx - 1]))
        max_length = max(max_length, header_length)

        for row_idx in range(start_row + 1, ws.max_row + 1):
            cell_value = ws.cell(row=row_idx, column=col_idx).value
            if cell_value is not None:
                cell_length = len(str(cell_value))
                max_length = max(max_length, cell_length)

        adjusted_width = min(max(max_length + 2, 12), 50)
        ws.column_dimensions[column_letter].width = adjusted_width

    ws.freeze_panes = f'A{start_row + 1}'
    ws.row_dimensions[start_row].height = 30

    wb.save(filepath)


def create_word_document(df_filtered, project_name, estimate_section):
    """Создает Word документ с коммерческим запросом"""
    doc = Document()

    # Заголовок
    title = doc.add_heading('ЗАПРОС КОММЕРЧЕСКОГО ПРЕДЛОЖЕНИЯ', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()

    # Основной текст письма
    company_name = "ООО \"СМР\""
    delivery_address = project_name
    project_docs_link = "https://cloud.smr-company.ru/projects/docs/"

    main_text = f"""Добрый день!

{company_name} просит Вас предоставить коммерческое предложение (счет). В рамках реализации проекта {project_name}. Цены интересуют оптовые с максимальной скидкой.

Просьба, стоимость доставки включить в стоимость материалов и оборудования. Прописать: Базис поставки: {delivery_address}.

Также коммерческое предложение должно содержать информацию о ставке НДС, номере и дате коммерческого предложения, сроке действия предложения, реквизиты Вашей организации, информацию об учете дополнительных услуг, таких как: шефмонтаж, шефналадка. Печать, подпись уполномоченного лица.

Проектная документация доступна по ссылке: {project_docs_link}.

Перечень необходимых материалов в приложенной таблице ниже.

При возникновении вопросов, просьба звонить по номеру телефона, указанному в подписи данного сообщения. Или писать на этот адрес почты, ответным письмом."""

    doc.add_paragraph(main_text)

    # Информация о проекте
    doc.add_paragraph()
    info_paragraph = doc.add_paragraph()
    info_paragraph.add_run("Информация о проекте:").bold = True

    project_info = doc.add_paragraph()
    project_info.add_run("• Наименование объекта: ").bold = True
    project_info.add_run(project_name)

    section_info = doc.add_paragraph()
    section_info.add_run("• Раздел сметы: ").bold = True
    section_info.add_run(estimate_section)

    # Добавляем таблицу с материалами если строк <= 10
    df_for_table = df_filtered.copy()
    if 'Обоснование' in df_for_table.columns:
        df_for_table = df_for_table.drop(columns=['Обоснование'])

    if len(df_for_table) <= 10:
        doc.add_paragraph()
        materials_header = doc.add_paragraph()
        materials_header.add_run("ПЕРЕЧЕНЬ НЕОБХОДИМЫХ МАТЕРИАЛОВ:").bold = True
        materials_header.alignment = WD_ALIGN_PARAGRAPH.CENTER

        table = doc.add_table(rows=1, cols=len(df_for_table.columns))
        table.style = 'Table Grid'
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        # Заголовки
        header_cells = table.rows[0].cells
        for i, column_name in enumerate(df_for_table.columns):
            header_cells[i].text = str(column_name)
            for paragraph in header_cells[i].paragraphs:
                for run in paragraph.runs:
                    run.bold = True
            header_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Данные
        for index, row in df_for_table.iterrows():
            row_cells = table.add_row().cells
            for i, value in enumerate(row):
                row_cells[i].text = str(value) if pd.notna(value) else ''

        # Ширина колонок
        for i, column in enumerate(table.columns):
            for cell in column.cells:
                cell.width = Inches(2.0)

        doc.add_paragraph()
        note_paragraph = doc.add_paragraph()
        note_paragraph.add_run(
            "Перечень необходимых материалов Вы можете также найти в прилагаемом файле.").italic = True
    else:
        doc.add_paragraph()
        note_paragraph = doc.add_paragraph()
        note_paragraph.add_run("Перечень необходимых материалов Вы можете найти в прилагаемом файле.").italic = True

    # Реквизиты компании
    doc.add_paragraph()
    doc.add_paragraph()

    requisites_header = doc.add_paragraph()
    requisites_header.add_run("Реквизиты компании:").bold = True

    company_details = """Общество с ограниченной ответственностью "СТРОЙМОНТАЖРЕКОНСТРУКЦИЯ"
ИНН: 7500009942
КПП: 750001001
Адрес: 672012, Чита, ул.Нагорная, д.43, пом.6, каб.3
Банк: Читинское РФ АО Россельхозбанк
Р/С: 40702810447000001638
К/С: 30101810400000000740
БИК: 047601740"""

    requisites_text = doc.add_paragraph(company_details)

    # Контактная информация
    doc.add_paragraph()
    contact_paragraph = doc.add_paragraph('Ольга, тел.: +7 (919) 901-45-47')

    return doc


def is_valid_email(email):
    """Проверка валидности email"""
    pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
    return re.match(pattern, email.strip()) is not None


def parse_emails(email_string):
    """Парсинг email адресов из строки"""
    if pd.isna(email_string) or email_string == '' or str(email_string).lower() == 'nan':
        return []

    emails = [email.strip() for email in str(email_string).split(';')]
    valid_emails = [email for email in emails if is_valid_email(email)]

    return valid_emails


def extract_html_from_word(file_path):
    """Извлечение HTML из Word документа"""
    try:
        with open(file_path, "rb") as docx_file:
            result = mammoth.convert_to_html(docx_file)
            html = result.value
        return html
    except Exception as e:
        print(f"Ошибка при извлечении HTML из Word: {str(e)}")
        return None


def replace_placeholders(template_text, company_data):
    """Замена плейсхолдеров в тексте шаблона"""
    if not template_text:
        return ""

    text = template_text
    replacements = {
        '{наименование_компании}': str(company_data.get('Наименование компании', '')),
        '{юридический_адрес}': str(company_data.get('Юридический адрес', '')),
        '{инн}': str(company_data.get('ИНН', '')),
        '{ссылка_на_сайт}': str(company_data.get('Ссылка на сайт', '')),
        '{контактный_телефон}': str(company_data.get('Контактный телефон', '')),
        '{электронная_почта}': str(company_data.get('Электронная почта', '')),
        '{город}': str(company_data.get('Город', '')),
        '{регион}': str(company_data.get('Регион', ''))
    }

    for placeholder, value in replacements.items():
        text = text.replace(placeholder, value if pd.notna(value) and value != 'nan' else "")

    return text


async def send_email_batch(smtp_config, from_email, to_emails, subject, body, attachment_path=None):
    """Отправка email с вложением"""
    try:
        msg = MIMEMultipart()
        msg['From'] = from_email
        msg['To'] = ', '.join(to_emails)
        msg['Subject'] = subject

        msg.attach(MIMEText(body, 'html', 'utf-8'))

        if attachment_path and os.path.exists(attachment_path):
            with open(attachment_path, 'rb') as attachment:
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(attachment.read())

            encoders.encode_base64(part)
            filename = os.path.basename(attachment_path)
            part.add_header('Content-Disposition', f'attachment; filename= {filename}')
            msg.attach(part)

        with smtplib.SMTP_SSL(smtp_config['server'], smtp_config['port']) as server:
            server.login(smtp_config['user'], smtp_config['password'])
            server.send_message(msg)

        return True, None

    except Exception as e:
        return False, str(e)


# API эндпоинты

@app.get("/")
async def root():
    return {"message": "Estimate Processing API", "version": "1.0.0"}


@app.post("/process-estimate", response_model=ProcessingResult)
async def process_estimate(file: UploadFile = File(...)):
    """Обработка сметного файла Excel и создание документов"""

    if not file.filename.endswith(('.xlsx', '.xls')):
        raise HTTPException(status_code=400, detail="Поддерживаются только Excel файлы (.xlsx, .xls)")

    # Сохраняем загруженный файл
    file_id = str(uuid.uuid4())
    input_path = os.path.join(UPLOAD_DIR, f"{file_id}_{file.filename}")

    try:
        contents = await file.read()
        with open(input_path, "wb") as f:
            f.write(contents)

        # Обрабатываем файл
        df_raw = pd.read_excel(input_path, header=None)

        # Извлекаем информацию о проекте
        project_name = df_raw.iloc[1].dropna().values[0].strip()
        estimate_section = df_raw.iloc[6].dropna().values[0].strip()

        # Обрабатываем заголовки
        header_row_1 = df_raw.iloc[9].fillna('')
        header_row_2 = df_raw.iloc[10].fillna('')

        header_row_1_clean = header_row_1.apply(clean_header)
        header_row_2_clean = header_row_2.apply(clean_header)

        table_headers = [
            ' '.join(filter(None, [h1, h2])).strip()
            for h1, h2 in zip(header_row_1_clean, header_row_2_clean)
        ]

        # Подготавливаем данные
        df_data = df_raw.iloc[11:].copy()
        df_data.columns = table_headers

        # Удаляем подзаголовки
        df_data = df_data[~df_data.apply(is_subheader, axis=1)]

        # Находим нужные колонки
        col_obosn = find_col(df_data.columns, ["обоснование"])
        col_name = find_col(df_data.columns, ["наименование"])
        col_unit = find_col(df_data.columns, ["ед", "изм"])
        col_qty = find_col(df_data.columns, ["общее кол", "кол-во"])

        if not col_obosn:
            raise HTTPException(status_code=400, detail="Не найдена колонка 'Обоснование'")

        # Фильтруем данные
        mask = df_data[col_obosn].astype(str).str.startswith(('ТЦ', 'ФССЦ'), na=False)
        df_filtered = df_data.loc[mask, [col_obosn, col_name, col_unit, col_qty]]

        # Создаем выходные файлы
        excel_path = os.path.join(OUTPUT_DIR, f"{file_id}_request-for-prices.xlsx")
        word_path = os.path.join(OUTPUT_DIR, f"{file_id}_commercial_request.docx")

        # Сохраняем Excel
        save_formatted_excel(df_filtered, excel_path, project_name, estimate_section)

        # Создаем Word документ
        doc = create_word_document(df_filtered, project_name, estimate_section)
        doc.save(word_path)

        return ProcessingResult(
            project_name=project_name,
            estimate_section=estimate_section,
            filtered_rows_count=len(df_filtered),
            output_files=[f"{file_id}_request-for-prices.xlsx", f"{file_id}_commercial_request.docx"]
        )

    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Ошибка обработки файла: {str(e)}")

    finally:
        # Удаляем временный файл
        if os.path.exists(input_path):
            os.remove(input_path)


@app.get("/download/{filename}")
async def download_file(filename: str):
    """Скачивание обработанного файла"""
    file_path = os.path.join(OUTPUT_DIR, filename)

    if not os.path.exists(file_path):
        raise HTTPException(status_code=404, detail="Файл не найден")

    return FileResponse(
        path=file_path,
        filename=filename,
        media_type='application/octet-stream'
    )


@app.post("/start-email-campaign")
async def start_email_campaign(
        background_tasks: BackgroundTasks,
        suppliers_file: UploadFile = File(...),
        template_file: UploadFile = File(...),
        attachment_file: Optional[UploadFile] = File(None),
        request_data: str = Form(...)
):
    """Запуск кампании массовой рассылки email"""

    import json
    try:
        campaign_request = EmailCampaignRequest.parse_raw(request_data)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Неверный формат данных: {str(e)}")

    # Генерируем ID кампании
    campaign_id = str(uuid.uuid4())

    # Сохраняем загруженные файлы
    suppliers_path = os.path.join(UPLOAD_DIR, f"{campaign_id}_suppliers.csv")
    template_path = os.path.join(UPLOAD_DIR, f"{campaign_id}_template.docx")
    attachment_path = None

    try:
        # Сохраняем файл поставщиков
        contents = await suppliers_file.read()
        with open(suppliers_path, "wb") as f:
            f.write(contents)

        # Сохраняем шаблон
        contents = await template_file.read()
        with open(template_path, "wb") as f:
            f.write(contents)

        # Сохраняем вложение если есть
        if attachment_file:
            attachment_path = os.path.join(UPLOAD_DIR, f"{campaign_id}_attachment_{attachment_file.filename}")
            contents = await attachment_file.read()
            with open(attachment_path, "wb") as f:
                f.write(contents)

        # Инициализируем статус кампании
        email_campaigns[campaign_id] = EmailStatus(
            status="preparing",
            message="Подготовка к отправке..."
        )

        # Запускаем рассылку в фоне
        background_tasks.add_task(
            run_email_campaign,
            campaign_id,
            suppliers_path,
            template_path,
            attachment_path,
            campaign_request
        )

        return {"campaign_id": campaign_id, "status": "started"}

    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Ошибка запуска кампании: {str(e)}")


async def run_email_campaign(
        campaign_id: str,
        suppliers_path: str,
        template_path: str,
        attachment_path: Optional[str],
        campaign_request: EmailCampaignRequest
):
    """Выполнение email кампании в фоновом режиме"""

    try:
        # Обновляем статус
        email_campaigns[campaign_id].status = "loading_data"
        email_campaigns[campaign_id].message = "Загрузка данных..."

        # Загружаем CSV с поставщиками
        try:
            df = pd.read_csv(suppliers_path, encoding='utf-8')
        except UnicodeDecodeError:
            df = pd.read_csv(suppliers_path, encoding='cp1251')

        if 'Электронная почта' not in df.columns:
            email_campaigns[campaign_id].status = "error"
            email_campaigns[campaign_id].message = "Не найдена колонка 'Электронная почта'"
            return

        df_to_send = df[df['Электронная почта'].notna()].copy()

        if len(df_to_send) == 0:
            email_campaigns[campaign_id].status = "error"
            email_campaigns[campaign_id].message = "Нет записей с email адресами"
            return

        # Загружаем шаблон
        template_text = extract_html_from_word(template_path)
        if not template_text:
            email_campaigns[campaign_id].status = "error"
            email_campaigns[campaign_id].message = "Не удалось извлечь текст из шаблона"
            return

        # Настройки SMTP
        smtp_config = {
            'server': campaign_request.email_settings.smtp_server,
            'port': campaign_request.email_settings.smtp_port,
            'user': campaign_request.email_settings.email,
            'password': campaign_request.email_settings.password
        }

        # Тестируем подключение
        email_campaigns[campaign_id].status = "testing_connection"
        email_campaigns[campaign_id].message = "Проверка подключения к SMTP..."

        try:
            with smtplib.SMTP_SSL(smtp_config['server'], smtp_config['port']) as server:
                server.login(smtp_config['user'], smtp_config['password'])
        except Exception as e:
            email_campaigns[campaign_id].status = "error"
            email_campaigns[campaign_id].message = f"Ошибка подключения к SMTP: {str(e)}"
            return

        if campaign_request.test_mode:
            email_campaigns[campaign_id].status = "completed"
            email_campaigns[campaign_id].message = "Тестовый режим - письма не отправлены"
            return

        # Начинаем рассылку
        email_campaigns[campaign_id].status = "sending"
        email_campaigns[campaign_id].message = f"Отправка писем (0/{len(df_to_send)})"

        total_sent = 0
        total_failed = 0
        total_skipped = 0

        for index, row in df_to_send.iterrows():
            try:
                emails = parse_emails(row['Электронная почта'])

                if not emails:
                    total_skipped += 1
                    continue

                email_body = replace_placeholders(template_text, row)

                success, error = await send_email_batch(
                    smtp_config,
                    campaign_request.email_settings.email,
                    emails,
                    campaign_request.subject,
                    email_body,
                    attachment_path
                )

                if success:
                    total_sent += 1
                else:
                    total_failed += 1

                # Обновляем прогресс
                processed = total_sent + total_failed + total_skipped
                email_campaigns[campaign_id].message = f"Отправка писем ({processed}/{len(df_to_send)})"
                email_campaigns[campaign_id].total_sent = total_sent
                email_campaigns[campaign_id].total_failed = total_failed
                email_campaigns[campaign_id].total_skipped = total_skipped

                # Задержка между отправками
                await asyncio.sleep(1)

            except Exception as e:
                total_failed += 1

        # Завершаем кампанию
        email_campaigns[campaign_id].status = "completed"
        email_campaigns[
            campaign_id].message = f"Рассылка завершена. Отправлено: {total_sent}, Ошибок: {total_failed}, Пропущено: {total_skipped}"
        email_campaigns[campaign_id].total_sent = total_sent
        email_campaigns[campaign_id].total_failed = total_failed
        email_campaigns[campaign_id].total_skipped = total_skipped

    except Exception as e:
        email_campaigns[campaign_id].status = "error"
        email_campaigns[campaign_id].message = f"Ошибка выполнения кампании: {str(e)}"

    finally:
        # Очищаем временные файлы
        for path in [suppliers_path, template_path, attachment_path]:
            if path and os.path.exists(path):
                os.remove(path)


@app.get("/email-campaign-status/{campaign_id}", response_model=EmailStatus)
async def get_campaign_status(campaign_id: str):
    """Получение статуса email кампании"""

    if campaign_id not in email_campaigns:
        raise HTTPException(status_code=404, detail="Кампания не найдена")

    return email_campaigns[campaign_id]


@app.delete("/email-campaign/{campaign_id}")
async def delete_campaign(campaign_id: str):
    """Удаление информации о кампании"""

    if campaign_id not in email_campaigns:
        raise HTTPException(status_code=404, detail="Кампания не найдена")

    del email_campaigns[campaign_id]
    return {"message": "Кампания удалена"}


@app.get("/health")
async def health_check():
    """Проверка здоровья сервиса"""
    return {
        "status": "healthy",
        "timestamp": datetime.now().isoformat(),
        "active_campaigns": len(email_campaigns)
    }


@app.get("/campaigns")
async def list_campaigns():
    """Список всех активных кампаний"""
    return {
        "campaigns": {
            campaign_id: {
                "status": status.status,
                "message": status.message,
                "total_sent": status.total_sent,
                "total_failed": status.total_failed,
                "total_skipped": status.total_skipped
            }
            for campaign_id, status in email_campaigns.items()
        }
    }


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=8000)