import requests
import json
import time
from typing import Optional, List, Tuple
import pandas as pd
from docx import Document
import os


class EstimateProcessingClient:
    """Клиент для работы с API обработки смет"""

    def __init__(self, base_url: str = "http://localhost:8000"):
        self.base_url = base_url
        self.last_processed_files = []  # Список последних обработанных файлов

    def process_estimate(self, excel_file_path: str) -> dict:
        """Обработка сметного файла"""
        with open(excel_file_path, 'rb') as f:
            files = {'file': f}
            response = requests.post(f"{self.base_url}/process-estimate", files=files)

        if response.status_code == 200:
            result = response.json()
            # Сохраняем имена файлов для дальнейшего использования
            self.last_processed_files = result.get('output_files', [])
            return result
        else:
            raise Exception(f"Ошибка обработки: {response.text}")

    def get_last_processed_files(self) -> List[str]:
        """Получить имена последних обработанных файлов"""
        return self.last_processed_files.copy()

    def get_excel_filename(self) -> Optional[str]:
        """Получить имя Excel файла из последней обработки"""
        for filename in self.last_processed_files:
            if filename.endswith('.xlsx'):
                return filename
        return None

    def get_word_filename(self) -> Optional[str]:
        """Получить имя Word файла из последней обработки"""
        for filename in self.last_processed_files:
            if filename.endswith('.docx'):
                return filename
        return None

    def get_filenames_by_type(self) -> dict:
        """Получить имена файлов сгруппированные по типу"""
        files_by_type = {
            'excel': [],
            'word': [],
            'other': []
        }

        for filename in self.last_processed_files:
            if filename.endswith('.xlsx') or filename.endswith('.xls'):
                files_by_type['excel'].append(filename)
            elif filename.endswith('.docx') or filename.endswith('.doc'):
                files_by_type['word'].append(filename)
            else:
                files_by_type['other'].append(filename)

        return files_by_type

    def download_file(self, filename: str, save_path: str = None):
        """Скачивание обработанного файла"""
        if save_path is None:
            save_path = f"downloaded_{filename}"

        response = requests.get(f"{self.base_url}/download/{filename}")

        if response.status_code == 200:
            with open(save_path, 'wb') as f:
                f.write(response.content)
            print(f"✅ Файл скачан: {save_path}")
            return save_path
        else:
            raise Exception(f"Ошибка скачивания: {response.text}")

    def download_all_processed_files(self, download_dir: str = "downloads") -> List[str]:
        """Скачать все файлы из последней обработки"""
        if not self.last_processed_files:
            print("❌ Нет файлов для скачивания. Сначала обработайте смету.")
            return []

        # Создаем директорию для скачивания если её нет
        os.makedirs(download_dir, exist_ok=True)

        downloaded_files = []

        for filename in self.last_processed_files:
            try:
                save_path = os.path.join(download_dir, filename)
                self.download_file(filename, save_path)
                downloaded_files.append(save_path)
            except Exception as e:
                print(f"❌ Ошибка скачивания {filename}: {e}")

        return downloaded_files

    def process_and_download(self, excel_file_path: str, download_dir: str = "downloads") -> Tuple[dict, List[str]]:
        """Обработать смету и скачать все результирующие файлы"""
        print("🔄 Обработка сметного файла...")
        result = self.process_estimate(excel_file_path)

        print(f"✅ Обработка завершена!")
        print(f"📋 Проект: {result['project_name']}")
        print(f"📂 Раздел сметы: {result['estimate_section']}")
        print(f"📊 Отфильтровано строк: {result['filtered_rows_count']}")
        print(f"📁 Созданные файлы: {', '.join(result['output_files'])}")

        print("\n🔄 Скачивание файлов...")
        downloaded_files = self.download_all_processed_files(download_dir)

        print(f"✅ Скачано {len(downloaded_files)} файлов в папку '{download_dir}'")

        return result, downloaded_files

    def start_email_campaign(
            self,
            suppliers_csv_path: str,
            template_docx_path: str,
            attachment_path: Optional[str] = None,
            email_settings: dict = None,
            subject: str = "Коммерческое предложение",
            test_mode: bool = False,
            use_last_processed_excel: bool = False
    ) -> str:
        """Запуск email кампании"""

        # Если указано использовать последний обработанный Excel файл
        if use_last_processed_excel and not attachment_path:
            excel_filename = self.get_excel_filename()
            if excel_filename:
                print(f"📎 Используется Excel файл из последней обработки: {excel_filename}")
                # Скачиваем файл во временную папку для использования как вложение
                temp_path = f"temp_{excel_filename}"
                self.download_file(excel_filename, temp_path)
                attachment_path = temp_path

        files = {
            'suppliers_file': open(suppliers_csv_path, 'rb'),
            'template_file': open(template_docx_path, 'rb')
        }

        if attachment_path:
            files['attachment_file'] = open(attachment_path, 'rb')

        request_data = {
            "subject": subject,
            "email_settings": email_settings or {},
            "test_mode": test_mode
        }

        data = {'request_data': json.dumps(request_data)}

        try:
            response = requests.post(
                f"{self.base_url}/start-email-campaign",
                files=files,
                data=data
            )

            if response.status_code == 200:
                result = response.json()
                return result['campaign_id']
            else:
                raise Exception(f"Ошибка запуска кампании: {response.text}")

        finally:
            # Закрываем файлы
            for file_obj in files.values():
                file_obj.close()

            # Удаляем временный файл если он был создан
            if use_last_processed_excel and attachment_path and attachment_path.startswith("temp_"):
                try:
                    os.remove(attachment_path)
                except:
                    pass

    def get_campaign_status(self, campaign_id: str) -> dict:
        """Получение статуса кампании"""
        response = requests.get(f"{self.base_url}/email-campaign-status/{campaign_id}")

        if response.status_code == 200:
            return response.json()
        else:
            raise Exception(f"Ошибка получения статуса: {response.text}")

    def wait_for_campaign_completion(self, campaign_id: str, timeout: int = 3600) -> dict:
        """Ожидание завершения кампании с таймаутом"""
        start_time = time.time()

        while time.time() - start_time < timeout:
            status = self.get_campaign_status(campaign_id)

            if status['status'] in ['completed', 'error']:
                return status

            print(f"📧 Статус: {status['status']} - {status['message']}")
            time.sleep(5)

        raise Exception("Таймаут ожидания завершения кампании")

    def list_campaigns(self) -> dict:
        """Список всех кампаний"""
        response = requests.get(f"{self.base_url}/campaigns")

        if response.status_code == 200:
            return response.json()
        else:
            raise Exception(f"Ошибка получения списка кампаний: {response.text}")

    def health_check(self) -> dict:
        """Проверка здоровья сервиса"""
        response = requests.get(f"{self.base_url}/health")

        if response.status_code == 200:
            return response.json()
        else:
            raise Exception(f"Сервис недоступен: {response.text}")

    def print_last_processed_info(self):
        """Вывести информацию о последних обработанных файлах"""
        if not self.last_processed_files:
            print("❌ Нет информации об обработанных файлах")
            return

        print("📁 Последние обработанные файлы:")
        files_by_type = self.get_filenames_by_type()

        if files_by_type['excel']:
            print(f"  📊 Excel: {', '.join(files_by_type['excel'])}")
        if files_by_type['word']:
            print(f"  📝 Word: {', '.join(files_by_type['word'])}")
        if files_by_type['other']:
            print(f"  📄 Другие: {', '.join(files_by_type['other'])}")


def create_email_template():
    """Создает Word шаблон для email рассылки"""

    doc = Document()

    # Заголовок
    title = doc.add_heading('ЗАПРОС КОММЕРЧЕСКОГО ПРЕДЛОЖЕНИЯ', 0)
    title.alignment = 1  # CENTER

    doc.add_paragraph()

    # Основной текст с плейсхолдерами
    template_text = """Добрый день, {наименование_компании}!

ООО "СТРОЙМОНТАЖРЕКОНСТРУКЦИЯ" просит Вас предоставить коммерческое предложение на поставку строительных материалов и оборудования.

Информация о Вашей компании:
• Наименование: {наименование_компании}
• ИНН: {инн}
• Адрес: {юридический_адрес}
• Регион поставки: {город}, {регион}
• Контактный телефон: {контактный_телефон}
• Email: {электронная_почта}
• Сайт: {ссылка_на_сайт}

Условия запроса:
1. Цены интересуют оптовые с максимальной скидкой
2. Стоимость доставки включить в стоимость материалов
3. Базис поставки: г. Чита, ул. Нагорная, д. 43

Коммерческое предложение должно содержать:
• Информацию о ставке НДС
• Номер и дату предложения
• Срок действия предложения
• Реквизиты Вашей организации
• Печать и подпись уполномоченного лица

Перечень необходимых материалов во вложенном файле.

При возникновении вопросов, просьба обращаться по указанным контактам.

С уважением,
ООО "СТРОЙМОНТАЖРЕКОНСТРУКЦИЯ"
Ольга
Тел.: +7 (919) 901-45-47
Email: info@smr-company.ru"""

    doc.add_paragraph(template_text)

    # Сохраняем как template.docx
    doc.save("template.docx")
    print("✅ Создан файл: template.docx")


# Пример использования
if __name__ == "__main__":
    client = EstimateProcessingClient()

    # Проверяем здоровье сервиса
    try:
        health = client.health_check()
        print(f"🟢 Сервис работает: {health}")
    except Exception as e:
        print(f"🔴 Сервис недоступен: {e}")
        exit(1)

    # Пример обработки сметы с получением имен файлов
    try:
        print("\n" + "=" * 50)
        print("ОБРАБОТКА СМЕТНОГО ФАЙЛА")
        print("=" * 50)

        # Обрабатываем и скачиваем файлы
        result, downloaded_files = client.process_and_download(
            "uploads/ResSummary1.xlsx",
            download_dir="downloads"
        )

        print(f"\n📋 Информация о результате:")
        print(f"  • Проект: {result['project_name']}")
        print(f"  • Раздел: {result['estimate_section']}")
        print(f"  • Строк отфильтровано: {result['filtered_rows_count']}")

        # Получаем имена файлов разными способами
        print(f"\n📁 Способы получения имен файлов:")

        # Способ 1: Из результата обработки
        print(f"  1. Из result['output_files']: {result['output_files']}")

        # Способ 2: Из клиента
        print(f"  2. Последние обработанные: {client.get_last_processed_files()}")

        # Способ 3: По типам файлов
        files_by_type = client.get_filenames_by_type()
        print(f"  3. Excel файлы: {files_by_type['excel']}")
        print(f"     Word файлы: {files_by_type['word']}")

        # Способ 4: Отдельные методы
        excel_file = client.get_excel_filename()
        word_file = client.get_word_filename()
        print(f"  4. Excel файл: {excel_file}")
        print(f"     Word файл: {word_file}")

        # Показываем скачанные файлы
        print(f"\n💾 Скачанные файлы:")
        for file_path in downloaded_files:
            print(f"  • {file_path}")

    except Exception as e:
        print(f"❌ Ошибка обработки сметы: {e}")

    # Пример запуска email кампании с использованием обработанного Excel файла
    try:
        print("\n" + "=" * 50)
        print("EMAIL КАМПАНИЯ")
        print("=" * 50)

        create_email_template()

        email_settings = {
            "smtp_server": "mail.hosting.reg.ru",
            "smtp_port": 465,
            "email": "info@embeddingbuild.ru",
            "password": "Lyx9kf3qbRMKdWn"
        }

        print("🚀 Запуск email кампании с автоматическим вложением Excel файла...")
        campaign_id = client.start_email_campaign(
            suppliers_csv_path="uploads/suppliers_registry_test2.csv",
            template_docx_path="template.docx",
            email_settings=email_settings,
            test_mode=False,  # Тестовый режим
            use_last_processed_excel=True  # Автоматически использовать Excel из последней обработки
        )

        print(f"📧 Кампания запущена с ID: {campaign_id}")

        # Ожидаем завершения
        final_status = client.wait_for_campaign_completion(campaign_id)
        print(f"✅ Кампания завершена: {final_status}")

    except Exception as e:
        print(f"❌ Ошибка email кампании: {e}")

    # Показываем финальную информацию
    print("\n" + "=" * 50)
    print("ИТОГОВАЯ ИНФОРМАЦИЯ")
    print("=" * 50)
    client.print_last_processed_info()