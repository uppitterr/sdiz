import requests
from bs4 import BeautifulSoup
import time
import os
from flask import Flask, request, jsonify
from openpyxl import load_workbook
from openpyxl import Workbook
from io import BytesIO

app = Flask(__name__)

# --- CONFIG ---
HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
}

def get_grain_location(sdiz_number):
    """Функция для получения местоположения партии зерна по номеру СДИЗ."""
    url = f"https://zerno.mcx.gov.ru/sdizs/show/{sdiz_number}"
    
    try:
        response = requests.get(url, headers=HEADERS, timeout=30)
        response.raise_for_status()
        
        soup = BeautifulSoup(response.text, 'html.parser')
        grain_header = soup.find('h2', string=lambda t: t and 'Сведения о партии зерна' in t)
        
        if not grain_header:
            return "Раздел не найден"
        
        grain_table = grain_header.find_next('table')
        if not grain_table:
            return "Таблица не найдена"
        
        for row in grain_table.find_all('tr'):
            th_text = row.find('th')
            if th_text and ('Местоположение' in th_text.text or 'Адрес' in th_text.text):
                location_td = row.find('td')
                if location_td:
                    location = location_td.text.strip()
                    return location if location else "Не указано"
        
        return "Местоположение не указано"
        
    except requests.exceptions.HTTPError as e:
        return f"Ошибка HTTP: {e}"
    except Exception as e:
        return f"Ошибка: {e}"

@app.route('/')
def home():
    return "SDIZ Location Parser API is running!"

@app.route('/health')
def health():
    return jsonify({"status": "ok", "message": "Service is healthy"})

@app.route('/api/location/<sdiz_number>')
def get_location(sdiz_number):
    """API endpoint для получения местоположения по одному СДИЗ"""
    location = get_grain_location(sdiz_number)
    return jsonify({'sdiz': sdiz_number, 'location': location})

@app.route('/process', methods=['POST'])
def process_file():
    if 'file' not in request.files:
        return jsonify({'error': 'No file provided'}), 400
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400
    
    try:
        # Чтение Excel файла с openpyxl
        wb = load_workbook(filename=BytesIO(file.read()))
        ws = wb.active
        
        # Поиск колонки с номером СДИЗ
        sdiz_column = None
        for col in range(1, ws.max_column + 1):
            if ws.cell(row=1, column=col).value and 'Номер СДИЗ' in str(ws.cell(row=1, column=col).value):
                sdiz_column = col
                break
        
        if not sdiz_column:
            return jsonify({'error': 'Column "Номер СДИЗ" not found'}), 400
        
        # Добавляем колонку для результатов
        result_column = ws.max_column + 1
        ws.cell(row=1, column=result_column, value="Местоположение")
        
        # Обрабатываем первые 5 строк для демо
        for row in range(2, min(7, ws.max_row + 1)):
            sdiz_number = ws.cell(row=row, column=sdiz_column).value
            if sdiz_number:
                location = get_grain_location(str(sdiz_number))
                ws.cell(row=row, column=result_column, value=location)
                time.sleep(1)
        
        # Сохраняем результат
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        
        return send_file(
            output,
            as_attachment=True,
            download_name=f"результаты_{time.strftime('%Y-%m-%d')}.xlsx",
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)