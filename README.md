# 🏦 Business Reconciliation Tool

[![Version](https://img.shields.io/badge/version-2.0-blue.svg)](https://github.com/yourusername/business-reconciliation-tool)
[![Python](https://img.shields.io/badge/Python-3.8+-green.svg)](https://python.org)
[![License](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/yourusername/business-reconciliation-tool/pulls)
[![Made with Love](https://img.shields.io/badge/Made%20with-❤️-red.svg)](https://github.com/yourusername)

> **Интеллектуальный инструмент для автоматической сверки банковских данных и данных ЦОД (Центра Обработки Данных)**

---

## 📋 Описание

**Business Reconciliation Tool** — это десктопное приложение на Python с графическим интерфейсом, предназначенное для автоматизации процесса сверки финансовых транзакций между банком и ЦОД. Инструмент помогает:

- ✅ **Быстро выявлять расхождения** между банковскими транзакциями и данными ЦОД
- ✅ **Автоматизировать рутинные процессы** сверки
- ✅ **Сократить время** на подготовку отчетов до 90%
- ✅ **Минимизировать человеческий фактор** и ошибки
- ✅ **Визуализировать результаты** в удобном Excel-отчете

---

## ✨ Ключевые возможности

| Модуль | Описание | Статус |
|--------|----------|--------|
| 🏦 **БАНК и ЦОД** | Сверка банковских транзакций с данными ЦОД | ✅ Готов |
| 💳 **БТ и ЦОД** | Сверка транзакций банковского терминала с ЦОД | ✅ Готов |
| 🧩 **Модуль 3** | Шаблон для расширения функциональности | 🚧 В разработке |

### Основные функции:

1. **Загрузка данных**:
   - Поддержка CSV и Excel (XLSX/XLS)
   - Автоопределение кодировки
   - Drag-and-drop файлов

2. **Обработка транзакций**:
   - Фильтрация по дате (период с 5:00 до 4:59 следующего дня)
   - Нормализация кодов авторизации
   - Обработка научного формата чисел (например, 3.01E+05)

3. **Анализ расхождений**:
   - **Автоотмены** — автоматическое обнаружение пар продажа+отмена
   - **Транзакции только в банке** — отсутствуют в ЦОД
   - **Транзакции только в ЦОД** — отсутствуют в банке
   - **Срыв записи** — выявление проблемных транзакций
   - **ЦОД без КА** — транзакции без кода авторизации

4. **Генерация отчетов**:
   - Многостраничный Excel-отчет
   - Каждый тип расхождений на отдельном листе
   - Удобная структура для аудита

---

## 🖥️ Скриншоты

<div align="center">
  <img src="docs/screenshots/main_window.png" width="700" alt="Главное окно"/>
  <p><em>Главное окно приложения</em></p>
  
  <img src="docs/screenshots/bank_reconciliation.png" width="700" alt="Сверка БАНК и ЦОД"/>
  <p><em>Вкладка сверки БАНК и ЦОД</em></p>
  
  <img src="docs/screenshots/report_example.png" width="700" alt="Пример отчета"/>
  <p><em>Сгенерированный Excel-отчет</em></p>
</div>

---

## 🚀 Установка

### Требования
- Python 3.8 или выше
- Windows / Linux / macOS

### Быстрая установка

```bash
# Клонировать репозиторий
git clone https://github.com/yourusername/business-reconciliation-tool.git
cd business-reconciliation-tool

# Установить зависимости
pip install -r requirements.txt

# Запустить приложение
python main.py****
