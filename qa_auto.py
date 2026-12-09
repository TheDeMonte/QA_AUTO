from playwright.sync_api import sync_playwright
import os
import time
import random
import pandas as pd
from docx import Document

# --- НАСТРОЙКИ ПУТЕЙ ---
DESKTOP = os.path.join(os.path.expanduser("~"), "Desktop")
FOLIO_DIR = os.path.join(DESKTOP, "Фолио")

if not os.path.exists(FOLIO_DIR):
    os.makedirs(FOLIO_DIR)

# Функция для генерации уникального email
def get_random_email():
    return f"qa_test_{random.randint(10000, 99999)}@mail.ru"

# --- ОБНОВЛЕННЫЕ ТЕСТОВЫЕ ДАННЫЕ (23 КЕЙСА) ---
TEST_CASES = [
    {"id": 1, "name": "Валидные данные (Позитив)", "login": f"qa_valid_{random.randint(1000,9999)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Успешная регистрация", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    
    # Тесты логина (граничные значения)
    {"id": 2, "name": "Пустой логин", "login": "", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Ошибка: Логин пустой", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 3, "name": "Логин 2 символа (меньше минимума 3)", "login": "ab", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Ошибка: Мин. 3 символа", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 4, "name": "Логин 3 символа (граница)", "login": f"abc{random.randint(10,99)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Успех", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 5, "name": "Логин 27 символов (больше максимума 26)", "login": "a"*27, "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Ошибка: Макс. 26 символов", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    
    # Тесты логина (разрешено правилами)
    {"id": 6, "name": "Логин с пробелами", "login": f"qa test {random.randint(10,99)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Успех", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 7, "name": "Логин на кириллице", "login": f"ИванТест{random.randint(10,99)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Успех", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    
    # Запрещенные логины (пункт 2.1.5 правил - контактные данные)
    {"id": 8, "name": "Логин - номер телефона", "login": f"+7999{random.randint(1000000, 9999999)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Ошибка: Запрещены контактные данные", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 9, "name": "Логин - email", "login": f"test{random.randint(100,999)}@mail.ru", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Ошибка: Запрещены контактные данные", "hint": "Введи ПРАВИЛЬНУЮ капчу"},

    # Тесты пароля
    {"id": 10, "name": "Пустой пароль", "login": f"qa_user{random.randint(10,99)}", "pass": "", "pass2": "", "email": get_random_email(), "expected": "Ошибка: Пароль пустой", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 11, "name": "Пароль 5 символов (меньше 8)", "login": f"qa_user{random.randint(10,99)}", "pass": "12345", "pass2": "12345", "email": get_random_email(), "expected": "Ошибка: Мин. 8 символов", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 12, "name": "Пароли не совпадают", "login": f"qa_user{random.randint(10,99)}", "pass": "StrongPass123!", "pass2": "StrongPass123?", "email": get_random_email(), "expected": "Ошибка: Пароли не совпадают", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 13, "name": "Пароль из одних цифр", "login": f"qa_user{random.randint(10,99)}", "pass": "12345678", "pass2": "12345678", "email": get_random_email(), "expected": "Ошибка: Пароль слишком простой", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    
    # Тесты email (тут мы специально ломаем формат, поэтому добавляем рандом для уникальности)
    {"id": 14, "name": "Пустой email", "login": f"qa_user{random.randint(10,99)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": "", "expected": "Ошибка: Email пустой", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 15, "name": "Email без @", "login": f"qa_user{random.randint(10,99)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": f"qatest{random.randint(100,999)}mail.ru", "expected": "Ошибка: Нет @", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 16, "name": "Email без домена", "login": f"qa_user{random.randint(10,99)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": f"qatest{random.randint(100,999)}@", "expected": "Ошибка: Нет домена", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 17, "name": "Email с пробелом", "login": f"qa_user{random.randint(10,99)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": f"qatest {random.randint(100,999)}@mail.ru", "expected": "Ошибка: Пробел в email", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 18, "name": "Email с двумя @", "login": f"qa_user{random.randint(10,99)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": f"qatest{random.randint(10,99)}@@mail.ru", "expected": "Ошибка: Два @", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    
    # Безопасность
    {"id": 19, "name": "SQL-инъекция в логине", "login": f"' OR '{random.randint(1,9)}'='{random.randint(1,9)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Ошибка или успех без взлома", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    {"id": 20, "name": "XSS-скрипт в логине", "login": f"<script>alert({random.randint(1,9)})</script>", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Ошибка или успех без выполнения скрипта", "hint": "Введи ПРАВИЛЬНУЮ капчу"},
    
    # Тесты капчи
    {"id": 21, "name": "Пустая капча", "login": f"qa_user{random.randint(10,99)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Ошибка: Капча пустая", "hint": "НИЧЕГО НЕ ВВОДИ В КАПЧУ! Просто нажми Enter в консоли"},
    {"id": 22, "name": "Неправильная капча", "login": f"qa_user{random.randint(10,99)}", "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Ошибка: Неверная капча", "hint": "Введи в капчу ЛЮБЫЕ ЦИФРЫ (например 1234) и нажми Enter"},
    {"id": 23, "name": "Логин 26 символов (ровно по границе)", "login": "a"*26, "pass": "StrongPass123!", "pass2": "StrongPass123!", "email": get_random_email(), "expected": "Успех", "hint": "Введи ПРАВИЛЬНУЮ капчу"}
]

def run_framework():
    results = []
    bugs_found = []
    
    with sync_playwright() as p:
        print("🚀 Запуск фреймворка...")
        browser = p.chromium.launch(headless=False, slow_mo=200)

        for tc in TEST_CASES:
            print(f"\n==================================================")
            print(f"▶️ ТЕСТ {tc['id']}/23: {tc['name']}")
            
            # Чистый контекст (инкогнито) для каждого теста
            context = browser.new_context()
            page = context.new_page()
            
            try:
                # 1. Переход
                page.goto("https://4pda.to/forum/", wait_until="domcontentloaded")
                
                reg_link = page.get_by_role("link", name="Регистрация").first
                reg_link.wait_for(state="visible", timeout=10000)
                reg_link.click()
                page.wait_for_load_state("domcontentloaded")
                
                # 2. Галочки
                try:
                    page.get_by_text("Согласен с Правилами ресурса 4PDA").click(timeout=3000)
                    page.get_by_text("Согласен с Условиями").click(timeout=3000)
                    page.get_by_role("button", name="Далее").click()
                except Exception:
                    pass
                
                # 3. Заполнение
                page.wait_for_selector('input[placeholder="логин"]', timeout=10000)
                page.get_by_placeholder("логин", exact=True).fill(tc["login"])
                page.get_by_placeholder("пароль", exact=True).fill(tc["pass"])
                page.get_by_placeholder("повторите пароль", exact=True).fill(tc["pass2"])
                page.get_by_placeholder("e-mail", exact=True).fill(tc["email"])
                
                # 4. Пауза для капчи
                print(f"⚠️ {tc.get('hint', 'Введи капчу и нажми Enter')}...")
                input()
                
                # 5. Клик по регистрации
                page.get_by_role("button", name="Зарегистрироваться").click()
                time.sleep(3)
                
                # 6. ХИТРЫЙ ХОД: Обработка страницы профиля (кнопка "Сохранить")
                try:
                    save_button = page.locator('input[value="Сохранить"]')
                    save_button.wait_for(state="visible", timeout=4000)
                    print("📝 Появилась страница профиля. Автоматически нажимаем 'Сохранить'...")
                    save_button.click()
                    time.sleep(3)
                except Exception:
                    pass 
                
                time.sleep(2)
                
                # 7. УМНАЯ ПРОВЕРКА СТАТУСА
                is_still_on_form = page.locator('input[placeholder="логин"]').count() > 0
                is_success = not is_still_on_form
                
                if tc["id"] == 1 or tc["id"] == 4 or tc["id"] == 6 or tc["id"] == 7 or tc["id"] == 23: # Позитивные тесты (где ждем успех)
                    if is_success:
                        status = "Passed"
                        comment = "Успех (прошли дальше формы)"
                    else:
                        status = "Failed (BUG)"
                        comment = "Не удалось пройти с валидными данными (остались на форме)"
                        bugs_found.append(tc)
                else: # Негативные тесты (где ждем ошибку)
                    if not is_success: # То есть остались на форме
                        status = "Passed"
                        comment = "Система корректно отклонила данные"
                    else:
                        status = "Failed (BUG)"
                        comment = "СИСТЕМА ПРОПУСТИЛА НЕВАЛИДНЫЕ ДАННЫЕ!"
                        bugs_found.append(tc)
                
                # Скриншот
                safe_name = "".join(x for x in tc['name'] if x.isalnum() or x in " -_")[:30]
                screenshot_path = os.path.join(FOLIO_DIR, f"test_{tc['id']}_{safe_name}.png")
                try:
                    page.screenshot(path=screenshot_path, full_page=True)
                except Exception:
                    print("⚠️ Не удалось сделать скриншот")
                
                results.append({"ID": tc["id"], "Проверка": tc["name"], "Статус": status, "Комментарий": comment})
                print(f"Результат: {status} ({comment})")
                
            except Exception as e:
                print(f"💥 Ошибка на тесте {tc['id']}: {e}")
                results.append({"ID": tc["id"], "Проверка": tc["name"], "Статус": "Error", "Комментарий": str(e)})
            
            finally:
                try:
                    context.close()
                except Exception:
                    pass

        browser.close()
        
    # --- ГЕНЕРАЦИЯ EXCEL ---
    print("\n📊 Сохраняем Excel-таблицу...")
    df = pd.DataFrame(results)
    excel_path = os.path.join(FOLIO_DIR, "4PDA_Registration_Tests.xlsx")
    df.to_excel(excel_path, index=False, engine='openpyxl')
    
    # --- ГЕНЕРАЦИЯ WORD ---
    if bugs_found:
        print("📝 Формируем Word с баг-репортами...")
        doc = Document()
        doc.add_heading('Отчет о тестировании регистрации 4PDA', 0)
        
        for i, bug in enumerate(bugs_found, 1):
            doc.add_heading(f'Баг-репорт №{i}: Пропуск невалидных данных "{bug["name"]}"', level=1)
            
            p = doc.add_paragraph()
            p.add_run('Шаги воспроизведения:\n').bold = True
            p.add_run(f'1. Открыть форму регистрации 4PDA.\n2. Ввести Логин: {bug["login"]}\n3. Ввести Пароль: {bug["pass"]}\n4. Ввести Email: {bug["email"]}\n5. Ввести капчу.\n6. Нажать "Зарегистрироваться".')
            
            p = doc.add_paragraph()
            p.add_run('Ожидаемый результат: ').bold = True
            p.add_run(bug["expected"])
            
            p = doc.add_paragraph()
            p.add_run('Фактический результат: ').bold = True
            p.add_run("Регистрация проходит успешно (система не отреагировала на невалидные данные).")
            
            p = doc.add_paragraph()
            p.add_run('Severity: ').bold = True
            p.add_run('High (Безопасность/Валидация)')
            doc.add_paragraph('—' * 50)
            
        word_path = os.path.join(FOLIO_DIR, "4PDA_Bug_Reports.docx")
        doc.save(word_path)
    
    print(f"\n🏆 ВСЕ ГОТОВО! Проверь папку 'Фолио' на рабочем столе.")

if __name__ == "__main__":
    run_framework()