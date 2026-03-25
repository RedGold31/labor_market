import streamlit as st
import pandas as pd
import requests
import plotly.express as px
import time
import statistics
import io, os, sys
import re
import openpyxl
import random
from urllib.parse import quote
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By

# --- КОНФИГУРАЦИЯ ---
st.set_page_config(page_title="HR Analytics", page_icon="🧮", layout="wide")

# --- КОНСТАНТЫ ДЛЯ РАСЧЕТОВ ---
HOURS_PER_MONTH = 165
SHIFT_HOURS = 11
SHIFTS_PER_MONTH = 15


def is_vakhta(text_lower):
    """Проверяет, есть ли в тексте признаки вахты"""
    stop_words = [
        "вахт",
        "15/15",
        "30/30",
        "45/15",
        "60/30",
        "с проживанием",
        "жилье",
        "койко-место",
        "общежитие",
    ]
    for word in stop_words:
        if word in text_lower:
            return True
    return False


def normalize_to_monthly(value):
    """
    Превращает часовые и сменные ставки в месячный доход.
    """
    if not value:
        return None

    val = int(value)

    if val < 1000:
        return val * HOURS_PER_MONTH
    elif 1000 <= val < 12000:
        return val * SHIFTS_PER_MONTH
    else:
        return val


class HHParser:
    def __init__(self):
        self.base_url = "https://api.hh.ru"
        self.headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"}

    def get_area_id(self, city_name):
        try:
            resp = requests.get(f"{self.base_url}/suggests/areas", params={"text": city_name}, headers=self.headers)
            data = resp.json()
            if data.get('items'): return data['items'][0]['id']
        except:
            pass
        return None

    def _calculate_net(self, salary):
        if not salary or salary['currency'] != 'RUR': return None
        s_from, s_to = salary.get('from'), salary.get('to')
        val = 0
        if s_from and s_to:
            val = (s_from + s_to) / 2
        elif s_from:
            val = s_from
        elif s_to:
            val = s_to
        else:
            return None
        if salary.get('gross'): val *= 0.87
        return normalize_to_monthly(val)

    def fetch(self, text, city_names, min_threshold):
        results = []
        final_details = []

        for city in city_names:
            area_id = self.get_area_id(city)
            if not area_id: continue

            # Список кандидатов для текущего города
            city_candidates = []

            for page in range(3):
                params = {
                    "text": text, "area": area_id, "per_page": 50,
                    "page": page, "currency": "RUR", "only_with_salary": "true"
                }
                try:
                    resp = requests.get(f"{self.base_url}/vacancies", params=params, headers=self.headers)
                    data = resp.json()
                    for item in data.get('items', []):
                        if item.get('schedule', {}).get('id') == 'flyInFlyOut': continue
                        if is_vakhta(item.get('name', '').lower()): continue

                        net = self._calculate_net(item.get('salary'))

                        if net and net >= min_threshold:
                            city_candidates.append({
                                "salary": net,
                                "url": item.get('alternate_url'),
                                "city": city
                            })
                except:
                    break

            # Если есть данные, формируем статистику
            if city_candidates:
                salaries_only = [x['salary'] for x in city_candidates]

                results.append({
                    "Источник": "HH.ru",
                    "Город": city,
                    "Вакансий": len(salaries_only),
                    "Медиана": int(statistics.median(salaries_only)),
                    "Мин": min(salaries_only),
                    "Макс": max(salaries_only)
                })

                # Добавляем в общий список деталей
                for c in city_candidates:
                    final_details.append({
                        "Город": c['city'],
                        "Источник": "HH.ru",
                        "Зарплата (мес)": c['salary'],
                        "Ссылка": c['url']
                    })
            else:
                results.append({"Источник": "HH.ru", "Город": city, "Вакансий": 0, "Медиана": 0, "Мин": 0, "Макс": 0})

        return pd.DataFrame(results), final_details


class AvitoParser:
    def __init__(self):
        self.options = Options()
        self.options.binary_location = '/usr/bin/chromium'
        self.options.add_argument("--disable-blink-features=AutomationControlled")
        self.options.add_argument("--start-maximized")
        self.options.add_argument('--headless')
        self.options.add_argument('--no-sandbox')
        self.options.add_argument('--disable-dev-shm-usage')
        self.chromedriver_path = '/usr/bin/chromedriver'


    def get_slug(self, city_name):
        legend = {'а': 'a', 'б': 'b', 'в': 'v', 'г': 'g', 'д': 'd', 'е': 'e', 'ё': 'yo', 'ж': 'zh', 'з': 'z', 'и': 'i',
                  'й': 'y', 'к': 'k', 'л': 'l', 'м': 'm', 'н': 'n', 'о': 'o', 'п': 'p', 'р': 'r', 'с': 's', 'т': 't',
                  'у': 'u', 'ф': 'f', 'х': 'h', 'ц': 'ts', 'ч': 'ch', 'ш': 'sh', 'щ': 'sch', 'ъ': '', 'ы': 'y', 'ь': '',
                  'э': 'e', 'ю': 'yu', 'я': 'ya', ' ': '_'}
        return "".join([legend.get(char, char) for char in city_name.lower().strip()])

    def parse_salary(self, text):
        if not text: return None
        clean = re.sub(r'[^\d]', '', text)
        if not clean: return None
        return int(clean)

    def fetch(self, text, city_names, min_threshold):
        results = []
        final_details = []  # Сюда попадут только прошедшие фильтр
        if not os.path.exists(self.chromedriver_path):
            st.error("ChromeDriver не найден!")
            return pd.DataFrame(results), final_details

        try:
            service = Service(self.chromedriver_path)
            driver = webdriver.Chrome(service=service, options=self.options)

            for city_rus in city_names:
                city_slug = self.get_slug(city_rus)

                # Список КАНДИДАТОВ (словарь: зарплата, ссылка, город)
                candidates = []

                for page in range(1, 4):
                    url = f"https://www.avito.ru/{city_slug}/vakansii?p={page}&q={quote(text)}"
                    try:
                        driver.get(url)
                        time.sleep(random.uniform(2, 4))
                        items = driver.find_elements(By.CSS_SELECTOR, '[data-marker="item"]')

                        if not items: break

                        found_on_page = 0
                        for item in items:
                            try:
                                if is_vakhta(item.text.lower()): continue

                                val = 0
                                meta = item.find_elements(By.CSS_SELECTOR, 'meta[itemprop="price"]')
                                if meta:
                                    val = int(meta[0].get_attribute("content"))
                                else:
                                    txt_elems = item.find_elements(By.CSS_SELECTOR, '[class*="price-text"]')
                                    if txt_elems: val = self.parse_salary(txt_elems[0].text)

                                monthly_val = normalize_to_monthly(val)

                                if monthly_val and monthly_val >= min_threshold:
                                    found_on_page += 1

                                    # Ищем ссылку
                                    try:
                                        link_el = item.find_element(By.TAG_NAME, 'a')
                                        link_url = link_el.get_attribute('href')
                                    except:
                                        link_url = url

                                        # Добавляем кандидата во временный список
                                    candidates.append({
                                        "salary": monthly_val,
                                        "url": link_url,
                                        "city": city_rus
                                    })
                            except:
                                continue

                        if found_on_page == 0 and page > 1: break

                    except Exception as e:
                        print(f"Err {city_rus}: {e}")
                        break

                # --- ФИЛЬТРАЦИЯ ВЫБРОСОВ ---
                if candidates:
                    # Сортируем по зарплате
                    candidates.sort(key=lambda x: x['salary'])

                    # Обрезаем 5% сверху и снизу
                    if len(candidates) > 5:
                        cut_count = int(len(candidates) * 0.05)
                        candidates = candidates[cut_count:-cut_count]

                    # Формируем итоговые данные из того, что осталось
                    salaries_only = [x['salary'] for x in candidates]

                    if salaries_only:
                        # Статистика
                        results.append({
                            "Источник": "Avito",
                            "Город": city_rus,
                            "Вакансий": len(salaries_only),
                            "Медиана": int(statistics.median(salaries_only)),
                            "Мин": min(salaries_only),
                            "Макс": max(salaries_only)
                        })

                        # Добавляем в список для Excel
                        for c in candidates:
                            final_details.append({
                                "Город": c['city'],
                                "Источник": "Avito",
                                "Зарплата (мес)": c['salary'],
                                "Ссылка": c['url']
                            })
                    else:
                        results.append(
                            {"Источник": "Avito", "Город": city_rus, "Вакансий": 0, "Медиана": 0, "Мин": 0, "Макс": 0})
                else:
                    results.append(
                        {"Источник": "Avito", "Город": city_rus, "Вакансий": 0, "Медиана": 0, "Мин": 0, "Макс": 0})
        finally:
            driver.quit()

        return pd.DataFrame(results), final_details

def merge_data(df):
    """
    Объединяет данные и рассчитывает обратные показатели (час/смена)
    на основе общей месячной статистики.
    """
    if df.empty:
        return df

    merged_list = []
    cities = df["Город"].unique()

    for city in cities:
        city_data = df[df["Город"] == city]
        total_vacs = city_data["Вакансий"].sum()

        if total_vacs == 0:
            merged_list.append(
                {
                    "Город": city,
                    "Всего вакансий": 0,
                    "Средняя ЗП": 0,
                    "Мин (Мес)": 0,
                    "Макс (Мес)": 0,
                    "Час (Расчетный)": 0,
                    "Смена (Расчетная)": 0,
                }
            )
            continue

        weighted_sum = (city_data["Медиана"] * city_data["Вакансий"]).sum()
        avg_salary = int(weighted_sum / total_vacs)

        valid_mins = city_data[city_data["Мин"] > 0]["Мин"]
        global_min = valid_mins.min() if not valid_mins.empty else 0
        global_max = city_data["Макс"].max()

        hour_rate = int(avg_salary / HOURS_PER_MONTH) if avg_salary > 0 else 0
        shift_rate = int(hour_rate * SHIFT_HOURS)

        merged_list.append(
            {
                "Город": city,
                "Всего вакансий": total_vacs,
                "Средняя ЗП": avg_salary,
                "Мин (Мес)": global_min,
                "Макс (Мес)": global_max,
                "Час (Расчетный)": hour_rate,
                "Смена (Расчетная)": shift_rate,
            }
        )

    return pd.DataFrame(merged_list)


def to_excel(summary_df, details_df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        summary_df.to_excel(writer, index=False, sheet_name='Аналитика')
        if not details_df.empty:
            details_df.to_excel(writer, index=False, sheet_name='Все вакансии')
    return output.getvalue()


def main():
    st.sidebar.title("Аналитика рынка труда")

    profession = st.sidebar.text_input("Профессия", "Разнорабочий")
    cities_str = st.sidebar.text_area("Города", "Москва")
    cities = [c.strip() for c in cities_str.split(',') if c.strip()]

    min_sal = st.sidebar.number_input("Мин. ЗП (мес) для фильтра", 0, step=5000)

    use_hh = st.sidebar.checkbox("Включить HH.ru", value=True)
    use_avito = st.sidebar.checkbox("Включить Avito", value=True)

    if st.sidebar.button("ЗАПУСТИТЬ", type="primary"):
        if not cities:
            st.error("Укажите города!")
            return

        if not use_hh and not use_avito:
            st.error("Выберите хотя бы один источник данных (HH или Avito).")
            return

        raw_df = pd.DataFrame()
        all_details = []

        if use_hh:
            with st.spinner("Сканируем HH.ru..."):
                # Получаем очищенные данные
                df_hh, details_hh = HHParser().fetch(profession, cities, min_sal)
                raw_df = pd.concat([raw_df, df_hh], ignore_index=True)
                all_details.extend(details_hh)

        if use_avito:
            with st.spinner("Сканируем Avito..."):
                # Получаем данные УЖЕ без выбросов
                df_av, details_av = AvitoParser().fetch(profession, cities, min_sal)
                raw_df = pd.concat([raw_df, df_av], ignore_index=True)
                all_details.extend(details_av)

            final_df = merge_data(raw_df)

            # DataFrame с деталями теперь соответствует аналитике
            details_df = pd.DataFrame(all_details)
            if not details_df.empty:
                details_df = details_df.sort_values("Зарплата (мес)", ascending=False)

            st.success("Расчет завершен!")

            tab1, tab2 = st.tabs(["Сводная таблица", "История трендов"])

            with tab1:
                display_df = final_df[final_df["Всего вакансий"] > 0].sort_values("Средняя ЗП", ascending=False)
                st.dataframe(display_df, use_container_width=True)

                if not display_df.empty:
                    col1, col2 = st.columns(2)
                    col1.metric("Всего вакансий", display_df["Всего вакансий"].sum())
                    col2.metric("Средняя ЗП (Мес)", f"{int(display_df['Средняя ЗП'].mean())} ₽")

                    fig = px.bar(
                        display_df,
                        x="Город",
                        y="Средняя ЗП",
                        color="Город",
                        text_auto='.2s',
                        title="Средний доход",
                        color_discrete_sequence=px.colors.qualitative.Prism
                    )
                    st.plotly_chart(fig, use_container_width=True)

                excel_data = to_excel(final_df, details_df)

                st.download_button("Скачать отчет (Excel)",
                                   data=excel_data,
                                   file_name="salary_report_clean.xlsx")


if __name__ == "__main__":
    main()
