import io
import json
import os
import threading
from datetime import datetime
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st

# --- НАСТРОЙКИ ---
ADMIN_PASSWORD = "04051995nik"
MAX_PER_DATE = 5
DATA_FILE = "vacation_bookings.json"
TZ = ZoneInfo("Europe/Kyiv")

PERSONNEL = [
    "РОГОВ Дмитрій Миколайович",
    "БУГАЄНКО Олексій Олександрович",
    "МИШЕНІН Владислав Юрійович",
    "ШЕВЧИК Роман Андрійович",
    "КОВАЛЕНКО Олександр Григорович",
    "ВАРИВОДА Ігор Олександрович",
    "БЕБЕШКО Микола Миколайович",
    "ШОЛУДЕНКО Володимир Васильович",
    "НЕЧИПОРЕНКО Микола Сергійович",
    "ЄРМАКОВ Герман Вячеславович",
    "ШЕВЕЛЬ Максим Олександрович",
    "ТКАЧУК Вадим Сергійович",
    "БАХІР Сергій Михайлович",
    "СУДАРЄВ Дмитро Олександрович",
    "КОНЬОВШІЙ Дмитро Іштванович",
    "БАГНО Сергій Григорович",
    "ПОНОМАРЬ Григорій Петрович",
    "АНДРЕЙЧЕНКО Сергій Віталійович",
    "ЧОРБА Ігор Олександрович",
    "БОЙЧУН Юрій Олександрович",
    "ТРУШКОВ Дмитро Анатолійович",
    "КУЛЬЧИЦЬКИЙ Сергій Михайлович",
    "УМАНСЬКИЙ Максим Володимирович",
    "ВІННИЧЕНКО Артем Вікторович",
    "КОЛОМІЄЦЬ Андрій Володимирович",
    "КОВАЛЕВСЬКИЙ Євгеній Олександрович",
    "ДУДЯК Євгеній Степанович",
    "ПОПОВ Станіслав Ігорович",
    "ЗІНЧЕНКО Олександр Олександрович",
    "БОКША Олександр Савич",
    "ДОРОШЕНКО Ігор Олександрович",
    "РОГИНСЬКИЙ Костянтин Андрійович",
    "ГУБІН Віталій Віталійович",
    "МУРАВЧИК Андрій Вікторович",
    "БОЙКО Вадим Ігорович",
    "ТКАЧЕНКО Михайло Сергійович",
    "МОЛЧАНОВ Микита Сергійович",
    "МИХАЙЛЕНКО Денис Вікторович",
    "ГОШКІВ Олег Романович",
    "ПАКУЛАЄВ Сергій Іванович",
    "СЕЛІЩОВ Віталій Олегович",
    "ФОМІН Дмитро Олександрович",
    "КУЛІШЕНКО Ярослав Вячеславович",
    "БІЛИЙ Валерій Валерійович",
    "ШКАРУПІЛО Олександр Володимирович",
    "ЗЛАТЄВ Олексій Олександрович",
    "КОТЛЯРЕВСЬКИЙ Руслан Костянтинович",
    "КОШАРСЬКИЙ Дмитро Анатолійович",
    "ПОПОВ Сергій Володимирович",
    "МАЛЮТІН Костянтин Вікторович",
    "ЄМЕЦЬ Андрій Миколайович",
    "ГАБДУЛХАКОВ Микола Сергійович",
    "ГРИШИН Ігор Андрійович",
    "РОГОВИЙ Валерій Анатолійович",
    "КИТАЙГОРОДСЬКИЙ Анатолій Павлович",
    "Д'ЯЧЕНКО Олександр Миколайович",
]

DATES = [
    "01.01.2027",
    "15.01.2027",
    "01.02.2027",
    "15.02.2027",
    "01.03.2027",
    "15.03.2027",
    "01.04.2027",
    "15.04.2027",
    "01.05.2027",
    "15.05.2027",
    "01.06.2027",
    "15.07.2026",
]


@st.cache_resource
def get_file_lock():
    return threading.Lock()


def load_bookings() -> dict:
    if not os.path.exists(DATA_FILE):
        return {}
    try:
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except (json.JSONDecodeError, OSError):
        return {}


def save_bookings(data: dict):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def try_book_vacation(person: str, date_str: str) -> tuple[bool, str]:
    lock = get_file_lock()
    with lock:
        bookings = load_bookings()
        if person in bookings:
            return False, f"Для {person} вже зафіксована дата: {bookings[person]['date']}."

        date_count = sum(1 for item in bookings.values() if item["date"] == date_str)
        if date_count >= MAX_PER_DATE:
            return False, f"На жаль, усі {MAX_PER_DATE} місць на {date_str} щойно зайняли."

        now_str = datetime.now(TZ).strftime("%d.%m.%Y %H:%M:%S")
        bookings[person] = {
            "date": date_str,
            "timestamp": now_str,
        }
        save_bookings(bookings)
        return True, f"Успішно закріплено: {person} → {date_str} (записано {now_str})"


def remove_booking(person: str):
    lock = get_file_lock()
    with lock:
        bookings = load_bookings()
        if person in bookings:
            del bookings[person]
            save_bookings(bookings)


def reset_all_bookings():
    lock = get_file_lock()
    with lock:
        save_bookings({})


def build_excel_bytes(bookings: dict) -> bytes:
    roster_rows = []
    for idx, person in enumerate(PERSONNEL, start=1):
        info = bookings.get(person)
        roster_rows.append({
            "№": idx,
            "ПІБ": person,
            "Статус": "Обрано" if info else "Не обрано",
            "Дата відпустки": info["date"] if info else "",
            "Час запису": info["timestamp"] if info else "",
        })
    df_roster = pd.DataFrame(roster_rows)

    date_rows = []
    for d in DATES:
        assigned = [
            f"{p} ({info['timestamp']})"
            for p, info in bookings.items()
            if info["date"] == d
        ]
        date_rows.append({
            "Дата": d,
            "Зайнято": len(assigned),
            "Вільно": MAX_PER_DATE - len(assigned),
            "Список записаних": "; ".join(assigned) if assigned else "—",
        })
    df_dates = pd.DataFrame(date_rows)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_roster.to_excel(writer, index=False, sheet_name="Графік по людях")
        df_dates.to_excel(writer, index=False, sheet_name="Зведення по датах")

        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            for col in ws.columns:
                max_len = max(len(str(cell.value or "")) for cell in col)
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 65)

    return output.getvalue()


# --- ИНТЕРФЕЙС ---
st.set_page_config(page_title="Графік відпусток", page_icon="📅", layout="wide")

st.markdown(
    """
    <style>
    /* Чёткий контрастный текст на заблокированных (серых) кнопках в любой теме */
    button[disabled] {
        background-color: #cbd5e1 !important;
        border: 1px solid #94a3b8 !important;
        opacity: 1 !important;
        cursor: not-allowed !important;
    }
    button[disabled],
    button[disabled] p,
    button[disabled] span,
    button[disabled] div {
        color: #1e293b !important;
        -webkit-text-fill-color: #1e293b !important;
        font-weight: 500 !important;
    }

    /* Карточка свободной даты — тёмный текст на белом фоне */
    .date-card {
        border: 2px solid #3b82f6 !important;
        border-radius: 10px;
        padding: 12px 14px;
        margin-bottom: 6px;
        background-color: #ffffff !important;
        color: #0f172a !important;
    }
    .date-card-title {
        font-size: 1.15rem;
        font-weight: 700;
        color: #0f172a !important;
    }
    .date-badge-ok {
        margin-top: 4px;
        font-size: 0.95rem;
        font-weight: 600;
        color: #15803d !important;
    }

    /* Карточка полностью занятой даты — тёмный текст на сером фоне */
    .date-card-full {
        border: 2px solid #94a3b8 !important;
        border-radius: 10px;
        padding: 12px 14px;
        margin-bottom: 6px;
        background-color: #cbd5e1 !important;
        color: #1e293b !important;
    }
    .date-card-full .date-card-title {
        color: #1e293b !important;
    }
    .date-badge-full {
        margin-top: 4px;
        font-size: 0.95rem;
        font-weight: 700;
        color: #b91c1c !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

if "selected_person" not in st.session_state:
    st.session_state.selected_person = None
if "selected_date" not in st.session_state:
    st.session_state.selected_date = None

bookings = load_bookings()

# Сбрасываем выбор, если человек уже успел записаться
if st.session_state.selected_person in bookings:
    st.session_state.selected_person = None
    st.session_state.selected_date = None

st.title("📅 Вибір дати відпустки")

booked_count = len(bookings)
total_count = len(PERSONNEL)
m1, m2, m3 = st.columns(3)
m1.metric("Всього у списку", f"{total_count} чол.")
m2.metric("Вже обрали дату", f"{booked_count} чол.")
m3.metric("Ще не обрали", f"{total_count - booked_count} чол.")

st.divider()

# --- КРОК 1: ВЫБОР ФАМИЛИИ ---
st.subheader("1️⃣ Оберіть своє прізвище")
st.caption("Сірим кольором позначені ті, хто вже обрав та затвердив собі дату відпустки (повторний вибір недоступний).")

search_query = st.text_input("🔍 Пошук за прізвищем:", placeholder="Почніть вводити прізвище...")

filtered_personnel = [
    p for p in PERSONNEL
    if search_query.strip().lower() in p.lower()
]

with st.container(height=360, border=True):
    if not filtered_personnel:
        st.info("Прізвище не знайдено. Перевірте правильність написання.")
    else:
        cols = st.columns(2)
        for idx, person in enumerate(filtered_personnel):
            col = cols[idx % 2]
            is_booked = person in bookings
            if is_booked:
                b_info = bookings[person]
                label = f"🔒 {person} — {b_info['date']} (записано {b_info['timestamp']})"
                col.button(
                    label,
                    key=f"person_{person}",
                    disabled=True,
                    use_container_width=True,
                )
            else:
                is_selected = st.session_state.selected_person == person
                label = f"👉 {person}" if is_selected else person
                if col.button(
                    label,
                    key=f"person_{person}",
                    type="primary" if is_selected else "secondary",
                    use_container_width=True,
                ):
                    st.session_state.selected_person = person
                    st.rerun()

if st.session_state.selected_person:
    st.success(f"Обрано: **{st.session_state.selected_person}**. Тепер оберіть вільну дату нижче.")
else:
    st.warning("Спочатку натисніть на своє прізвище у списку вище.")

st.divider()

# --- КРОК 2: СЕТКА ДАТ ---
st.subheader("2️⃣ Оберіть дату відпустки (ліміт — 5 осіб на одну дату)")

date_counts = {d: 0 for d in DATES}
for info in bookings.values():
    d = info["date"]
    if d in date_counts:
        date_counts[d] += 1

grid_cols = st.columns(3)
for idx, date_str in enumerate(DATES):
    col = grid_cols[idx % 3]
    used = date_counts[date_str]
    available = max(0, MAX_PER_DATE - used)
    is_full = available == 0

    with col:
        card_class = "date-card-full" if is_full else "date-card"
        badge_html = (
            '<div class="date-badge-full">🔴 Місць немає (0 з 5)</div>'
            if is_full
            else f'<div class="date-badge-ok">🟢 Доступно місць: {available} з {MAX_PER_DATE}</div>'
        )
        st.markdown(
            f"""
            <div class="{card_class}">
                <div class="date-card-title">📆 {date_str}</div>
                {badge_html}
            </div>
            """,
            unsafe_allow_html=True,
        )

        btn_disabled = is_full or (st.session_state.selected_person is None)
        is_date_selected = st.session_state.selected_date == date_str and not is_full

        btn_text = (
            "Немає місць"
            if is_full
            else ("✅ Обрана дата" if is_date_selected else f"Обрати {date_str}")
        )

        if st.button(
            btn_text,
            key=f"date_btn_{date_str}",
            disabled=btn_disabled,
            type="primary" if is_date_selected else "secondary",
            use_container_width=True,
        ):
            st.session_state.selected_date = date_str
            st.rerun()

# --- ПОДТВЕРЖДЕНИЕ ВЫБОРА ---
if st.session_state.selected_person and st.session_state.selected_date:
    st.divider()
    st.info(
        f"Підтвердіть запис: **{st.session_state.selected_person}** → дата відпустки **{st.session_state.selected_date}**"
    )
    c1, c2 = st.columns([2, 1])
    if c1.button("✅ ПІДТВЕРДИТИ ТА ЗАКРІПИТИ ДАТУ", type="primary", use_container_width=True):
        ok, msg = try_book_vacation(
            st.session_state.selected_person,
            st.session_state.selected_date,
        )
        if ok:
            st.session_state.selected_person = None
            st.session_state.selected_date = None
            st.toast(msg, icon="✅")
            st.rerun()
        else:
            st.error(msg)
            st.session_state.selected_date = None
            st.rerun()

    if c2.button("Скасувати вибір", use_container_width=True):
        st.session_state.selected_person = None
        st.session_state.selected_date = None
        st.rerun()

st.divider()

# --- ПРОСМОТР ТЕКУЩЕЙ ЗАНЯТОСТИ ПО ДАТАМ ---
with st.expander("📋 Переглянути, хто на яку дату вже записався", expanded=False):
    for d in DATES:
        people_on_date = [
            f"{p} *(записано: {info['timestamp']})*"
            for p, info in bookings.items()
            if info["date"] == d
        ]
        free_slots = MAX_PER_DATE - len(people_on_date)
        st.markdown(f"**{d}** — вільно місць: **{free_slots} з {MAX_PER_DATE}**")
        if people_on_date:
            for item in people_on_date:
                st.markdown(f"- {item}")
        else:
            st.caption("Поки що ніхто не записався")

# --- АДМИН-ПАНЕЛЬ ---
with st.expander("🔐 Адмін-панель (завантаження файлу та керування)"):
    pwd = st.text_input("Введіть пароль адміністратора:", type="password", key="admin_pwd_input")
    if pwd == ADMIN_PASSWORD:
        st.success("Доступ дозволено")

        excel_data = build_excel_bytes(bookings)
        file_stamp = datetime.now(TZ).strftime("%Y-%m-%d_%H-%M")

        st.download_button(
            label="📥 Завантажити графік відпусток (Excel .xlsx)",
            data=excel_data,
            file_name=f"grafik_vidpustok_{file_stamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

        st.markdown("---")
        st.markdown("**Керування записами (якщо хтось помилився при виборі):**")
        if bookings:
            person_to_unlock = st.selectbox(
                "Оберіть прізвище для скасування запису:",
                options=list(bookings.keys()),
            )
            if st.button("🔓 Скасувати запис та розблокувати прізвище"):
                remove_booking(person_to_unlock)
                st.success(f"Запис для {person_to_unlock} видалено.")
                st.rerun()

            st.markdown("---")
            if st.checkbox("Підтверджую повне очищення всього графіка"):
                if st.button("🗑️ Очистити всі записи"):
                    reset_all_bookings()
                    st.success("Усі записи очищено.")
                    st.rerun()
        else:
            st.info("Записів поки що немає.")
    elif pwd:
        st.error("Невірний пароль")
