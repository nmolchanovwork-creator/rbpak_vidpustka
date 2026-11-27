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
    /* Контрастный текст на заблокированных (серых) кнопках в любой теме */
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

    /* Индикатор 3 этапов */
    .step-bar {
        display: flex;
        gap: 8px;
        margin-bottom: 16px;
        flex-wrap: wrap;
    }
    .step-pill {
        flex: 1;
        min-width: 140px;
        padding: 10px 12px;
        border-radius: 8px;
        text-align: center;
        font-weight: 600;
        font-size: 0.92rem;
        border: 1px solid #cbd5e1;
        background-color: #f1f5f9 !important;
        color: #475569 !important;
    }
    .step-pill-active {
        background-color: #2563eb !important;
        border-color: #1d4ed8 !important;
        color: #ffffff !important;
    }
    .step-pill-done {
        background-color: #dcfce7 !important;
        border-color: #16a34a !important;
        color: #15803d !important;
    }

    /* Карточка свободной даты */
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

    /* Карточка полностью занятой даты */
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

    /* Карточка финального подтверждения */
    .confirm-box {
        border: 2px solid #2563eb !important;
        border-radius: 12px;
        padding: 18px 20px;
        margin-bottom: 14px;
        background-color: #eff6ff !important;
        color: #0f172a !important;
    }
    .confirm-box div {
        color: #0f172a !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

if "step" not in st.session_state:
    st.session_state.step = 1
if "selected_person" not in st.session_state:
    st.session_state.selected_person = None
if "selected_date" not in st.session_state:
    st.session_state.selected_date = None
if "last_success_msg" not in st.session_state:
    st.session_state.last_success_msg = None

bookings = load_bookings()

# Если выбранного человека уже успели записать — возвращаем на 1-й этап
if st.session_state.selected_person and st.session_state.selected_person in bookings:
    st.session_state.selected_person = None
    st.session_state.selected_date = None
    st.session_state.step = 1

st.title("📅 Вибір дати відпустки")

if st.session_state.last_success_msg:
    st.success(st.session_state.last_success_msg)
    st.session_state.last_success_msg = None

booked_count = len(bookings)
total_count = len(PERSONNEL)
m1, m2, m3 = st.columns(3)
m1.metric("Всього у списку", f"{total_count} чол.")
m2.metric("Вже обрали дату", f"{booked_count} чол.")
m3.metric("Ще не обрали", f"{total_count - booked_count} чол.")

# --- ПАНЕЛЬ ЭТАПОВ ---
step = st.session_state.step
s1_cls = "step-pill step-pill-active" if step == 1 else "step-pill step-pill-done"
s2_cls = (
    "step-pill step-pill-active"
    if step == 2
    else ("step-pill step-pill-done" if step > 2 else "step-pill")
)
s3_cls = "step-pill step-pill-active" if step == 3 else "step-pill"

st.markdown(
    f"""
    <div class="step-bar">
        <div class="{s1_cls}">1️⃣ Вибір прізвища</div>
        <div class="{s2_cls}">2️⃣ Вибір дати</div>
        <div class="{s3_cls}">3️⃣ Підтвердження</div>
    </div>
    """,
    unsafe_allow_html=True,
)

# ==========================================
# ЕТАП 1: ВИБІР ПРІЗВИЩА
# ==========================================
if step == 1:
    st.subheader("Етап 1 з 3. Оберіть своє прізвище")
    st.caption("Сірим кольором позначені ті, хто вже закріпив за собою дату відпустки (повторний вибір недоступний).")

    search_query = st.text_input("🔍 Пошук за прізвищем:", placeholder="Почніть вводити прізвище...")

    filtered_personnel = [
        p for p in PERSONNEL
        if search_query.strip().lower() in p.lower()
    ]

    with st.container(height=420, border=True):
        if not filtered_personnel:
            st.info("Прізвище не знайдено. Перевірте правильність написання.")
        else:
            # Создаём st.columns(2) построчно, чтобы на телефоне порядок не сбивался
            for row_start in range(0, len(filtered_personnel), 2):
                row_cols = st.columns(2)
                for offset in range(2):
                    idx = row_start + offset
                    if idx >= len(filtered_personnel):
                        break
                    person = filtered_personnel[idx]
                    col = row_cols[offset]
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
                        if col.button(
                            person,
                            key=f"person_{person}",
                            use_container_width=True,
                        ):
                            st.session_state.selected_person = person
                            st.session_state.selected_date = None
                            st.session_state.step = 2
                            st.rerun()

# ==========================================
# ЕТАП 2: ВИБІР ДОСТУПНОЇ ДАТИ
# ==========================================
elif step == 2:
    st.subheader("Етап 2 з 3. Оберіть доступну дату відпустки")

    top_info_col, back_btn_col = st.columns([3, 1])
    top_info_col.info(f"Обрано: **{st.session_state.selected_person}**")
    if back_btn_col.button("⬅️ Змінити прізвище", use_container_width=True):
        st.session_state.selected_person = None
        st.session_state.selected_date = None
        st.session_state.step = 1
        st.rerun()

    st.caption("Ліміт — 5 осіб на одну дату. Дати йдуть строго по порядку.")

    date_counts = {d: 0 for d in DATES}
    for info in bookings.values():
        d = info["date"]
        if d in date_counts:
            date_counts[d] += 1

    # Создаём st.columns(3) построчно — на телефоне даты идут строго по порядку
    for row_start in range(0, len(DATES), 3):
        row_cols = st.columns(3)
        for offset in range(3):
            idx = row_start + offset
            if idx >= len(DATES):
                break
            date_str = DATES[idx]
            col = row_cols[offset]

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

                btn_text = "Немає місць" if is_full else f"Обрати {date_str}"
                if st.button(
                    btn_text,
                    key=f"date_btn_{date_str}",
                    disabled=is_full,
                    use_container_width=True,
                ):
                    st.session_state.selected_date = date_str
                    st.session_state.step = 3
                    st.rerun()

# ==========================================
# ЕТАП 3: ПІДТВЕРДЖЕННЯ
# ==========================================
elif step == 3:
    st.subheader("Етап 3 з 3. Підтвердження вибору")

    selected_person = st.session_state.selected_person
    selected_date = st.session_state.selected_date

    # Проверяем, не заняли ли последнее место, пока человек переходил на этап 3
    used_now = sum(1 for item in bookings.values() if item["date"] == selected_date)
    if used_now >= MAX_PER_DATE:
        st.error(f"На жаль, усі {MAX_PER_DATE} місць на {selected_date} щойно зайняли. Оберіть іншу дату.")
        st.session_state.selected_date = None
        st.session_state.step = 2
        st.rerun()

    free_now = MAX_PER_DATE - used_now

    st.markdown(
        f"""
        <div class="confirm-box">
            <div style="font-size: 1.05rem; margin-bottom: 8px;">Перевірте дані перед закріпленням:</div>
            <div style="font-size: 1.2rem; font-weight: 700; margin-bottom: 6px;">👤 {selected_person}</div>
            <div style="font-size: 1.2rem; font-weight: 700; margin-bottom: 6px;">📆 Дата відпустки: {selected_date}</div>
            <div style="font-size: 0.95rem;">Залишилось місць на цю дату: <b>{free_now} з {MAX_PER_DATE}</b></div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.warning("Після натискання кнопки підтвердження змінити дату самостійно буде неможливо.")

    c1, c2 = st.columns([2, 1])
    if c1.button("✅ ПІДТВЕРДИТИ ТА ЗАКРІПИТИ ДАТУ", type="primary", use_container_width=True):
        ok, msg = try_book_vacation(selected_person, selected_date)
        if ok:
            st.session_state.last_success_msg = msg
            st.session_state.selected_person = None
            st.session_state.selected_date = None
            st.session_state.step = 1
            st.rerun()
        else:
            st.error(msg)
            st.session_state.selected_date = None
            st.session_state.step = 2
            st.rerun()

    if c2.button("⬅️ Обрати іншу дату", use_container_width=True):
        st.session_state.selected_date = None
        st.session_state.step = 2
        st.rerun()

st.divider()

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
