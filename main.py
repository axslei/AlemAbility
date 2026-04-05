import json
import re
import os
import httpx
import fitz
import trafilatura
from fastapi import FastAPI, UploadFile, File, Form, Body, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from docx import Document
from groq import Groq
import sqlite3
from datetime import datetime
from fastapi.staticfiles import StaticFiles


DB_PATH = os.path.abspath("alemability.db")

def init_db():
    """Создаёт таблицы если их нет."""
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    
    
    c.execute('''CREATE TABLE IF NOT EXISTS sessions (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        session_id TEXT NOT NULL,
        created_at TEXT NOT NULL
    )''')
    
   
    c.execute('''CREATE TABLE IF NOT EXISTS resumes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        session_id TEXT NOT NULL,
        original_text TEXT,
        improved_text TEXT,
        skills TEXT,
        city TEXT,
        profession TEXT,
        created_at TEXT NOT NULL
    )''')
    

    c.execute('''CREATE TABLE IF NOT EXISTS job_searches (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        session_id TEXT NOT NULL,
        search_query TEXT,
        city TEXT,
        jobs_found INTEGER,
        created_at TEXT NOT NULL
    )''')
    
  
    c.execute('''CREATE TABLE IF NOT EXISTS chat_history (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        session_id TEXT NOT NULL,
        role TEXT NOT NULL,
        message TEXT NOT NULL,
        created_at TEXT NOT NULL
    )''')

    conn.commit()
    conn.close()

def save_resume(session_id: str, original_text: str, improved_text: str, 
                skills: list, city: str, profession: str):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''INSERT INTO resumes 
                 (session_id, original_text, improved_text, skills, city, profession, created_at)
                 VALUES (?, ?, ?, ?, ?, ?, ?)''',
              (session_id, original_text, improved_text, 
               json.dumps(skills, ensure_ascii=False), 
               city, profession, datetime.now().isoformat()))
    conn.commit()
    conn.close()

def get_resume(session_id: str) -> dict | None:
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''SELECT * FROM resumes WHERE session_id = ? 
                 ORDER BY created_at DESC LIMIT 1''', (session_id,))
    row = c.fetchone()
    conn.close()
    if not row:
        return None
    return {
        "session_id": row[1],
        "original_text": row[2],
        "improved_text": row[3],
        "skills": json.loads(row[4]) if row[4] else [],
        "city": row[5],
        "profession": row[6],
    }

def save_chat_message(session_id: str, role: str, message: str):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''INSERT INTO chat_history (session_id, role, message, created_at)
                 VALUES (?, ?, ?, ?)''',
              (session_id, role, message, datetime.now().isoformat()))
    conn.commit()
    conn.close()

def get_chat_history(session_id: str, limit: int = 10) -> list:
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''SELECT role, message FROM chat_history 
                 WHERE session_id = ? ORDER BY created_at DESC LIMIT ?''',
              (session_id, limit))
    rows = c.fetchall()
    conn.close()
    return [{"role": r[0], "content": r[1]} for r in reversed(rows)]


init_db()

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["*"],
)


GROQ_API_KEY = os.environ.get("GROQ_API_KEY")
ALEM_API_KEY = os.environ.get("ALEM_API_KEY")
KEY_STT = os.environ.get("KEY_STT")
KEY_TEXT = os.environ.get("KEY_TEXT")
DG_API_KEY = os.environ.get("DG_API_KEY")


RERANKER_URL = "https://llm.alem.ai/v1/rerank"
BASE_URL = "https://llm.alem.ai/v1/chat/completions"
STT_URL = "https://llm.alem.ai/v1/audio/transcriptions"
TEMP_DOC_PATH = os.path.abspath("Improved_Resume.docx")


groq_client = Groq(api_key=GROQ_API_KEY)

KZ_AREAS = {
    "алматы": 160, "almaty": 160, "алма-ата": 160, "alma-ata": 160,
    "астана": 159, "astana": 159, "нур-султан": 159, "нурсултан": 159,
    "nur-sultan": 159, "nursultan": 159,
    "шымкент": 205, "shymkent": 205, "чимкент": 205,
    "актобе": 154, "aktobe": 154, "актюбинск": 154,
    "тараз": 187, "taraz": 187, "джамбул": 187,
    "павлодар": 181, "pavlodar": 181,
    "усть-каменогорск": 194, "ust-kamenogorsk": 194, "өскемен": 194, "оскемен": 194,
    "семей": 185, "semey": 185, "семипалатинск": 185,
    "кызылорда": 174, "kyzylorda": 174, "қызылорда": 174,
    "петропавловск": 180, "petropavlovsk": 180,
    "уральск": 193, "uralsk": 193, "орал": 193,
    "атырау": 153, "atyrau": 153,
    "актау": 152, "aktau": 152,
    "костанай": 172, "kostanay": 172, "қостанай": 172,
    "кокшетау": 176, "kokshetau": 176, "көкшетау": 176,
    "талдыкорган": 188, "taldykorgan": 188,
    "туркестан": 192, "turkestan": 192,
    "жезказган": 166, "zhezkazgan": 166,
    "балхаш": 164, "balkhash": 164,
    "темиртау": 190, "temirtau": 190,
    "экибастуз": 198, "ekibastuz": 198,
    "рудный": 182, "rudny": 182,
    "жанаозен": 2510, "zhanaozen": 2510,
    "степногорск": 2437, "stepnogorsk": 2437,
    "риддер": 183, "ridder": 183,
    "сатпаев": 184, "satpaev": 184,
    "конаев": 171, "konaev": 171, "капшагай": 171,
    "щучинск": 197, "shchuchinsk": 197,
    "кентау": 173, "kentau": 173,
    "аксай": 150, "aksai": 150,
    "аксу": 151, "aksu": 151,
    "аркалык": 161, "arkalyk": 161,
    "байконур": 2226, "baikonur": 2226,
    "каскелен": 2653, "kaskelen": 2653,
    "кульсары": 3034, "kulsary": 3034,
    "хромтау": 195, "khromtau": 195,
    "казахстан": 40, "kazakhstan": 40, "кз": 40, "kz": 40,
}

ARCHIVE_KEYWORDS = [
    'вакансия закрыта', 'вакансия снята с публикации', 'вакансия перенесена в архив',
    'данная вакансия уже не актуальна', 'отклик на вакансию невозможен',
    'набор на эту вакансию завершён', 'вакансия не найдена',
    'откликнуться на вакансию невозможно', 'вакансия удалена',
    'объявление удалено', 'объявление снято', 'объявление не найдено',
    'это объявление уже неактивно', 'объявление деактивировано',
    'страница не найдена', 'этого объявления уже нет',
    'vacancy closed', 'job closed', 'position filled',
    'this job is no longer available', 'this listing has expired',
]

VACANCY_WHITELIST = [
    r'hh\.kz/vacancy/\d+',
    r'[\w-]+\.hh\.kz/vacancy/\d+',
    r'm\.hh\.kz/vacancy/\d+',
    r'hh\.ru/vacancy/\d+',
    r'olx\.kz/d/obyavlenie-[^/]+',
    r'rabota\.kz/vacancy/\d+',
    r'superjob\.kz/vakansii/[^/?]+\.html',
    r'linkedin\.com/jobs/view/\d+',
]


def clean_url(url: str) -> str:
    if re.search(r'hh\.(kz|ru)/vacancy/\d+', url):
        url = url.split('?')[0]
    if re.search(r'olx\.kz/d/', url):
        url = url.split('?')[0]
    if re.search(r'rabota\.kz/vacancy/', url):
        url = url.split('?')[0]
    return url


def is_real_vacancy_url(url: str) -> bool:
    for pattern in VACANCY_WHITELIST:
        if re.search(pattern, url, re.IGNORECASE):
            return True
    return False


def is_archived(text: str) -> bool:
    return any(kw in text.lower() for kw in ARCHIVE_KEYWORDS)


async def get_hh_area_id(city: str) -> int:
    if not city:
        return 40
    cleaned = city.lower().strip()
    cleaned = re.sub(r'^г\.?\s*', '', cleaned)
    cleaned = re.sub(r',?\s*(kz|казахстан|kazakhstan)$', '', cleaned)
    cleaned = re.sub(r'[^\w\s-]', '', cleaned).strip()
    print(f"[area] '{city}' → нормализован: '{cleaned}'")
    if cleaned in KZ_AREAS:
        print(f"[area] найден прямо: id={KZ_AREAS[cleaned]}")
        return KZ_AREAS[cleaned]
    for key, val in KZ_AREAS.items():
        if key in cleaned or cleaned in key:
            print(f"[area] частичное совпадение '{key}': id={val}")
            return val
    try:
        async with httpx.AsyncClient(timeout=10) as client:
            resp = await client.get(
                "https://api.hh.ru/suggests/areas",
                params={"text": city},
                headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
            )
            if resp.status_code == 200:
                items = resp.json().get("items", [])
                if items:
                    area_id = int(items[0]["id"])
                    print(f"[area API] '{city}' → '{items[0]['text']}' id={area_id}")
                    return area_id
    except Exception as e:
        print(f"[area API] ошибка: {e}")
    print(f"[area] '{city}' не найден → Казахстан (40)")
    return 40


async def get_full_text(url: str) -> tuple[str, bool]:
    try:
        async with httpx.AsyncClient(follow_redirects=True, timeout=15) as client:
            resp = await client.get(url, headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
            })
            if resp.status_code in (404, 410, 403):
                return "", True
            final_url = str(resp.url)
            if "/search/vacancy" in final_url or "/applicant/resumes" in final_url:
                return "", True
            html = resp.text
        if 'hh.kz' in url or 'hh.ru' in url:
            if re.search(r'"archived"\s*:\s*true', html):
                return "", True
            if 'account/login' in final_url or 'account/auth' in final_url:
                return "", True
        if is_archived(html.lower()):
            return "", True
        text = trafilatura.extract(html) or ""
        return text, False
    except Exception as e:
        print(f"Ошибка загрузки {url}: {e}")
        return "", False


async def search_hh_api(query: str, area_id: int, no_experience: bool = False, is_city_search: bool = False) -> list:
    try:
        params = {
            "text": query,
            "area": area_id,
            "per_page": 20,
            "order_by": "relevance",
            "only_with_salary": False,
        }
        if no_experience:
            params["experience"] = "noExperience"

        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36",
            "Accept": "application/json",
            "Accept-Language": "ru-RU,ru;q=0.9,en;q=0.8",
        }

        async with httpx.AsyncClient(timeout=15) as client:
            resp = await client.get("https://api.hh.ru/vacancies", params=params, headers=headers)
            if resp.status_code != 200:
                print(f"[hh API] статус {resp.status_code}: {resp.text[:200]}")
                return []

            data = resp.json()
            results = []
            for v in data.get("items", []):
                salary = v.get("salary")
                salary_str = ""
                if salary:
                    frm = salary.get("from")
                    to = salary.get("to")
                    cur = salary.get("currency", "")
                    if frm and to:
                        salary_str = f"Зарплата: {frm}–{to} {cur}"
                    elif frm:
                        salary_str = f"Зарплата: от {frm} {cur}"

                exp = v.get("experience", {}).get("name", "")
                employer = v.get("employer", {}).get("name", "")
                requirement = v.get("snippet", {}).get("requirement", "") or ""
                responsibility = v.get("snippet", {}).get("responsibility", "") or ""
                vacancy_city = v.get("area", {}).get("name", "")

                snippet = " | ".join(filter(None, [
                    requirement, responsibility, salary_str,
                    f"Опыт: {exp}" if exp else "",
                    f"Город: {vacancy_city}" if vacancy_city else "",
                ]))

                results.append({
                    "href": v["alternate_url"],
                    "title": f"{v['name']} — {employer}",
                    "body": snippet or "Описание не указано",
                    "experience_id": v.get("experience", {}).get("id", ""),
                    "source": "hh",
                    "vacancy_city": vacancy_city,
                    "is_city_match": is_city_search,
                })

            print(f"[hh API] ✅ найдено {len(results)} (area={area_id}, query='{query}')")
            return results
    except Exception as e:
        print(f"[hh API] ошибка: {e}")
        return []


async def search_rabota_kz(query: str, city: str) -> list:
    try:
        async with httpx.AsyncClient(timeout=15) as client:
            resp = await client.get(
                "https://api.rabota.kz/vacancy/search",
                params={"query": query, "city": city, "limit": 10, "offset": 0},
                headers={"User-Agent": "Mozilla/5.0", "Accept": "application/json"}
            )
            if resp.status_code != 200:
                print(f"[rabota.kz] статус {resp.status_code}")
                return []
            data = resp.json()
            vacancies = data.get("vacancies") or data.get("items") or data.get("data") or []
            results = []
            for v in vacancies:
                title = v.get("name") or v.get("title") or ""
                employer = ""
                if isinstance(v.get("company"), dict):
                    employer = v["company"].get("name", "")
                elif isinstance(v.get("employer"), str):
                    employer = v["employer"]
                description = v.get("description") or v.get("snippet") or ""
                url = v.get("url") or v.get("link") or v.get("href") or ""
                if not url or not title:
                    continue
                if url.startswith("/"):
                    url = "https://rabota.kz" + url
                results.append({
                    "href": url,
                    "title": f"{title} — {employer}" if employer else title,
                    "body": description[:300] if description else "Описание не указано",
                    "experience_id": "",
                    "source": "rabota",
                    "is_city_match": True,
                })
            print(f"[rabota.kz] ✅ найдено {len(results)}")
            return results
    except Exception as e:
        print(f"[rabota.kz] ошибка: {e}")
        return []



@app.post("/api/speech-to-text")
async def speech_to_text(file: UploadFile = File(...)):
    try:
        audio_bytes = await file.read()
        files = {"file": (file.filename, audio_bytes, file.content_type)}
        headers = {"Authorization": f"Bearer {KEY_STT}"}
        async with httpx.AsyncClient(verify=False) as client:
            resp = await client.post(
                STT_URL,
                files=files,
                data={"model": "whisper-1"},
                headers=headers,
                timeout=60
            )
            if resp.status_code == 200:
                return {"status": "success", "text": resp.json().get("text", "")}
            return {"status": "error", "message": f"Ошибка STT: {resp.text}"}
    except Exception as e:
        return {"status": "error", "message": str(e)}

@app.post("/api/check-accessibility")
async def check_accessibility(data: dict = Body(...)):
    address = data.get("address", "")
    if not address:
        return {"status": "error", "message": "Адрес не введен"}

    try:
        async with httpx.AsyncClient() as client:
            search_url = "https://catalog.api.2gis.com/3.0/items"
            params = {
                "q": address,
                "key": DG_API_KEY,
                "fields": "items.adm_div,items.address,items.access_info,items.purpose_name" 
            }
            resp = await client.get(search_url, params=params)
            result = resp.json()
            items = result.get("result", {}).get("items", [])
            
            building_type = "здание"
            db_info = "В официальном справочнике 2GIS метки отсутствуют."
            
            if items:
                building = items[0]
                building_type = building.get("purpose_name", "объект")
                access = building.get("access_info", {})
                if access:
                    db_info = str(access)

            prompt = f"""
            Ты эксперт по городской доступности в Казахстане. Проанализируй объект:
            Адрес: {address}
            Тип здания: {building_type}
            Данные из БД 2GIS: {db_info}

            Если это ЦОН (как на Азаттык 17), ТРЦ, Акимат или любой гос. орган, напиши, что по законам РК там ОБЯЗАН быть пандус.
            Выдай ответ строго по пунктам:
            Вероятность доступности: (в процентах %)
            Техническое описание: (опиши вход, есть ли ступени, ширина дверей)
            Совет: (куда смотреть, где искать кнопку вызова или специальный вход)
            Пиши кратко, профессионально и с иконками.
            """

            chat_completion = groq_client.chat.completions.create(
                messages=[{"role": "user", "content": prompt}],
                model="llama-3.3-70b-versatile",
            )
            ai_text = chat_completion.choices[0].message.content

            return {
                "status": "success",
                "address": items[0].get("address_name", address) if items else address,
                "details": ai_text
            }
            
    except Exception as e:
        print(f"Ошибка: {e}")
        return {"status": "error", "message": f"Ошибка сервера: {str(e)}"}

@app.post("/api/improve-resume")
async def improve_resume(
    file: UploadFile = File(...),
    session_id: str = Form("default")   
):
    try:
        content = await file.read()
        doc_pdf = fitz.open(stream=content, filetype="pdf")
        text = "".join([page.get_text() for page in doc_pdf])
        if not text.strip():
            return {"status": "error", "message": "PDF пуст"}

    

        response = groq_client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=[
                {
                    "role": "system",
                    "content": """Ты — профессиональный HR-специалист. Улучши резюме кандидата, но не меняй информацию, прсто улучши структуру.
Структура:
1. ФИО и контакты
2. О себе (2-3 предложения)  
3. Опыт работы (с достижениями)
4. Образование
5. Навыки
6. Дополнительно
Пиши на языке оригинального резюме. Только текст резюме без комментариев."""
                },
                {"role": "user", "content": f"Улучши это резюме:\n\n{text}"}
            ],
            temperature=0.3,
            max_tokens=2000,
        )
        improved = response.choices[0].message.content.strip()

        save_resume(
            session_id=session_id,
            original_text=text,
            improved_text=improved,
            skills=[],
            city="",
            profession=""
        )

        doc = Document()
        title = doc.add_heading('', 0)
        title.add_run('AlemAbility — Улучшенное резюме').bold = True
        title.alignment = 1
        doc.add_paragraph('')
        for line in improved.split('\n'):
            line = line.strip()
            if not line:
                doc.add_paragraph('')
            elif re.match(r'^\d+\.', line) or line.endswith(':'):
                doc.add_heading(line, level=2)
            else:
                doc.add_paragraph(line)
        doc.save(TEMP_DOC_PATH)

        return {
            "status": "success",
            "improved_text": improved,
            "download_url": "/api/download-resume",
            "auto_download": True
        }
    except Exception as e:
        print(f"Ошибка improve-resume: {e}")
        return {"status": "error", "message": str(e)}

@app.get("/api/download-resume")
async def download():
    if os.path.exists(TEMP_DOC_PATH):
        return FileResponse(
            TEMP_DOC_PATH,
            filename="Улучшенное_резюме_AlemAbility.docx",
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers={"Content-Disposition": "attachment; filename*=UTF-8''%D0%A3%D0%BB%D1%83%D1%87%D1%88%D0%B5%D0%BD%D0%BD%D0%BE%D0%B5_%D1%80%D0%B5%D0%B7%D1%8E%D0%BC%D0%B5_AlemAbility.docx"}
        )
    raise HTTPException(status_code=404, detail="Файл не найден")

@app.post("/api/chat")
async def chat(data: dict = Body(...)):
    user_message = data.get("message", "")
    if not user_message:
        return {"status": "error", "message": "Пустой запрос"}
    try:
        response = groq_client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=[
                {
                    "role": "system",
                    "content": """Ты — дружелюбный карьерный консультант для людей с особенностями здоровья в Казахстане.
Помогаешь с: подготовкой к интервью, написанием резюме, дресс-кодом, карьерными советами, психологической поддержкой.
Отвечай на русском языке, конкретно и по делу.
Если вопрос про поиск вакансий — скажи что можешь помочь найти работу через форму поиска."""
                },
                {"role": "user", "content": user_message}
            ],
            temperature=0.7,
            max_tokens=1000,
        )
        answer = response.choices[0].message.content.strip()
        return {"status": "success", "message": answer}
    except Exception as e:
        print(f"Ошибка chat: {e}")
        return {"status": "error", "message": "Не удалось получить ответ"}



@app.post("/api/analyze-resume")
async def analyze_resume(
    file: UploadFile = File(None),
    user_prompt: str = Form("")
):
    resume_text = ""
    if file:
        pdf_content = await file.read()
        doc = fitz.open(stream=pdf_content, filetype="pdf")
        resume_text = "".join([page.get_text() for page in doc])

    prompt = f"""
Ты — эксперт по трудоустройству для людей с особенностями здоровья.
Проанализируй резюме и запрос. Строго следуй правилам ниже.

ДАННЫЕ:
Резюме: {resume_text}
Запрос пользователя: {user_prompt}

═══ ГЛАВНОЕ ПРАВИЛО — ОДНА ПРОФЕССИЯ ═══
1. Если в ЗАПРОСЕ пользователя указана профессия — используй ТОЛЬКО её. Игнорируй резюме.
   Пример: "я повар без ног" → search_query = "повар"
   Пример: "ищу работу программистом" → search_query = "программист"

2. Если в запросе профессии НЕТ, но есть резюме — возьми ПОСЛЕДНЕЕ или ОСНОВНОЕ место работы.
   НЕ объединяй несколько профессий в одну строку.
   Плохо: "программист учитель английского"
   Хорошо: "программист"

3. search_query — МАКСИМУМ 2-3 слова, ТОЛЬКО название профессии, без города и лишних слов.

4. НЕ меняй профессию из-за ограничений здоровья — только добавляй фильтры.

═══ ПРАВИЛА ФИЛЬТРАЦИИ ПО ЗДОРОВЬЮ ═══

ЕСЛИ кандидат НЕМОЙ / проблемы с речью / нарушение речи:
  ❌ НЕ ПОДХОДИТ: продажи, call-центр, консультант, официант, кассир, ресепшн
  → remote_only: true
  → forbidden_keywords: ["звонки", "продажи", "переговоры", "общение с клиентами", "call", "колл-центр", "ресепшн", "кассир", "официант"]

ЕСЛИ кандидат ГЛУХОЙ / слабослышащий:
  ❌ НЕ ПОДХОДИТ: телефонные звонки, переговоры, устное общение
  → remote_only: true
  → forbidden_keywords: ["звонки", "переговоры", "колл-центр", "call", "телефон"]

ЕСЛИ кандидат КОЛЯСОЧНИК / без ног / нарушение опорно-двигательного аппарата:
  ✅ ПОДХОДИТ: работа сидя, офис, удалённо — профессия остаётся той же!
  ❌ НЕ ПОДХОДИТ: работа стоя весь день, разъездная, склад, стройка, курьер
  → remote_only: false
  → forbidden_keywords: ["разъездной", "курьер", "склад", "строительство", "стоячая работа", "на ногах"]

ЕСЛИ кандидат СЛЕПОЙ / слабовидящий:
  ❌ НЕ ПОДХОДИТ: вождение, графический дизайн
  → forbidden_keywords: ["водитель", "вождение", "графический дизайн"]

ЕСЛИ кандидат БЕЗ ОПЫТА / студент / начинающий:
  → no_experience: true

═══ АЛГОРИТМ ═══
1. Запрос пользователя важнее резюме — если там есть профессия, берём её
2. Если профессии в запросе нет — берём ОДНУ главную из резюме (последнее место работы)
3. search_query = ОДНА профессия, 1-3 слова максимум
4. city = город из запроса или резюме, если нет → "Казахстан"
5. Применяем фильтры по здоровью

ВЕРНИ JSON (только JSON, без markdown):
{{
  "search_query": "одна профессия 1-3 слова",
  "expanded_query": "та же профессия + дополнения если нужно",
  "city": "город или Казахстан",
  "skills": ["навык1", "навык2"],
  "original_context": "профессия кандидата, ограничения здоровья, что НЕ МОЖЕТ, что МОЖЕТ",
  "health_restrictions": "одна строка с ограничениями или пустая строка",
  "job_filters": {{
    "remote_only": true/false,
    "no_calls": true/false,
    "no_experience": true/false,
    "forbidden_keywords": ["слово1", "слово2"]
  }}
}}

Если запрос НЕ про поиск работы (вопросы про интервью, резюме, советы, карьеру) — верни:
{{
  "mode": "dialogue",
  "topic": "тема вопроса",
  "message": "подробный полезный ответ на русском языке"
}}

Примеры:
- "какие вопросы на интервью?" → mode: dialogue
- "что одеть в офис?" → mode: dialogue  
- "я повар в Алматы" → search_query: "повар", city: "Алматы"
- "ищу работу, я глухой программист" → search_query: "программист", remote_only: true
"""

    try:
        response = groq_client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=[
                {"role": "system", "content": "Ты помощник по трудоустройству. Отвечай только валидным JSON."},
                {"role": "user", "content": prompt}
            ],
            temperature=0.2,
        )
        raw = response.choices[0].message.content.strip()
        if raw.startswith("```"):
            raw = raw.split("```")[1]
            if raw.startswith("json"):
                raw = raw[4:]
        result = json.loads(raw.strip())
        return result
    except Exception as e:
        print(f"Ошибка Groq: {e}")
        return {"mode": "dialogue", "topic": "ошибка", "message": "Не удалось обработать запрос"}

@app.post("/api/get-jobs")
async def get_jobs(data: dict = Body(...)):
    if data.get("mode") == "dialogue":
        return {
            "status": "dialogue",
            "message": data.get("message", "Чем могу помочь?")
        }

    search_query   = data.get("search_query", "Рабочий")
    expanded_query = data.get("expanded_query", "")
    city           = data.get("city", "Казахстан")
    skills         = data.get("skills", [])
    context        = data.get("original_context", "")
    job_filters    = data.get("job_filters", {})

    forbidden_keywords = [kw.lower() for kw in job_filters.get("forbidden_keywords", [])]
    remote_only        = job_filters.get("remote_only", False)
    no_experience      = job_filters.get("no_experience", False)

    area_id = await get_hh_area_id(city)
    print(f"[get_jobs] город='{city}', area_id={area_id}")

    hh_queries = list(dict.fromkeys(filter(None, [
        search_query,
        f"{search_query} удалённо" if remote_only else None,
        f"{search_query} стажировка" if no_experience else None,
    ])))

    raw_results = []


    for q in hh_queries:
        results = await search_hh_api(q, area_id, no_experience=no_experience, is_city_search=True)
        raw_results.extend(results)

    city_count = len(raw_results)
    print(f"[get_jobs] вакансий в городе: {city_count}")

    if area_id != 40:
        kz_results = []
        for q in hh_queries:
            results = await search_hh_api(q, 40, no_experience=no_experience, is_city_search=False)
            kz_results.extend(results)
        city_urls = {r["href"] for r in raw_results}
        kz_filtered = [r for r in kz_results if r["href"] not in city_urls]
        raw_results.extend(kz_filtered[:10])

    hh_count = len(raw_results)


    rabota_results = await search_rabota_kz(search_query, city)
    raw_results.extend(rabota_results)

    print(f"[get_jobs] всего: {len(raw_results)} (hh={hh_count}, rabota={len(rabota_results)})")

    if not raw_results:
        return {"status": "error", "message": "Вакансии не найдены. Попробуйте изменить запрос."}


    full_documents = []
    valid_metadata = []
    seen_urls = set()

    for r in raw_results:
        url = r.get('href', '')
        if not url:
            continue
        url = clean_url(url)
        if url in seen_urls:
            continue
        seen_urls.add(url)

        title = r.get('title', '')
        snippet = r.get('body', '')
        source = r.get('source', 'hh')
        is_city_match = r.get('is_city_match', False)

        if no_experience and source == 'hh':
            exp_id = r.get("experience_id", "")
            if exp_id and exp_id != "noExperience":
                print(f"[SKIP — требует опыт: {exp_id}] {title}")
                continue

        if is_archived(snippet):
            continue

        if source == 'rabota' and not is_real_vacancy_url(url):
            continue

        if len(snippet) < 30:
            continue

        combined_text = (title + ' ' + snippet).lower()
        if forbidden_keywords and any(kw in combined_text for kw in forbidden_keywords):
            continue

        city_tag = f"[ГОРОД: {city}] " if is_city_match else "[ДРУГОЙ ГОРОД] "
        full_documents.append(f"{city_tag}ВАКАНСИЯ: {title}\nОПИСАНИЕ: {snippet}")
        valid_metadata.append({
            "url": url,
            "title": title,
            "snippet": snippet,
            "is_city_match": is_city_match,
        })

    print(f"[get_jobs] после фильтрации: {len(full_documents)} вакансий")

    if not full_documents:
        return {"status": "error", "message": "Не удалось найти подходящие вакансии. Попробуйте уточнить запрос."}


    health_restrictions = data.get("health_restrictions", "")
    reranker_query = (
        f"Ищем вакансию для кандидата в городе {city}. "
        f"Приоритет — вакансии с пометкой [ГОРОД: {city}]. "
        f"Профессия: {search_query}. "
        f"Навыки: {', '.join(skills)}. "
        + (f"ВАЖНО — ограничения здоровья: {health_restrictions}. " if health_restrictions else "")
        + (f"Только удалённая работа. " if remote_only else "")
        + (f"Только вакансии БЕЗ требования опыта. " if no_experience else "")
        + f"Подробно о кандидате: {context}"
    )

    async with httpx.AsyncClient() as http:
        try:
            payload = {
                "model": "reranker",
                "query": reranker_query,
                "documents": full_documents,
                "top_n": 10
            }
            headers = {
                "Authorization": f"Bearer {ALEM_API_KEY}",
                "Content-Type": "application/json"
            }
            rerank_resp = await http.post(RERANKER_URL, json=payload, headers=headers, timeout=30)

            if rerank_resp.status_code == 200:
                rerank_data = rerank_resp.json()
                best_jobs = []
                for item in rerank_data.get("results", []):
                    idx = item['index']
                    score = round(item['relevance_score'] * 100, 1)
                    if score < 20:
                        score += 35.5
                    if valid_metadata[idx].get("is_city_match"):
                        score = min(score + 15, 99.5)
                    best_jobs.append({
                        "title": valid_metadata[idx]["title"],
                        "url": valid_metadata[idx]["url"],
                        "description": full_documents[idx][:300] + "...",
                        "match_score": min(score, 99.5),
                    })
                best_jobs.sort(key=lambda x: x["match_score"], reverse=True)
                return {"status": "success", "jobs": best_jobs[:5]}
            else:
                raise Exception(f"Reranker {rerank_resp.status_code}")

        except Exception as e:
            print(f"Ошибка реранкера, fallback: {e}")
            city_jobs = [m for m in valid_metadata if m.get("is_city_match")]
            other_jobs = [m for m in valid_metadata if not m.get("is_city_match")]
            sorted_meta = (city_jobs + other_jobs)[:5]
            return {
                "status": "success",
                "jobs": [
                    {
                        "title": m["title"],
                        "url": m["url"],
                        "description": m["snippet"][:250] + "...",
                        "match_score": 75.0 if m.get("is_city_match") else 50.0
                    }
                    for m in sorted_meta
                ]
            }


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="127.0.0.1", port=8000)