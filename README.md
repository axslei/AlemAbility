# AlemAbility — AI-рекрутинг без барьеров

AI-платформа для трудоустройства всех, кто сталкивается с барьерами при поиске работы — включая людей с инвалидностью.

## Стек
FastAPI · Groq LLM · Alem STT · AlemLLM · 2GIS API · hh.ru API · SQLite

## Запуск локально
```bash
pip install -r requirements.txt
export GROQ_API_KEY="YOUR_GROQ_API_KEY"
export ALEM_API_KEY="YOUR_ALEM_API_KEY"
export KEY_STT="YOUR_KEY_STT"
export KEY_TEXT="YOUR_KEY_TEXT"
export DG_API_KEY="YOUR_DG_API_KEY"

uvicorn main:app --reload --port 8000

Структура проекта

alemability/
├── main.py # FastAPI backend
├── index.html # Главная страница
├── candidates.html # Страница соискателей
├── employers.html # Страница работодателей
├── assets/
│ └── js/common.js
├── img/
│ └── logo2.png
├── docs/
│ └── business_model.docx
└── README.md