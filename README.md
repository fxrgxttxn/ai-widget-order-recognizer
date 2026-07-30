# Document Parsing and Quotation API (Anonymized)

[English version](README.en.md)

Портфельная версия README. Названия интеграций, клиентов и инфраструктуры скрыты.

## Какую задачу решает

Сервис для разбора входящих запросов и вложений: читает документы, извлекает структуру, дополняет данные через AI и отдает результат внешним системам. Дополнительно проект уже обвязан сбором ошибок и observability-стеком.

## Практический эффект после внедрения

- Заменяет ручной разбор документов и вложений автоматизированным AI-конвейером.
- Сокращает время от получения входящего пакета до передачи структурированных данных во внешние системы.
- Повышает надежность эксплуатации за счет наблюдаемости, логирования ошибок и контролируемой обработки сбоев.

## Архитектура

```mermaid
flowchart LR
    A[Incoming request or email] --> B[server_v7.py parser API]
    B --> C[Document readers and extractors]
    B --> D[Async task manager]
    B --> E[main_ai.py retrieval and ranking]
    B --> F[collector_service.py stats and errors]
    D --> G[Task status API]
    C --> H[PDF, DOCX, XLSX and ZIP text]
    E --> I[Product and article candidates]
    F --> J[Loki and Grafana]
```

```mermaid
flowchart TD
    A[Attachment pipeline] --> B[File intake]
    B --> C[Unpack and normalize]
    C --> D[Text extraction]
    D --> E[LLM-based structuring]
    E --> F[Article or product lookup]
    F --> G[Quotation or parsed payload]
    G --> H[External response or export]
    I[Observability pipeline] --> J[collector_service.py]
    J --> K[Batch stats]
    J --> L[Error registry]
```

```mermaid
sequenceDiagram
    actor Client
    participant API as server_v7.py
    participant Reader as document readers
    participant AI as main_ai.py
    participant Collector as collector_service.py

    Client->>API: Create parsing task with attachments
    API->>Collector: Register task and initial state
    API->>Reader: Extract text from files
    Reader-->>API: Return normalized content
    API->>AI: Search and rank candidates
    AI-->>API: Return product matches
    API->>Collector: Store success or error stats
    API-->>Client: Expose task status and final result
```

## Стек

`Python`, `FastAPI`, `httpx`, `pandas`, `PyPDF2`, `python-docx`, `OpenAI`, `Docker`, `Loki`, `Grafana`

## Как запустить

1. Подготовить Docker и Docker Compose.
2. Проверить секреты и адреса в `settings.ini`, `docker-compose.yml` и `server_v7.py`.
3. Запустить стек:

```bash
docker compose up --build
```

4. API будет доступен на `:8000`, observability-стек на `:3000` и `:3100`.
