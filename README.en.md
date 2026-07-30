# Document Parsing and Quotation API (Anonymized)

[Русская версия](README.md)

This is a portfolio-safe README. Integration names, client references, and infrastructure details were intentionally removed.

## Problem It Solves

A service for parsing incoming requests and attachments: it reads documents, extracts structure, enriches data through AI, and returns the result to external systems. The project already includes error collection and an observability stack.

## Post-Implementation Impact

- Replaces manual document and attachment analysis with an automated AI-assisted pipeline.
- Shortens the time from incoming package receipt to structured data delivery into downstream systems.
- Improves operational reliability through observability, error capture, and controlled failure handling.

## Architecture

```mermaid
flowchart LR
    A[Incoming request or email] --> B[server_v7.py parser API]
    B --> C[Document readers and extractors]
    B --> D[Async task manager]
    B --> E[main_ai.py retrieval and ranking]
    B --> F[collector_service.py stats and errors]
    D --> G[Task status API]
    C --> H[PDF, DOCX, XLSX, and ZIP text]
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

## Stack

`Python`, `FastAPI`, `httpx`, `pandas`, `PyPDF2`, `python-docx`, `OpenAI`, `Docker`, `Loki`, `Grafana`

## Run

1. Prepare Docker and Docker Compose.
2. Review secrets and addresses in `settings.ini`, `docker-compose.yml`, and `server_v7.py`.
3. Start the stack:

```bash
docker compose up --build
```

4. The API is exposed on `:8000`, and the observability stack on `:3000` and `:3100`.
