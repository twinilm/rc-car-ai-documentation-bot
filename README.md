\# 🤖 RC Car AI Documentation Bot



An AI-powered project documentation assistant that uses local Large Language Models (LLMs), keyword-based Retrieval-Augmented Generation (RAG), and GitHub integration to analyze project documents, answer technical questions, and generate academic reports.



\## Key Features



\- Local AI inference using Ollama and Llama 3.2

\- Retrieval-Augmented Generation (RAG)

\- GitHub REST API integration

\- PDF, DOCX, CSV and source code processing

\- Intelligent document chunking and keyword ranking

\- Real-time AI response streaming

\- Source references with file paths and line ranges

\- Automated academic report generation

\- DOCX and TXT document export

\- GitHub repository explorer

\- Document caching and duplicate detection

\- Configurable AI model parameters

\- Environment-based credential configuration



\## Technology Stack



| Component | Technology |

|---|---|

| Programming Language | Python |

| User Interface | Streamlit |

| Large Language Model | Llama 3.2 |

| LLM Runtime | Ollama |

| Retrieval Engine | Keyword-based RAG |

| API Integration | REST API, PyGithub |

| PDF Processing | PyPDF |

| Word Processing | Python-docx |

| Configuration | Python-dotenv |

| Version Control | Git and GitHub |



\## System Architecture



```text

Local Documents + GitHub Repository

&#x20;                |

&#x20;                v

&#x20;       Document Extraction

&#x20;                |

&#x20;                v

&#x20;     Chunking and Indexing

&#x20;                |

&#x20;                v

&#x20;    Keyword Scoring and Ranking

&#x20;                |

&#x20;                v

&#x20;      Relevant Context Retrieval

&#x20;                |

&#x20;                v

&#x20;      Ollama / Llama 3.2

&#x20;                |

&#x20;                v

&#x20;       Streamlit Dashboard

&#x20;                |

&#x20;                v

&#x20;    AI Answers and Report Export

```



\## Application Modules



\### Upload Documents



Upload research papers, technical documents and source code for analysis.



\### Analyze Documents



Inspect project files, extract function outlines and generate AI-powered summaries.



\### Ask AI



Ask technical questions using relevant excerpts retrieved from local documents and GitHub files.



\### Generate Documents



Generate academic documentation, including:



\- Abstract

\- Introduction

\- Literature Review

\- Methodology

\- System Design

\- Implementation

\- Testing and Results

\- Conclusion

\- Complete Project Report



\### GitHub Repository Explorer



Browse and search repository files through GitHub API integration.



\## Installation and Setup



\### 1. Clone the repository



```bash

git clone https://github.com/twinilm/rc-car-ai-documentation-bot.git

cd rc-car-ai-documentation-bot

```



\### 2. Create a virtual environment



```bash

python -m venv .venv

```



Activate on Windows:



```powershell

.\\.venv\\Scripts\\Activate.ps1

```



\### 3. Install dependencies



```bash

pip install -r requirements.txt

```



\### 4. Install Ollama and download the model



Download Ollama from https://ollama.com.



```bash

ollama pull llama3.2

```



\### 5. Configure environment variables



Create a local `.env` file using `.env.example` as a template.



```ini

GITHUB\_TOKEN=

GITHUB\_REPO=your-username/your-repository

OLLAMA\_BASE\_URL=http://localhost:11434

OLLAMA\_MODEL=llama3.2

```



GitHub integration is optional. Never commit personal access tokens or private environment files.



\### 6. Run the application



```bash

python -m streamlit run app.py

```



Open http://localhost:8501 in your browser.



\## Project Structure



```text

rc-car-ai-documentation-bot/

├── .streamlit/

│   └── config.toml

├── app.py

├── requirements.txt

├── .env.example

├── .gitignore

└── README.md

```



\## Engineering Highlights



\- TF-IDF-style keyword relevance scoring

\- Context-window-aware retrieval

\- Content-hash-based duplicate detection

\- GitHub blob caching

\- Python AST-based function extraction

\- Streaming LLM API responses

\- Error handling and connection validation

\- Source-grounded generation prompts



\## Limitations



\- Retrieval uses keyword matching rather than vector embeddings.

\- Response quality depends on the available source documents.

\- Local inference speed depends on hardware resources.

\- AI-generated reports require human verification.



\## Future Enhancements



\- Semantic search using vector embeddings

\- Hybrid retrieval and reranking

\- Automated RAG evaluation

\- Unit and integration testing

\- Docker containerization

\- Improved document access controls



\## Author



\*\*Mudadla Twinil Kumar\*\*



GitHub: https://github.com/twinilm



\## Project Objective



Developed to demonstrate practical applications of Generative AI, information retrieval, API integration, Python development and automated technical documentation.

