# Translider

A desktop tool for translating PowerPoint (`.pptx`) slide text from one language to another — while fully preserving fonts, colors, sizes, and layout.

## Features

- 🖥️ Simple desktop GUI — no terminal knowledge needed
- 🇨🇳 ↔ 🇹🇼 **Simplified ↔ Traditional Chinese with no API key** — uses the free offline [opencc](https://github.com/BYVoid/OpenCC) library
- 🌍 **Any other language pair** via a pluggable translation API (DeepL, Google Translate, Azure Translator, or OpenAI)
- Preserves all formatting: fonts, colors, bold, italic, font size, positioning
- Handles nested shapes, grouped shapes, and tables
- Flags charts and SmartArt shapes that cannot be auto-translated
- Language selector with flag emoji and full language names — no cryptic codes

## Supported Languages

| Language | Code used internally |
|---|---|
| 🇨🇳 Chinese, Simplified | `zh-CN` |
| 🇹🇼 Chinese, Traditional (Taiwan) | `zh-TW` |
| 🇭🇰 Chinese, Traditional (Hong Kong) | `zh-HK` |
| 🇬🇧 English | `en` |
| 🇩🇪 German | `de` |
| 🇫🇷 French | `fr` |
| 🇪🇸 Spanish | `es` |
| 🇮🇹 Italian | `it` |
| 🇯🇵 Japanese | `ja` |
| 🇰🇷 Korean | `ko` |
| 🇵🇹 Portuguese | `pt` |
| 🇷🇺 Russian | `ru` |
| 🇳🇱 Dutch | `nl` |
| 🇵🇱 Polish | `pl` |
| 🇸🇦 Arabic | `ar` |

## Requirements

- Python 3.10 or later
- Windows (tested), macOS/Linux should work with minor path adjustments

## Setup

### 1. Clone / download the project

```
git clone <repo-url>
cd Translider
```

### 2. Run the one-shot setup script (Windows)

```bat
setup.bat
```

This creates a `.venv` virtual environment and installs all dependencies automatically.

**Manual setup (any OS):**
```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# macOS / Linux:
source .venv/bin/activate

pip install -r requirements.txt
```

### 3. Configure your translation API *(skip if you only need Chinese ↔ Chinese)*

Open `config.yaml`. It has two things to set:

1. **`active_service`** — which provider to use: `deepl`, `google`, `azure`, or `openai`
2. **The API key** for that provider in the matching section below

#### Full structure of `config.yaml`

```yaml
# Which service to use for non-Chinese translations.
# Options: deepl | google | azure | openai
active_service: deepl          # ← change this to your chosen provider

deepl:
  api_key: "YOUR_KEY_HERE"     # ← paste your DeepL key here (ends with :fx for free tier)

google:
  api_key: "YOUR_KEY_HERE"     # ← paste your Google Cloud API key here

azure:
  api_key: "YOUR_KEY_HERE"     # ← paste your Azure Translator key here
  region: "eastus"             # ← your Azure resource region, e.g. westeurope

openai:
  api_key: "YOUR_KEY_HERE"     # ← paste your OpenAI API key here
  model: "gpt-4o"              # ← model to use (gpt-4o recommended)
```

Only the section that matches `active_service` is used — you can leave the others blank.

> ⚠️ **Keep `config.yaml` private.** Never commit it to a public repository — it contains your API key. The provided `.gitignore` already excludes it.

#### Getting a free DeepL API key (recommended)
1. Sign up at [deepl.com/pro-api](https://www.deepl.com/pro-api)
2. Choose the **DeepL API Free** plan (500,000 characters/month, no credit card required)
3. Copy your key (it ends with `:fx`) into the `deepl.api_key` field

#### Other providers
| Provider | Free Tier | Docs |
|---|---|---|
| Google Cloud Translate | 500,000 chars/month | [Setup guide](https://cloud.google.com/translate/docs/setup) |
| Azure Translator | 2,000,000 chars/month | [Setup guide](https://learn.microsoft.com/azure/ai-services/translator/) |
| OpenAI (GPT-4o) | Pay per use | [API keys](https://platform.openai.com/api-keys) |

## Running the app

```bat
.venv\Scripts\python app.py
```

![Translider GUI](https://placeholder-screenshot.png)

## How to use

1. Click **Browse…** and select your source `.pptx` file
2. The output file path is auto-filled — change it if needed
3. Select **Source Language** and **Target Language** from the dropdowns
4. Click **Translate**
5. Watch the progress log — any unsupported shapes (charts, SmartArt) are shown as warnings
6. When done, click **Open Output File** to view the result in PowerPoint

## Translation behaviour

| Shape type | Translated? |
|---|---|
| Text boxes | ✅ Yes |
| Placeholders (title, content, etc.) | ✅ Yes |
| Tables (all cells) | ✅ Yes |
| Grouped shapes (recursively) | ✅ Yes |
| Charts | ⚠️ Skipped (logged as warning) |
| SmartArt / Diagrams | ⚠️ Skipped (logged as warning) |

**Formatting note:** For Chinese ↔ Chinese conversion, each text run is translated individually so per-run formatting (e.g. one word in red, another in bold) is fully preserved. For API-based translations, all runs in a paragraph are joined and translated together; formatting differences *within* a single paragraph may be lost.

## Project structure

```
Translider/
├── app.py                  # GUI entry point (tkinter)
├── pptx_translator.py      # PPTX traversal and text replacement
├── translation_engine.py   # Engine dispatch, opencc, and API wrappers
├── config.yaml             # API service and key (⚠️ keep private)
├── requirements.txt        # Python dependencies
└── setup.bat               # One-shot Windows setup
```

## Dependencies

| Package | Purpose |
|---|---|
| `python-pptx` | Read and write PPTX files |
| `opencc-python-reimplemented` | Offline Simplified ↔ Traditional Chinese |
| `deepl` | DeepL translation API |
| `google-cloud-translate` | Google Cloud Translate API |
| `azure-ai-translation-text` | Azure Translator API |
| `openai` | OpenAI (GPT-4o) translation |
| `pyyaml` | Parse `config.yaml` |
