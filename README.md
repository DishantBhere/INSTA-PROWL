<div align="center">

<img src="https://readme-typing-svg.demolab.com?font=Bricolage+Grotesque&weight=800&size=32&duration=2500&pause=1200&color=FF731F&center=true&vCenter=true&width=850&height=55&lines=%F0%9F%90%BE+INSTA+PROWL;Know+the+numbers+behind+the+profile" alt="INSTA PROWL"/>

<img src="https://github.com/user-attachments/assets/18c60dc9-5bc8-42aa-8bc2-ce2e19f939ba" alt="Know what a profile is really doing" width="100%"/>

**🔎 Search** &nbsp;➜&nbsp; **📊 Analyze** &nbsp;➜&nbsp; **📥 Export** &nbsp;•&nbsp; 🔓 No Instagram login

![Python](https://img.shields.io/badge/Python-3776AB?style=flat-square&logo=python&logoColor=white) ![Streamlit](https://img.shields.io/badge/Streamlit-FF4B4B?style=flat-square&logo=streamlit&logoColor=white) ![Pandas](https://img.shields.io/badge/Pandas-150458?style=flat-square&logo=pandas&logoColor=white) ![Altair](https://img.shields.io/badge/Altair-1F77B4?style=flat-square) ![SQLite](https://img.shields.io/badge/SQLite-003B57?style=flat-square&logo=sqlite&logoColor=white) ![Excel](https://img.shields.io/badge/Excel-217346?style=flat-square)

[![Screenshots](https://img.shields.io/badge/Screenshots-2BAE85?style=for-the-badge)](#-screenshots) [![How it works](https://img.shields.io/badge/How_it_works-F0507A?style=for-the-badge)](#-how-it-works) [![Setup](https://img.shields.io/badge/Setup-8B6CF0?style=for-the-badge)](#-setup--structure)

</div>

## ✨ Features

<img src="assets/features.svg" alt="Smart search, Overview, 4 live charts, Top hashtags, Post feed, Excel report, SQLite export, Fast" width="100%"/>

## 📸 Screenshots

### 🏠 Home

<img src="https://github.com/user-attachments/assets/de520760-ff52-44c7-ac3b-da38006d6cdb" alt="Home screen" width="100%"/>

### 📊 Overview

<img src="https://github.com/user-attachments/assets/7e345991-123d-49d5-9a9f-ffe72ea94d5f" alt="Overview screen" width="100%"/>

### 📈 Graphs

<img src="https://github.com/user-attachments/assets/833f878b-d028-4c21-b502-10d4ddffffe5" alt="Graphs screen" width="100%"/>

### 📥 Export

<img src="https://github.com/user-attachments/assets/b09e6064-b6a4-490f-ad2d-d1c0051080ac" alt="Export screen" width="100%"/>

## 🧭 How it works

### 🏗️ Architecture

```mermaid
flowchart LR
    U([👤 User]) -->|username / link| A[🎛️ Streamlit app.py]
    A <--> C[(⚡ 1h cache)]
    A -->|REST + API key| M{{🌐 Monid API}}
    M --> P[👤 Profile]
    M --> O[🖼️ Posts]
    M --> R[🎬 Reels views]
    P & O & R --> D[🐼 Pandas DataFrame]
    D --> UI[📊 Dashboard]
    D --> X[📗 Excel]
    D --> S[🗄️ SQLite]
```

### 🔄 One search, step by step

```mermaid
sequenceDiagram
    autonumber
    actor U as 👤 User
    participant A as 🎛️ App
    participant M as 🌐 Monid
    U->>A: Enter @username
    A->>A: Validate with regex
    par Parallel fetch
        A->>M: Profile
    and
        A->>M: Posts (up to 36)
    and
        A->>M: Reels (up to 2 pages)
    end
    M-->>A: JSON (polls if run is pending)
    A->>A: Match views to posts by shortcode
    A->>A: Keep newest 30, convert to IST
    A-->>U: Cards, charts, feed, downloads
```

### 🧮 Engagement rate

```text
                   (total likes + total comments) ÷ number of posts
Engagement % =  ───────────────────────────────────────────────────── × 100
                                     followers
```

## 🚀 Setup & structure

<details>
<summary><b>Click to open: quick start + project structure</b></summary>

### ⚙️ Quick start

```bash
# 1. Clone
git clone https://github.com/DishantBhere/INSTA-PROWL.git
cd INSTA-PROWL

# 2. Install
python -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate
pip install -r requirements.txt

# 3. Create .env file with your Monid key (https://monid.ai)
#    MONID_API_KEY=your_key_here

# 4. Run, then open http://localhost:8501
streamlit run app.py
```

### 📂 Project structure

```text
📁 INSTA-PROWL
├── 📄 app.py                 # entry point: fetch, process, render
├── 📄 requirements.txt       # dependencies
├── 📁 .streamlit
│   └── 📄 config.toml        # base theme
├── 📁 assets
│   ├── 🖼️ logo.png           # mascot
│   └── 🖼️ features.svg       # README feature cards
├── 📁 backups                # older app versions
└── 📁 src
    ├── 📁 components
    │   └── 📄 ui.py          # HTML blocks, CSS, charts
    ├── 📁 services
    │   └── 📄 excel_export.py  # styled Excel workbook
    └── 📁 styles
        └── 📄 theme.py       # style overrides, footer
```

</details>

## ⚠️ Good to know

- 🔒 Public accounts only.
- 🎬 Views come from the reels endpoint, so older videos may show `-`.
- 🕒 Times are shown in IST.
- 🔑 Never commit `.env` (already in `.gitignore`).
- 📜 For learning and research. Respect Instagram's terms and people's privacy.

## 👨‍💻 Author

<div align="center">

**Dishant Bhere**

[![GitHub](https://img.shields.io/badge/GitHub-181717?style=for-the-badge&logo=github&logoColor=white)](https://github.com/DishantBhere)
[![LinkedIn](https://img.shields.io/badge/LinkedIn-0A66C2?style=for-the-badge)](https://www.linkedin.com/in/dishant-bhere/)
[![Email](https://img.shields.io/badge/Email-EA4335?style=for-the-badge&logo=gmail&logoColor=white)](mailto:bheredishant3@gmail.com)

⭐ **Like it? Star the repo!** ⭐

</div>
