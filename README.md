# Cinema_Watchlist

![Python](https://img.shields.io/badge/Python-FFD43B?style=for-the-badge&logo=python&logoColor=blue)
![LibreOffice](https://img.shields.io/badge/LibreOffice-18A303?style=for-the-badge&logo=LibreOffice&logoColor=white)
![JavaScript](https://img.shields.io/badge/JavaScript-323330?style=for-the-badge&logo=javascript&logoColor=F7DF1E)
![HTML5](https://img.shields.io/badge/HTML5-E34F26?style=for-the-badge&logo=html5&logoColor=white)
![CSS3](https://img.shields.io/badge/CSS3-1572B6?style=for-the-badge&logo=css3&logoColor=white)

Coleção pessoal de filmes, séries, documentários, animações e podcasts, usada tanto como **watchlist** quanto como planejamento de catálogo para servidor doméstico (Jellyfin).

- **GitHub Pages:** https://gabrielcalheiros.github.io/Cinema_Watchlist/

---

## Como Funciona

O script `render_libs.py` lê as abas da planilha `JellyFin_Server.xlsx` com `pandas` e gera automaticamente o `index.html` e as páginas HTML por categoria (`Movies SELECTED.html`, `Movies UNSORTED.html`, `Tv Series.html`, `Animations.html`, `Documentaries.html`, `Comics.html`, `MMA Courses.html`, `Podcasts.html`, `Videos.html`).

## Requisitos e Execução

- Python 3 com `pandas` e `openpyxl` (para leitura de `.xlsx`).

```bash
# Regenerar as páginas HTML a partir de JellyFin_Server.xlsx
python3 render_libs.py

# Visualizar localmente
python3 -m http.server 8000
```

## Estrutura do Projeto

```text
Cinema_Watchlist/
├── JellyFin_Server.xlsx    # Base de dados principal (planilha multi-abas)
├── render_libs.py          # Gerador das páginas HTML estáticas
├── index.html              # Índice gerado
├── *.html                  # Páginas por categoria
├── assets/                 # CSS e favicon
└── addLater/               # Notas/listas pendentes de inclusão
```

## Estado Atual e Limitações Conhecidas

- `JellyFin_Server.xlsx` e `Podcasts.html` possuem alterações locais pendentes de commit.
- O arquivo temporário de lock `.~lock.JellyFin_Server.xlsx#` já foi removido do disco (consta apenas como deleção pendente no Git).
