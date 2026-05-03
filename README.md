# Clinic Competitive Intelligence Framework

Framework de **Inteligência Competitiva para Clínicas Médicas** — geração automatizada de relatórios Word e apresentações PowerPoint com análise completa de concorrentes, satisfação e preços.

## O que este framework faz

- Mapeia concorrentes diretos e indiretos da região
- Avalia satisfação pública (Reclame Aqui, Doctoralia, notícias)
- Compara preços praticados (particular vs. cartão de desconto)
- Gera análise SWOT estratégica
- Produz documento Word `.docx` e apresentação `.pptx` profissionais

## Estrutura

```
clinic-competitive-intelligence/
├── scripts/
│   ├── generate-report.mjs        # Gera relatório Word (.docx)
│   └── generate-presentation.mjs  # Gera apresentação PowerPoint (.pptx)
├── templates/
│   ├── competitive-analysis.md    # Template de análise de concorrente
│   ├── swot-analysis.md           # Template SWOT
│   └── action-plan.md             # Template de plano de ação 90 dias
├── docs/
│   ├── methodology.md             # Metodologia de pesquisa
│   └── pptx-layout-guide.md       # Guia de layout para pptxgenjs
├── config.example.json            # Configuração da clínica (exemplo)
└── README.md
```

## Requisitos

```bash
node >= 18
npm install docx pptxgenjs
```

## Como usar

1. Copie `config.example.json` para `config.json` e preencha os dados da sua clínica
2. Execute o gerador de relatório:
   ```bash
   node scripts/generate-report.mjs
   ```
3. Execute o gerador de apresentação:
   ```bash
   node scripts/generate-presentation.mjs
   ```

Os arquivos serão salvos na pasta `output/`.

> **Importante:** `config.json` está no `.gitignore` — nunca suba dados reais da sua clínica.

## Fontes de pesquisa recomendadas

| Fonte | O que pesquisar |
|---|---|
| [Reclame Aqui](https://reclameaqui.com.br) | Reputação, nota, índice de solução |
| [Doctoralia](https://doctoralia.com.br) | Avaliações de médicos e clínicas |
| [Central de Consultas](https://centraldeconsultas.med.br/tabela-precos/) | Tabela de preços de referência |
| Google Maps / Google Business | Nota e avaliações locais |
| Portais de notícias regionais | Notícias sobre concorrentes |
| CNES/DATASUS | Cadastro nacional de estabelecimentos |

## Metodologia resumida

Ver [docs/methodology.md](docs/methodology.md)

## Licença

MIT — use, adapte e distribua livremente.
