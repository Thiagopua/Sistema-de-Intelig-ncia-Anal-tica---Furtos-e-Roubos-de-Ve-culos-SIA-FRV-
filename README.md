# 🛡️ POLÍCIA CIVIL | Inteligência Criminal CVP (Crimes Violentos contra o Patrimônio)

<div align="center">

![Python Version](https://img.shields.io/badge/python-3.9%2B-blue?style=for-the-badge&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/pandas-2.0%2B-150458?style=for-the-badge&logo=pandas&logoColor=white)
![OpenPyXL](https://img.shields.io/badge/openpyxl-3.1%2B-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![License](https://img.shields.io/badge/license-MIT-green?style=for-the-badge)
![Status](https://img.shields.io/badge/status-Taxonomia%20de%202%C2%AA%20Gera%C3%A7%C3%A3o%20Ativa-ef4444?style=for-the-badge)

</div>

---

## 🎯 Visão Geral do Projeto

O **Sistema de Inteligência Criminal CVP** é uma aplicação avançada de **Processamento de Linguagem Natural (NLP)** e **Análise Criminal de 2ª Geração** desenvolvida para a **Polícia Civil**. O motor processa relatórios narrativos de Boletins de Ocorrência (BOs) e extrai automaticamente vetores taxonômicos multinível, identificando padrões operacionais complexos e correlacionando **Séries Criminais de Mesma Autoria** com base em evidências objetivas.

Diferente de sistemas tradicionais baseados apenas em filtros estáticos ou palavras-chave soltas, esta aplicação utiliza uma **Taxonomia Profunda de 90+ Categorias** estruturada em um dicionário multinível (`dicionario1.json`) cruzada com uma **Enciclopédia Doutrinária Policial com 133 modalidades catalogadas** (`modus_operandi_descricoes.py`).

---

## ✨ Principais Funcionalidades

### 1. 🧬 Motor de Processamento de Linguagem Natural (NLP) Policial
- **Análise Contextual de Narrativas (`HISTÓRICO_OCORRÊNCIA`):** Extração multirótulo dos vetores nucleares do crime:
  - **Vetor de Coação & Violência:** Arma de fogo, arma branca, simulacro, violência física, restrição de liberdade.
  - **Vetor de Autoria & Concurso:** Atuação individual, em dupla, em trio, quadrilha ou bando.
  - **Vetor de Locomoção & Fuga:** Uso de motocicleta (com garupa), automóvel, bicicleta, a pé.
  - **Disfarces & Ocultação:** Uso de mochila/bag térmica de delivery (iFood/Rappi), falso policial, falso funcionário, capacetes e roupas marcantes.
- **Extração de Sinais Fisionômicos e Peculiaridades:** Identificação automática mediante regex avançada de **placas veiculares**, **vulgos/apelidos citados** e **tatuagens/marcas corporais**.
- **Desambiguação Inteligente (Precisão Contextual):**
  - Diferencia com exatidão **Roubo a Entregador de Aplicativo/Delivery (vítima motoboy em serviço)** vs. **Falso Entregador de Aplicativo (criminoso disfarçado com bag)**.
  - Distingue **Roubo a Motorista de Aplicativo (Uber/99 Pop)** sem falsos positivos gerados pelo número `99` em coordenadas GPS ou datas.
  - Separa o **Roubo com Uso de Motocicleta (chegada/fuga dos autores em moto)** do caso em que a motocicleta é apenas o veículo subtraído da vítima.

### 2. 🚨 Motor de Correlação e Detecção de Séries Criminais
O `DetectorSeriesTaxonomicas` cruza vetores taxonômicos, território (Bairro + Município) e coerência cronológica para agrupar ocorrências em **Séries Criminais**. Cada série recebe um **Índice de Confiança (0 a 100)** e classificação em nível:

| Nível de Confiança | Critérios e Evidências Sólidas |
| :---: | :--- |
| **🟢 ALTA (`≥ 65 pts`)** | Sustentada pela repetição comprovada de **placa veicular**, citação do mesmo **vulgo/apelido** ou altíssima concentração temporal (fatos sequenciais em curtos intervalos) com M.O. idêntico. |
| **🟡 MÉDIA (`40 - 64 pts`)** | Vetores taxonômicos convergentes no mesmo bairro e município com coerência temporal dentro da janela operacional, exigindo confirmação de campo. |
| **⚪ BAIXA (`< 40 pts`)** | Padrões genéricos ou com dispersão temporal superior à janela de 120 dias (subdivididos automaticamente). |

### 3. 📊 Painel de Inteligência Criminal Interativo (HTML Premium)
Gera automaticamente um dashboard dark-mode autocontido (`painel_inteligencia_roubos_cvp.html`) contendo:
- **KPIs Estratégicos:** Total de casos, séries detectadas, séries de alta confiança, volume de armas de fogo, sequestros relâmpago, invasões e arrombamentos.
- **Mapa Tático Interativo (Leaflet + OpenStreetMap):** Pontos georreferenciados com clustering adaptativo, popups detalhados com tags visuais por cor e filtro por padrão operacional completo (133 modalidades em `optgroups` por categoria).
- **Gráficos Dinâmicos (Chart.js):** Distribuição por Padrão Operacional, Top Bairros e Turnos de Ocorrência.
- **Enciclopédia Criminalística & Glossário Doutrinário:** Catálogo interativo com as definições operacionais completas das 133 modalidades da doutrina policial, agrupadas por seções com busca em tempo real e filtro direto na matriz.
- **Matriz Analítica de Dados:** Tabela de alta performance com exportação das colunas enriquecidas (`MO_Padrão_Operacional`, `MO_Vetor_Completo`, `MO_Placas_Citadas`, `MO_Vulgos_Nomes_Citados`, etc.).

---

## 🏗️ Estrutura do Projeto

```
inteligencia-criminal-cvp/
│
├── analisador_mo_roubos.py         # Motor principal (NLP, Taxonomia e Gerador do Painel HTML/Excel)
├── extrair_tabela_powerbi.py       # Módulo de leitura robusta para arquivos exportados do Power BI / Excel
├── dicionario1.json                # Dicionário taxonômico multinível com sinônimos e regras de ativação
├── modus_operandi_descricoes.py    # Enciclopédia doutrinária policial com 133 modalidades por categoria
├── gerar_base_exemplo.py           # Script para criação da base de dados sintética de testes
├── requirements.txt                # Dependências Python do projeto
├── .gitignore                      # Proteção de bases reais, planilhas pesadas e cache
├── LICENSE                         # Licença MIT + Aviso Institucional
└── README.md                       # Documentação do projeto
```

---

## 🚀 Como Instalar e Executar

### 1. Pré-requisitos
Certifique-se de ter o **Python 3.9+** instalado em seu sistema operacional.

### 2. Instalação das Dependências
Clone ou baixe o repositório e instale as bibliotecas necessárias:

```bash
pip install -r requirements.txt
```

### 3. Gerar a Base de Dados de Exemplo (`dados_exemplo/ocorrencias_exemplo.xlsx`)
Por motivos de **segurança pública e sigilo policial**, as planilhas originais de BOs reais **não são incluídas** no repositório. Para testar e demonstrar o sistema, execute o gerador sintético:

```bash
python gerar_base_exemplo.py
```

> Isso criará a pasta `dados_exemplo/` contendo a planilha `ocorrencias_exemplo.xlsx` e `ocorrencias_exemplo.csv` com narrativas realistas de BOs que simulam séries criminais, assaltos com garupa, falsos entregadores, saidinha de banco e muito mais.

### 4. Executar o Motor de Inteligência
Para processar a base de exemplo e gerar os relatórios completos, basta apontar o analisador para o arquivo de exemplo:

```bash
python analisador_mo_roubos.py "dados_exemplo/ocorrencias_exemplo.xlsx"
```
*(Se você executar `python analisador_mo_roubos.py` sem argumentos no mesmo diretório, o sistema procurará automaticamente os arquivos da sua área de trabalho/estudos, ou você pode passar o caminho absoluto da planilha que deseja analisar).*

---

## 📁 Arquivos Gerados pelo Sistema

Após o término da execução (que leva poucos segundos mesmo em bases com mais de 14.000 registros), o sistema gera dois artefatos na mesma pasta da planilha de entrada:

1. **`INTELIGENCIA_CVP_TAXONOMIA.xlsx` (Planilha Enriquecida):**
   - Contém todas as colunas originais do relatório somadas a **8 novas colunas analíticas**:
     - `MO_Padrão_Operacional` (Ex: `ROUBO A ENTREGADOR DE APLICATIVO / DELIVERY`)
     - `MO_Descrição_Doutrinária` (Definição formal do manual)
     - `MO_Vetor_Completo` (Tags taxonômicas ativadas divididas por `|`)
     - `MO_Total_Tags_Ativadas` (Volume de tags identificadas)
     - `MO_Peculiaridades_Fisicas` (Tatuagens, capacetes, bags, vestimentas)
     - `MO_Vulgos_Nomes_Citados` (Apelidos extraídos do texto)
     - `MO_Placas_Citadas` (Placas veiculares capturadas)
     - `Texto_Historico_Resumo` (Resumo prévio do relato)

2. **`painel_inteligencia_roubos_cvp.html` (Dashboard Interativo):**
   - Arquivo HTML 100% autocontido que pode ser aberto em qualquer navegador (Chrome, Edge, Firefox) localmente ou compartilhado por e-mail/rede interna com delegados e analistas de inteligência, sem necessidade de servidores extras ou licenças.

---

## 🔒 Segurança de Dados e Sigilo (`.gitignore`)

O projeto já vem pré-configurado com um arquivo `.gitignore` rigoroso que bloqueia o envio acidental de arquivos como `MAPA DE OCORRÊNCIAS*.xlsx`, `INTELIGENCIA_CVP*.xlsx` e os painéis HTML gerados a partir de dados reais.

**⚠️ Nunca remova essas regras do `.gitignore` ao trabalhar com bases reais da Segurança Pública no GitHub!**

---

## 📝 Licença e Aviso de Uso

Este projeto está licenciado sob a **MIT License** (veja o arquivo `LICENSE` para mais detalhes).

O desenvolvimento e a modelagem taxonômica têm como objetivo fortalecer a elucidação de crimes patrimoniais violentos através do cruzamento inteligente de dados. O uso deste software em ambiente policial real deve obedecer à **LGPD (Lei Geral de Proteção de Dados)** e aos protocolos de sigilo da instituição.
