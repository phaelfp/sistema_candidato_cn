# 🎓 Sistema de Processamento de Candidatos - CPACN

Sistema modular em Python para processamento de dados de candidatos do Concurso Público de Admissão ao Colégio Naval (CPACN).

## 📋 Descrição

Este sistema permite:
- ✅ Importar notas objetivas de candidatos a partir de PDFs
- ✅ Processar campos de heteroidentificação (HE e PH)
- ✅ Importar e calcular notas de redação
- ✅ Calcular médias (MO e ME) automaticamente
- ✅ Gerar planilhas Excel com classificação ordenada
- ✅ Gerenciar dados em banco SQLite

## 🚀 Funcionalidades

### Etapas do Processamento:

1. **Importar Notas Objetivas**: Processa PDF com notas de MAT, ING, PORT, ESO, CIE
2. **Processar Campo HE**: Marca candidatos com Heteroidentificação
3. **Processar Campo PH**: Marca candidatos com Procedimento de Heteroidentificação
4. **Processar Redação**: Importa notas de redação e calcula média final (ME)
5. **Gerar Planilha Excel**: Cria arquivo com 3 abas (Geral, Masculino, Feminino)

### Recursos Adicionais:
- Visualização de dados do banco
- Limpeza completa do banco de dados
- Validação de arquivos
- Relatório de inscrições não encontradas

## 📦 Instalação

### 1. Clone o repositório
```bash
git clone <url-do-repositorio>
cd <nome-do-diretorio>
```

### 2. Crie o ambiente virtual
```bash
python -m venv .venv
```

### 3. Ative o ambiente virtual

**Windows:**
```bash
.venv\Scripts\activate
```

**Linux/Mac:**
```bash
source .venv/bin/activate
```

### 4. Instale as dependências
```bash
pip install -r requirements.txt
```

## 💻 Como Usar

### Executar o sistema:
```bash
python sistema_candidatos.py
```

### Fluxo de Trabalho Recomendado:

1. **Primeira execução**: Execute a Etapa 1 para importar as notas objetivas
2. **Conforme disponibilidade**: Execute as Etapas 2, 3 e 4 com os PDFs complementares
3. **Geração final**: Execute a Etapa 5 para gerar a planilha Excel
4. **Limpeza**: Use a opção 7 para limpar o banco e começar um novo processo

### Estrutura dos Arquivos PDF:

#### PDF de Notas Objetivas (Etapa 1):
```
Inscrição Nome MAT ING PORT ESO CIE OREL
600005-2 NOME DO CANDIDATO 37,50 45,00 28,00 18,00 22,00 SSPM
```

#### PDF de Heteroidentificação (Etapas 2 e 3):
```
600144-2 602459-9 606254-4
601696-0 607021-0
...
```

#### PDF de Redação (Etapa 4):
```
Inscrição Nome RED MO OREL
600005-2 NOME DO CANDIDATO 88,00 75,25 SSPM
```

## 📊 Cálculos Realizados

### MO (Média Objetiva):
```
MO = ((MAT + ING) + (PORT + ESO + CIE)) / 2
```

### ME (Média Final):
```
ME = (2*(MAT + ING) + 2*(PORT + ESO + CIE) + RD) / 5
```

Onde:
- **MAT**: Matemática
- **ING**: Inglês
- **PORT**: Português
- **ESO**: Estudos Sociais
- **CIE**: Ciências
- **RD**: Redação

## 📁 Estrutura do Projeto

```
.
├── sistema_candidatos.py    # Script principal
├── requirements.txt          # Dependências Python
├── README.md                 # Documentação
├── .gitignore               # Arquivos ignorados pelo Git
├── candidatos.db            # Banco de dados SQLite (gerado automaticamente)
└── classificacao_candidatos.xlsx  # Planilha gerada (após Etapa 5)
```

## 🗃️ Banco de Dados

O sistema utiliza SQLite com a seguinte estrutura:

### Tabela: candidatos
| Campo | Tipo | Descrição |
|-------|------|-----------|
| inscricao | TEXT | Número de inscrição (PK) |
| nome | TEXT | Nome completo |
| mat | REAL | Nota de Matemática |
| ing | REAL | Nota de Inglês |
| port | REAL | Nota de Português |
| eso | REAL | Nota de Estudos Sociais |
| cie | REAL | Nota de Ciências |
| orel | TEXT | Organização Responsável |
| sexo | TEXT | M ou F |
| mo | REAL | Média Objetiva |
| he | INTEGER | Heteroidentificação (0 ou 1) |
| ph | INTEGER | Procedimento Heteroidentificação (0 ou 1) |
| rd | REAL | Nota de Redação |
| me | REAL | Média Final |

## 📝 Planilha Excel Gerada

A planilha contém 3 abas:

### 1. Aba Geral
Todos os candidatos ordenados por:
1. MO (maior para menor)
2. MAT + ING (maior para menor)
3. PORT + ESO + CIE (maior para menor)

### 2. Aba Masculino
Apenas candidatos do sexo masculino com mesma ordenação

### 3. Aba Feminino
Apenas candidatos do sexo feminino com mesma ordenação

**Colunas**: ORDEM | INSCRIÇÃO | NOME | MAT | ING | PORT | ESO | CIE | OREL | MO

## ⚠️ Requisitos

- Python 3.8 ou superior
- Dependências listadas em `requirements.txt`

## 🛠️ Tecnologias Utilizadas

- **Python 3.x**: Linguagem de programação
- **PyPDF2**: Extração de texto de arquivos PDF
- **pandas**: Manipulação de dados
- **openpyxl**: Geração de planilhas Excel
- **SQLite3**: Banco de dados relacional

## 📄 Licença

Este projeto é de uso interno para processamento de dados do CPACN.

## 👨‍💻 Autor

Desenvolvido para o processamento de candidatos do Colégio Naval.

## 🐛 Reportar Problemas

Em caso de problemas ou dúvidas:
1. Verifique se todos os arquivos PDF estão no formato esperado
2. Certifique-se de que o ambiente virtual está ativado
3. Verifique se todas as dependências foram instaladas corretamente

## 📞 Suporte

Para suporte técnico, entre em contato com o desenvolvedor do sistema.

---

**Versão**: 1.0.0  
**Data**: Outubro 2025