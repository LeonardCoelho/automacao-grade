# 🚛 Automação de Geração de Grade de Carregamento

![Python](https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white)
![openpyxl](https://img.shields.io/badge/openpyxl-Excel-217346)
![Power Automate](https://img.shields.io/badge/Power%20Automate-envio%20autom%C3%A1tico-0066FF?logo=powerautomate&logoColor=white)
![Status](https://img.shields.io/badge/status-em%20produ%C3%A7%C3%A3o-2ea44f)

> ⏱️ **Resultado:** eliminou **~10 horas semanais** de trabalho manual. Em produção com execução automática a cada 1 hora.

![Da ordem de coleta à grade da transportadora](images/antes_depois.png)

Automação em Python que gera uma planilha filtrada para uma transportadora específica, com base em um arquivo de ordens de coleta. Mantém toda a **formatação original**, aplica **validações** e **integra com Power Automate** para envio automático por e-mail.

## 🧠 Objetivo

Reduzir retrabalho manual e garantir que **apenas os dados válidos** de carregamento sejam enviados à transportadora, de forma **rápida, confiável e automatizada**.

## 🔧 O que o script faz

1. Verifica se o Excel está aberto (e aguarda liberar).  
2. Identifica o próximo dia útil (pula domingos).  
3. Copia a aba correspondente ao próximo dia.  
4. Filtra apenas os registros da transportadora + status válido.  
5. Mantém toda a **formatação original** (fontes, cores, larguras...).  
6. Salva a nova planilha numa pasta monitorada.  
7. O **Power Automate** detecta e envia o e-mail com o anexo.

## 📂 Estrutura do Projeto

```
automacao-grade/
├── data/
│   └── ORDEM_DE_COLETA.xlsx           # Planilha base
├── images/
│   └── antes_depois.png               # Exemplo: ordem de coleta → grade
├── src/
│   ├── atualizar_grade.py             # Script principal
│   └── .env.example                   # Modelo de configuração
├── .gitignore
├── README.md
└── requirements.txt                   # Bibliotecas necessárias
```

## ⚙️ Tecnologias e Bibliotecas

- 🐍 Python 3.10+  
- 📊 openpyxl – manipulação de Excel com formatação  
- 🖥️ pywin32 – detecção de planilhas abertas  
- 🔐 python-dotenv – configuração via `.env`  
- ☁️ Power Automate (OneDrive) – envio automático

## ✅ Benefícios

- 🚫 Elimina etapas manuais repetitivas  
- 📈 Aumenta a confiabilidade da grade  
- 📬 Envio automático por gatilho  
- 🔒 Garante que só dados válidos sejam usados

## 🔒 Dados

Todos os dados do repositório são **fictícios** (`data/ORDEM_DE_COLETA.xlsx`): transportadoras, destinos e produtos são exemplos. Os arquivos reais da operação nunca entram no Git.

## ▶️ Como Usar

1. Clone o repositório:  
```bash
git clone https://github.com/LeonardCoelho/automacao-grade.git
```

2. Instale as dependências:  
```bash
pip install -r requirements.txt
```

3. Configure as variáveis: copie `src/.env.example` para `src/.env` e preencha.

| Variável | Descrição |
|---|---|
| `CAMINHO_ENTRADA` | Planilha de ordens de coleta (uma aba por dia do mês) |
| `PASTA_SAIDA` | Pasta onde a grade é salva (monitorada pelo Power Automate) |
| `TRANSPORTADORA` | Transportadora a filtrar (coluna `TRANSP.`) |
| `STATUS_INVALIDOS` | Status da coluna `EMAIL OK` a excluir, separados por vírgula |
| `LINHA_HEADER` | Linha do cabeçalho na planilha |
| `PREFIXO_SAIDA` | Prefixo do arquivo gerado (`<prefixo>_<dia>.xlsx`) |

> O `.env` fica fora do Git (`.gitignore`): caminhos e nomes reais nunca vão para o repositório.

4. Execute o script manualmente ou agende com o Task Scheduler:  
```bash
python src/atualizar_grade.py
```

## 🔄 Integração com Power Automate

A pasta de destino é monitorada pelo **Power Automate** (via OneDrive). Assim que a nova planilha é gerada, o fluxo é disparado e o e-mail com o anexo é enviado automaticamente para a transportadora correta.  
> ✅ **O script já está em produção com agendamento automático a cada 1 hora via Task Scheduler do Windows.**

## 🙋‍♂️ Autor

Desenvolvido por **Leonardo Coelho**  
📫 [linkedin.com/in/leoscoelho](https://www.linkedin.com/in/leoscoelho)

## 🏁 Próximos passos (ideias)

- [x] Deploy com agendamento automático a cada 1h  
- [x] Parametrizar caminhos, transportadora e cabeçalho via `.env`  
- [ ] Adicionar logs automáticos
