# TaskTimer

> Aplicação desktop em Python para registrar atividades, medir tempo de execução e gerar histórico e relatórios de produtividade.

**Referência histórica de desenvolvimento: 24/08/2025.** O fonte de registro de atividades preservado no arquivo histórico tem essa data de modificação; a configuração de build é de 17/08/2025. A versão atual deste repositório é diferente e sua data exata de desenvolvimento não foi comprovada.

## Sobre o projeto

O **TaskTimer** é uma ferramenta desktop desenvolvida com Tkinter para registrar o início e o fim de atividades profissionais. Cada registro pode receber uma categoria e observação, enquanto o tempo decorrido é calculado automaticamente e armazenado em uma planilha Excel local.

A aplicação também oferece consulta do histórico e geração de relatórios CSV filtrados por período e categoria.

## Funcionalidades identificadas

- registro automático de data e hora de início;
- registro automático de data e hora de término;
- cronômetro em tempo real;
- cálculo do tempo decorrido entre início e fim;
- alerta quando o cronômetro permanece ativo por mais de 4 horas;
- campo de observações para cada atividade;
- classificação por categoria;
- categorias: Desenvolvimento, Alteração, RFC, Correção, Criação de conteúdo e Suporte técnico;
- gravação automática em `atividades.xlsx`;
- criação da planilha e cabeçalhos na primeira utilização;
- histórico exibido em tabela dentro da aplicação;
- filtro de relatório por data inicial, data final e categoria;
- geração de relatório CSV em UTF-8;
- botão para limpar os campos e reiniciar o registro.

## Fluxo de uso

```text
Início Agora
     ↓
Cronômetro ativo
     ↓
Categoria + observação
     ↓
Fim Agora
     ↓
Cálculo da duração
     ↓
Salvar
     ↓
atividades.xlsx
     ↓
Histórico / Relatório CSV
```

## Tecnologias

- Python 3
- Tkinter / ttk
- openpyxl
- CSV
- `datetime`
- `os`

## Estrutura

```text
TaskTimer/
├── registro_atividades.py
├── README.md
└── atividades.xlsx        # criado durante o uso, quando necessário
```

## Instalação

Requisitos:

- Python 3;
- Tkinter;
- `openpyxl`.

Instale a dependência externa:

```bash
python -m pip install openpyxl
```

Depois execute:

```bash
python registro_atividades.py
```

## Armazenamento dos dados

Os registros são gravados no arquivo local `atividades.xlsx`, na pasta em que a aplicação é executada. As colunas utilizadas são:

| Campo | Conteúdo |
|---|---|
| Data Início | data e hora do início |
| Data Fim | data e hora do término |
| Observação | detalhes informados pelo usuário |
| Categoria | classificação da atividade |
| Tempo Decorrido | duração calculada |

## Relatórios

O relatório CSV pode ser filtrado por:

- data inicial;
- data final;
- categoria específica ou todas as categorias.

O nome do arquivo é gerado a partir do período informado.

## Limitações atuais

- os dados ficam em uma planilha local, sem banco de dados;
- duas instâncias gravando simultaneamente no mesmo arquivo podem gerar conflitos;
- o cronômetro não é restaurado caso o aplicativo seja fechado durante uma atividade;
- as categorias são definidas diretamente no código;
- o relatório considera a data de início como referência para o filtro.

## Privacidade

Observações e registros de atividade podem conter informações profissionais. Revise o conteúdo antes de compartilhar a planilha ou os relatórios e evite registrar credenciais ou dados confidenciais.

## Autoria

Desenvolvido por **Letícia Vitória**.

GitHub: **@leticiazooe**
