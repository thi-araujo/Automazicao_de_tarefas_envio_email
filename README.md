# Relatório de Vendas por E-mail

Lê a planilha de vendas, calcula os indicadores (faturamento, produtos vendidos, número de vendas, ticket médio e produtos campeões) e envia o resumo por e-mail, com a planilha de resumo em anexo. Funciona pela interface gráfica ou de forma **automática**, agendado no computador.

| Tela principal | Pré-visualização do e-mail |
|---|---|
| ![Tela principal](docs/tela-principal.png) | ![Pré-visualização](docs/tela-previa.png) |

## Funcionalidades

- **Planilha de vendas** `.xlsx` ou `.csv`, no formato do relatório original (`Código Venda`, `Data`, `ID Loja`, `Produto`, `Quantidade`, `Valor Unitário`, `Valor Final`). Também reconhece variações, como `Qtd`, `Valor Total` e `Filial`.
- **Indicadores**: faturamento, produtos vendidos, número de vendas, ticket médio, top 5 produtos e top 5 lojas.
- **Relatório diário**: a opção "Só o último dia da planilha" calcula o faturamento do dia mais recente, como "o faturamento de ontem" da versão original.
- **Mensagem editável**, com campos que são preenchidos sozinhos: `{periodo}`, `{faturamento}`, `{quantidade}`, `{vendas}`, `{ticket_medio}`, `{top_produtos}`, `{top_lojas}` e `{assinatura}`. O e-mail vai em texto e em HTML, com uma tabela de indicadores.
- **Anexos**: planilha de resumo (`.xlsx`) gerada na hora e, se quiser, a planilha original.
- **Três formas de entregar**:
  1. **Enviar** direto pelo servidor de e-mail (SMTP com criptografia);
  2. **Salvar .eml**: abre no Outlook, Thunderbird ou Apple Mail como rascunho pronto, sem informar senha ao programa;
  3. **Linha de comando**, para agendar (veja abaixo).
- **Pré-visualização** antes de enviar e confirmação dos destinatários.
- **Configurações salvas** (servidor, destinatários, modelo...) em `~/.relatorio_vendas_email.json`. A **senha nunca é salva**.

## Configurar o envio

O programa usa **SMTP**, o protocolo padrão de envio de e-mail. Escolha o provedor para preencher servidor e porta:

| Provedor | Servidor | Porta |
|---|---|---|
| Gmail | smtp.gmail.com | 587 |
| Outlook / Hotmail | smtp-mail.outlook.com | 587 |
| Microsoft 365 (empresa) | smtp.office365.com | 587 |
| Yahoo | smtp.mail.yahoo.com | 465 |

**Use uma senha de app**, nunca a senha principal da conta:

- **Gmail**: ative a verificação em duas etapas e crie a senha em <https://myaccount.google.com/apppasswords>.
- **Outlook/Hotmail e Microsoft 365**: a Microsoft vem desativando o login por senha no SMTP. Se o envio for recusado, use a opção **Salvar .eml** e envie pelo próprio Outlook. Em empresas, o envio por SMTP precisa estar liberado pelo administrador.

A senha é digitada na tela a cada uso, ou lida da variável de ambiente `EMAIL_SENHA_APP`. A conexão só envia a senha por canal criptografado (TLS); se o servidor não oferecer criptografia, o programa se recusa a mandá-la.

## Requisitos

- Python 3.9 ou mais novo, com Tkinter (já vem no instalador oficial do Windows e do macOS).
  - No Ubuntu/Debian, se faltar: `sudo apt install python3-tk`
- [openpyxl](https://openpyxl.readthedocs.io/) para ler e gerar `.xlsx` (`requirements.txt`).

## Como usar

```bash
git clone https://github.com/thi-araujo/Automazicao_de_tarefas_envio_email.git
cd Automazicao_de_tarefas_envio_email
pip install -r requirements.txt
python relatorio_email.py
```

No Linux/macOS, use `python3` e `pip3`. Clique em **Usar exemplo** para testar com uma planilha fictícia.

### Envio automático (agendado)

Configure tudo uma vez pela interface (servidor, remetente, destinatários e modelo) e depois rode:

```bash
# envia por SMTP (senha na variável de ambiente)
set EMAIL_SENHA_APP=xxxx xxxx xxxx xxxx          # Windows (PowerShell: $env:EMAIL_SENHA_APP="...")
python relatorio_email.py --planilha "C:\Relatorios\Vendas - Dez.xlsx" --enviar --ultimo-dia

# ou só gera o .eml para revisar
python relatorio_email.py --planilha vendas.xlsx --eml relatorio.eml
```

O programa devolve código 0 em caso de sucesso e 1 em caso de erro, com a mensagem no terminal. Para rodar todo dia, crie uma tarefa no **Agendador de Tarefas** do Windows (ou no `cron`, no Linux/macOS) com esse comando.

## Estrutura do projeto

```
Automazicao_de_tarefas_envio_email/
├── relatorio_email.py   # interface gráfica (Tkinter) e linha de comando
├── vendas.py            # leitura da planilha, indicadores e planilha de exemplo
├── envio.py             # modelo da mensagem, anexos, .eml e envio SMTP
├── notebooks/
│   └── DS06_Thiago.ipynb  # exercícios de Python do curso (2024)
├── tests/
│   └── test_relatorio.py
└── docs/                # capturas de tela usadas neste README
```

## Testes

```bash
pip install -r requirements-dev.txt
python -m unittest discover -s tests -v
```

Os testes cobrem a leitura da planilha, os indicadores, o preenchimento da mensagem (inclusive o escape de HTML), os anexos e o `.eml`. O envio é testado com um SMTP simulado (STARTTLS, SSL, senha recusada, recusa de mandar senha sem criptografia) e com um **envio real** para um servidor SMTP local ([aiosmtpd](https://aiosmtpd.readthedocs.io/)), que confere se a mensagem e o anexo chegam.

## Histórico

A versão de 2024 automatizava a tarefa com **pyautogui**, controlando mouse e teclado por coordenadas fixas da tela. Ela abria o Google Drive, baixava a planilha, calculava faturamento e quantidade no pandas e então abria o Outlook no navegador para digitar e enviar o e-mail. Funcionava só na resolução e no layout exatos daquele computador e quebrava com qualquer mudança no site. O código também tinha um endereço de e-mail pessoal e o link de uma mensagem da caixa de entrada.

Em 2026 a tarefa foi refeita sem simular cliques: a planilha é lida direto, o e-mail sai por SMTP (ou vira um `.eml`) e tudo pode ser agendado pela linha de comando. Os exercícios do curso continuam em `notebooks/`.

## Autor

**Thiago Gomes Araújo**: [GitHub](https://github.com/thi-araujo) · [Portfólio](https://thi-araujo.github.io)
