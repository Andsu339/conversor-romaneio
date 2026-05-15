📄 Conversor de Romaneio

Sistema web para conversão automática de arquivos Excel (.xlsx e .xls) em PDF, mantendo a estrutura original das pastas e permitindo acompanhamento em tempo real pela interface web.

✨ Funcionalidades
🔄 Conversão automática de arquivos Excel para PDF
📁 Busca recursiva em todas as subpastas
🎯 Sobrescrita automática de PDFs existentes
🌐 Interface web moderna com monitoramento em tempo real
📊 Estatísticas de conversão
📝 Logs em tempo real
🚀 Acesso via rede local
⚡ Processamento automático em lote
📋 Pré-requisitos
Windows 7 / 10 / 11
Microsoft Excel 2010 ou superior instalado
Python 3.7+
🚀 Instalação
# Clone o repositório
git clone https://github.com/seu-usuario/conversor-romaneio.git

# Entre na pasta do projeto
cd conversor-romaneio

# Instale as dependências
pip install -r requirements.txt

# Execute o sistema
python app.py
🌐 Acesso

Após iniciar o sistema:

Local: http://localhost:5000
Rede: http://SEU-IP:5000
🎯 Como usar
1. Selecione a pasta raiz

Escolha a pasta que contém os arquivos Excel.

2. Inicie a conversão

Clique no botão "INICIAR CONVERSÃO".

3. Acompanhe o progresso

O sistema exibirá:

Barra de progresso
Logs em tempo real
Estatísticas de conversão
Arquivos convertidos
Possíveis falhas
4. Resultado final

Ao término da execução serão exibidos:

✅ Total convertido
❌ Quantidade de erros
⏱ Tempo total de execução
⚙️ Funcionamento

O sistema:

Busca automaticamente todos os arquivos .xlsx e .xls
Percorre todas as subpastas
Gera PDFs na mesma localização dos arquivos originais
Sobrescreve PDFs existentes automaticamente
Abre os arquivos Excel em modo somente leitura
Fecha cada processo individualmente
Não interfere em outras instâncias do Excel abertas no computador
📁 Exemplo de Estrutura
Z:\CLIENTES
├── CLIENTE_A
│   ├── pedido.xlsx  → pedido.pdf
│   └── fatura.xlsx  → fatura.pdf
│
└── CLIENTE_B
    └── romaneio.xls → romaneio.pdf
📝 Logs

Os logs são exibidos em tempo real diretamente na interface web para facilitar o acompanhamento do processo.

Exemplo:

[14:22:10] Convertendo: pedido.xlsx
[14:22:13] PDF gerado com sucesso
[14:22:15] Convertendo: fatura.xlsx
[14:22:18] PDF gerado com sucesso
🔧 Troubleshooting
Problema	Solução
Erro Excel.Application	Verifique se o Microsoft Excel está instalado
Permissão negada	Execute o sistema como administrador
Porta 5000 em uso	Altere a porta no arquivo app.py
Conversão não inicia	Verifique se os arquivos estão fechados
📄 Licença

Projeto desenvolvido para uso interno empresarial.

👨‍💻 Autor

Anderson Figuero
Desenvolvimento Full Stack

📅 Versão

1.0.0 — 2026

📄 docs/manual.md
# Manual do Usuário — Conversor de Romaneio

## 📌 Introdução

O Conversor de Romaneio é uma ferramenta desenvolvida para automatizar a conversão de arquivos Excel em PDF de forma rápida, segura e organizada.

O sistema mantém automaticamente toda a estrutura original das pastas e permite acompanhar o processo em tempo real através da interface web.

---

# 🚀 Iniciando o Sistema

Execute o arquivo:

```bash
python app.py

Após iniciar, o terminal exibirá algo semelhante:

============================================================
CONVERSOR ROMANEIO - SOBRESCREVE PDFs EXISTENTES
============================================================
📍 Local: http://localhost:5000
🌐 Rede: http://192.168.1.100:5000
============================================================
🌐 Acessando a Interface

Abra o navegador e acesse um dos endereços exibidos no terminal.

Exemplo:

http://localhost:5000
http://192.168.1.100:5000
📁 Selecionando a Pasta
Clique em "Escolher Pasta"
Selecione a pasta raiz contendo os arquivos Excel
▶️ Iniciando a Conversão

Clique em:

INICIAR CONVERSÃO

O sistema iniciará automaticamente o processamento de todos os arquivos encontrados.

📊 Acompanhando o Processo

Durante a execução você poderá visualizar:

Barra de progresso
Quantidade de arquivos processados
Arquivos convertidos
Falhas de conversão
Logs em tempo real
✅ Resultado Final

Ao finalizar o processo, o sistema exibirá:

Total de arquivos convertidos
Quantidade de falhas
Tempo total de execução
📁 Exemplo de Estrutura
Z:\CLIENTES
├── CLIENTE_A
│   ├── pedido.xlsx  → pedido.pdf
│   └── fatura.xlsx  → fatura.pdf
│
└── CLIENTE_B
    └── romaneio.xls → romaneio.pdf
⚠️ Observações Importantes
PDFs existentes serão sobrescritos automaticamente
O Excel é aberto em modo somente leitura
O sistema fecha apenas as instâncias criadas por ele
Outros arquivos Excel abertos não são afetados
🔧 Solução de Problemas
Problema	Solução
Excel não abre	Verifique se o Microsoft Excel está instalado
Erro de permissão	Execute o sistema como administrador
Conversão falha	Verifique se o arquivo está corrompido
Porta ocupada	Altere a porta no app.py
👨‍💻 Suporte

Em caso de dúvidas ou melhorias, entre em contato com o desenvolvedor do sistema.