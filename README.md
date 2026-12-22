# DRE do Escritório

App de gestão financeira da Ricardo Scharff Assessoria Contábil: DRE a partir dos extratos,
conciliação bancária, Livro Caixa, pagamentos de guias e fatura do cartão. Login e dados
compartilhados entre os gestores pela nuvem (Supabase), com histórico de ações por usuário.

## Instalar (uma vez em cada computador)

Baixe [Instalar-DRE-do-Escritorio.bat](https://raw.githubusercontent.com/escritorioscharff-star/dre-escritorio./main/Instalar-DRE-do-Escritorio.bat)
(botão direito > "Salvar link como") e dê dois cliques. Ele instala o Python se faltar,
as bibliotecas e cria os atalhos.

## Atualizações

O app instalado confere esta branch `main`. Quando o `VERSAO` em `versao.py` fica maior que o
da versão instalada, ele oferece atualizar e troca os arquivos sozinho, sem reinstalar.
Os dados ficam em `%APPDATA%\DRE-RS` e não são tocados.

Para lançar uma versão: altere o código, suba `VERSAO` em `versao.py`, anote em `NOVIDADES.md`
e faça push na `main`.
