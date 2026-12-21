GERADOR PNAE COOPERVALES — PROJETO NOVO (BASE ESTÁTICA)

Este pacote é um projeto separado do SIGENAF e não depende de Supabase, login ou senha.

PUBLICAÇÃO NA VERCEL
1. No GitHub, crie um repositório NOVO chamado gerador-pnae-coopervales (não use o repositório antigo projetos pnae).
2. Envie o arquivo index.html deste pacote para a raiz do repositório.
3. Na Vercel, escolha Add New > Project e importe esse novo repositório.
4. Framework Preset: Other. Build Command: deixe vazio. Output Directory: deixe vazio. Install Command: deixe vazio.
5. Clique Deploy. O site é estático e a página inicial é index.html.

O QUE ESTA BASE FAZ
- Abre publicamente sem login.
- Lê arquivos Excel (.xlsx, .xlsm, .xls) no navegador.
- Reconhece as abas LANÇAMENTOS, AGRICULTORES e PRODUTOS e mostra contagens e uma soma preliminar.
- Não envia nem guarda a planilha.

IMPORTANTE
Esta é uma base funcional de leitura, não o gerador definitivo. Ainda não produz o Word aprovado nem executa todas as validações de crédito, CAF, preços e saldos. Não usar para entregar projeto oficial até completar e testar essas etapas.
