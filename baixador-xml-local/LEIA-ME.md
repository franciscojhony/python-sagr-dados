# Baixador de XML de NF-e

Aplicação web **local** (roda no seu computador, usada pelo navegador) que baixa os XMLs de NF-e
do site consultadanfe.com a partir das chaves de acesso de uma planilha, importa no SISGI e
categoriza as despesas.

## Requisitos
- **Python 3.9+** (https://www.python.org/downloads/ — no Windows marque "Add python.exe to PATH")
- **Google Chrome** instalado e internet (o driver do Chrome é baixado automaticamente na 1ª vez)

## Como usar
1. **Windows:** dê dois cliques em `iniciar.bat` (ou, no Anaconda Prompt, `python app.py`)  
   **Mac/Linux:** no terminal, `./iniciar.sh`
   (precisa de flask, pandas, openpyxl e selenium; se faltar algum, o programa avisa qual instalar)
2. O navegador abre em `http://127.0.0.1:8765`. Então:
   1. Escolha a planilha (.xlsx/.csv) e confirme a coluna da chave (ex.: `CHAVE_ACESSO_NOTA`)
   2. Informe a linha inicial e final (ex.: 1753 a 1802). A linha 1 é a primeira nota (o cabeçalho não conta)
   3. Escolha a pasta onde salvar os XMLs
   4. Clique em **Executar**
3. Uma janela do Chrome abre sozinha. **Não a feche.** Se aparecer a verificação anti-robô (Cloudflare),
   resolva na própria janela e o programa continua.

## Etapa 2 — Importar no SISGI (aba "Importar no SISGI")
1. Clique na área (ou arraste os XMLs para ela): eles são copiados para a pasta indicada abaixo
   (ou para `xmls_importar_sisgi` na sua pasta de usuário, se ela estiver vazia). Também dá para escolher
   direto a pasta com os XMLs (o botão "Usar a pasta do download" já preenche).
2. Opcional: filtre por mês de competência ou limite a quantidade (bom para testar).
3. Confira o endereço do SISGI (o padrão é o de **homologação**, `sisgi.hmg…`) e clique em **Importar**.
4. O Chrome abre no SISGI: **faça o login você mesmo**. O programa continua sozinho quando a lista de despesas aparecer.
5. Os XMLs são agrupados pelo mês de emissão e enviados em lotes de até 20. Ao final, clique em OK no aviso do Chrome.
- O que já foi enviado fica em `sisgi_importados.txt` dentro da pasta dos XMLs e não é reenviado
  (marque "Reenviar também os já enviados" para ignorar esse histórico).
- *Apenas simular* mostra quantos arquivos há por mês, sem abrir o Chrome.

## Etapa 3 — Categorizar no SISGI (aba "Categorizar no SISGI")
Dá categoria e subcategoria aos itens das notas pela **descrição do produto**, usando a planilha
`categorias_despesas.xlsx` (nesta pasta).
1. **Planilha:** cada linha da aba *PALAVRAS-CHAVE* diz "se a descrição tiver esta palavra, use esta categoria
   e subcategoria". Clique em *Abrir no Excel* para editar (a aba *LEIA-ME* explica as regras), salve, feche e
   clique em *Conferir*. Em *Testar uma descrição* você vê na hora qual categoria uma descrição receberia.
   O programa usa sempre a `categorias_despesas.xlsx` desta pasta: não renomeie nem mova o arquivo.
   - **Nova palavra-chave** (sem abrir o Excel): informe a palavra, escolha a categoria e a subcategoria
     (as listas vêm da aba *CATEGORIAS*) e clique em *Adicionar*. A linha entra no fim da aba *PALAVRAS-CHAVE*
     com ORIGEM = TELA e a data. A planilha precisa estar **fechada no Excel**. Palavra-chave repetida não é
     gravada: o programa mostra a linha que já existe (para alterá-la, use o Excel). Depois de *Testar* uma
     descrição, o link "usar no formulário" copia a descrição para a palavra-chave (apague o que não for o produto).
2. **Quais itens:** *Sem categoria* (o normal), *Sem subcategoria* ou *Sugeridas pelo SISGI* (confirma
   quando a planilha concorda; se a categoria for a mesma e só a subcategoria diferir, corrige a subcategoria;
   categoria diferente fica como divergente). Dá para filtrar por descrição, mês e escola, e limitar a quantidade.
   - *Corrigir todos os itens*: a planilha prevalece — troca a categoria **até de itens já conferidos** quando
     for diferente da planilha. Serve para corrigir erros antigos (ex.: TE ROSCAVEL lançado como alimento).
     Use junto com *Descrição contém* (ex.: ROSCAVEL) e sempre simule antes. Corrigir o histórico também
     melhora as sugestões do próprio SISGI, que copiam a categoria do último item conferido igual.
3. Clique em **Categorizar**. O Chrome abre no SISGI: **faça o login você mesmo**. O programa lê os itens,
   escolhe a categoria e grava pelo próprio SISGI (com o seu usuário e só dentro do seu acesso).
- **"Apenas simular" vem marcado**: lê o SISGI e gera o relatório sem gravar nada. Confira antes de gravar.
- Itens que nenhuma palavra-chave reconhece **não são alterados**.
- Cada execução gera um relatório Excel em `relatorios_categorizacao/`: o que foi feito item por item e,
  na aba *SEM REGRA*, as descrições não reconhecidas (use-as para acrescentar palavras-chave).
- Para usar na produção, troque o endereço do SISGI. Os nomes das categorias são conferidos com o SISGI
  na hora, então a mesma planilha serve aos dois ambientes.

## Melhorar a planilha com o departamento (lotes da produção)
- `criterios_categorizacao.xlsx`: folha para a reunião. Casos ambíguos (*PARA DECIDIR*), erros já vistos
  (*PARA CONFIRMAR*), definição de cada subcategoria e critérios gerais. As colunas amarelas são para o departamento preencher.
- A cada lote:
  1. Importe as notas (aba 2). **Não grave pela aba 3** nesse lote: quem categoriza é o departamento, no SISGI.
  2. Depois que o departamento categorizar, rode a aba 3 com *Corrigir todos os itens* + mês do lote + **Apenas simular**.
  3. No Anaconda Prompt, nesta pasta: `python comparar_lote.py` (usa o relatório mais recente; ou informe o arquivo).
  4. Abra o `relatorios_categorizacao/comparacao_….xlsx`: acerto da planilha, *REGRAS A CORRIGIR*,
     *NOVAS PALAVRAS-CHAVE* (itens sem regra) e as divergências item a item. Corrija a planilha e rode de novo para ver a melhora.
- Os itens conferidos pelo departamento vão se acumulando em `relatorios_categorizacao/base_treino.csv`,
  a base para treinar o modelo de aprendizado no futuro.

## Dicas
- Rode em lotes pequenos (30–50 notas) para evitar bloqueio. As pausas podem ser ajustadas em *Opções avançadas*.
- Chaves já baixadas (`<chave>.xml` na pasta) são puladas — para completar falhas, execute de novo o mesmo intervalo.
- *Apenas simular* mostra o que seria feito sem abrir o Chrome nem baixar nada.
- Para usar em outro computador, copie esta pasta inteira e rode o iniciador de novo.
- Só este computador acessa a aplicação (escuta em 127.0.0.1). Para encerrar: botão "Encerrar aplicação" ou feche a janela preta.
