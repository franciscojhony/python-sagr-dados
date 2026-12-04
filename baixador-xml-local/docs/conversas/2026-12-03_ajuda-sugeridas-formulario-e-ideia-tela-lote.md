# Ajuda, modo Sugeridas, formulário de palavra-chave e ideia da tela em lote no SisGI (03/12/2026)

## O que foi feito (commits 638ac7f e 3f3c9ab)
- **Aba 3, card 2:** botão "❓ Ajuda" com uma janela que explica os 4 modos e os filtros. O tamanho e a cor ficam no CSS (`--ajuda-largura`, `--ajuda-altura`, `--ajuda-topo-1`, `--ajuda-topo-2`).
- **Modo "Sugeridas pelo SISGI":**
  - se a categoria é a mesma e só a subcategoria difere (ou está vazia), corrige a subcategoria pela planilha. Exemplo: MUSC BOVINO sugerido em CARNES vira IN NATURA;
  - categoria diferente continua como divergente;
  - foi testado e aprovado pelo usuário. Se der problema, voltar ao commit anterior a 638ac7f.
- **Formulário "Nova palavra-chave"** (aba 3, card 1), feito com `adicionar_regra` e `listar_categorias` em `categorizador.py`:
  - grava no fim da aba PALAVRAS-CHAVE com ORIGEM = TELA;
  - as listas de categoria e subcategoria vêm da aba CATEGORIAS;
  - recusa palavra repetida, ativa ou desativada;
  - avisa quando o Excel está aberto e grava numa cópia antes de substituir;
  - recria as listas suspensas, que o openpyxl perde ao salvar.
  - Testado com FILEZINHO SUINO, que entrou na linha 1548 e foi categorizado no SISGI.
- **Decisão do usuário:** ele mesmo vai desativar ou zerar as regras quando começar a produção. As 616 regras da NUTRIÇÃO (PLANILHA 44) são de fonte confiável. O script 44 precisa rodar na produção antes.

## Ideia guardada para depois: tela "Categorizar em lote" no SisGI (PHP)
**Situação:** só a ideia, ainda não decidida. Por enquanto, só o usuário usa o projeto Python e não há outros usuários. Retomar quando ele pedir.

**Como seria (Despesas › Categorizar em lote):**
1. Busca por palavra-chave na descrição, com filtros de mês, escola e situação (sem categoria, sugerida, conferida, todas).
2. Prévia dos itens encontrados: descrição, escola, nota, valor, categoria e subcategoria atuais, e uma caixa de seleção em cada um (todas marcadas no início).
3. Escolha da categoria e da subcategoria de destino, em listas que vêm do banco.
4. Confirmação com a contagem, por exemplo "38 itens, 12 já conferidos serão trocados", e gravação pela mesma lógica da ação `categorizar_lote` (token, acesso do usuário, registro de quem gravou).

**Pontos a decidir:**
- **Fonte das regras:**
  - *simples:* a tela só corrige os itens, e as regras continuam na planilha do baixador;
  - *completo:* uma tabela de palavras-chave no SisGI, com a opção "salvar também como regra". O baixador passaria a ler as regras do banco, e a planilha viraria só exportação.
  - A recomendação foi começar pelo simples.
- **Segurança contra troca em massa:** palavras curtas pegam itens demais (ex.: ÓLEO em "micro óleo"). Usar a prévia com seleção, uma confirmação reforçada para itens já conferidos e, de preferência, um registro do que foi trocado para permitir desfazer.
- **Entrega no SisGI:**
  - página nova com as permissões: script novo (o próximo número livre, provavelmente 45), entradas em 09_paginas e 10_funcoes_paginas e no `diagnosticoRequisitosBanco()`;
  - teste na homologação;
  - cópia dos arquivos para o `z:\`.
- **Antes de implementar:** mostrar um esboço da tela ao usuário, como foi feito com a aba 3.

## Rede (respostas, nada foi feito)
- **Rodar em rede só pelo navegador, sem agente:** o Selenium abriria o Chrome no servidor, onde ninguém faz o login no SISGI nem resolve a verificação anti-robô. Seria preciso:
  - aba 1: baixar por API (`nfe-xml/baixar_xml_meudanfe_api.ipynb`) ou pela distribuição de DF-e da SEFAZ;
  - abas 2 e 3: falar com o SISGI direto, por token, ou levar essas abas para dentro do SISGI;
  - no programa: login, uma tarefa por usuário, envio e download de arquivos;
  - na instalação: waitress, serviço do Windows com o NSSM, firewall e HTTPS pelo IIS.
- **O modelo com agente** já existe em `baixador-xml-rede`, só para o download.
- **Decisão:** continua local, só com o usuário.

## Planilha de produção (tarde de 03/12)
- **Ajuste:** `categorizador.py` acha as colunas CATEGORIA, SUBCATEGORIA e LISTA_CATEGORIAS da aba CATEGORIAS pelo nome do cabeçalho, em qualquer posição.
  - A coluna LISTA_CATEGORIAS (oculta) só alimenta a lista suspensa de CATEGORIA no Excel.
  - Para acrescentar uma categoria: as linhas de categoria e subcategoria nas colunas A e B e o nome da categoria na LISTA_CATEGORIAS.
- **Troca feita pelo usuário:**
  - `categorias_despesas.xlsx` passou a ser a planilha de **produção**: começou zerada, só com ALIMENTAÇÃO (3 subcategorias), e as regras entram pelo formulário. A 1ª regra é CARNE BOVINA.
  - A planilha antiga, de homologação, com 1.531 regras e 8 categorias, ficou como `categorias_despesas - Copia.xlsx`. O programa não a usa; serve só de consulta.
  - A coluna "ITENS NO HISTÓRICO" foi excluída.
  - `criterios_categorizacao.xlsx` foi apagado, e a menção a ele saiu do LEIA-ME.

## Para continuar (próxima conversa)
- O usuário segue cadastrando as palavras-chave de ALIMENTAÇÃO pelo formulário e testando a categorização.
- **Antes de categorizar na produção:**
  - executar o **script 44** na produção;
  - trocar o endereço do SISGI na aba 3 para o da produção.
- Quando quiser outras categorias, acrescentá-las na aba CATEGORIAS (A/B e LISTA_CATEGORIAS) com os nomes iguais aos do SISGI de produção.

## Teste final (04/12/2026)
- Com a planilha de produção zerada, o usuário criou a palavra-chave BATATA INGLESA pelo formulário.
- Categorizou o item com "Sugeridas pelo SISGI" e depois com "Corrigir todos os itens". Funcionou como o esperado.
- O projeto fica pausado até surgirem novas ideias. Os pendentes estão na seção "Para continuar" acima.

## Lista de categorias automática (retomada em 04/12/2026)
- **Lista suspensa de CATEGORIA:** a coluna CATEGORIA da aba PALAVRAS-CHAVE voltou a ter a lista. Ela vem da coluna oculta **LISTA_CATEGORIAS** da aba CATEGORIAS (hoje a coluna C).
- **Quem mantém a coluna:** o programa, que grava as categorias da coluna A sem repetição. Se a coluna não existir, ele a cria.
- **Quando a lista é refeita:** ao clicar em "Abrir no Excel" (função `atualizar_listas`) e ao adicionar uma regra pelo formulário.
- **Aviso na planilha:** comentários em CATEGORIAS!A1 e C1 dizem para não apagar a coluna. O programa os recria a cada atualização.
- **Para criar uma categoria nova:** basta incluir as linhas nas colunas A e B da aba CATEGORIAS.
