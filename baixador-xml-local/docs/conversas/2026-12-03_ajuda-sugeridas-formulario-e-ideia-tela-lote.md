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
