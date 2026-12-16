Sistema de Web Scraping e Inteligência de Dados Locais




Ferramenta automatizada de Web Scraping e prospecção de dados B2B desenvolvida para extrair, estruturar e analisar informações públicas de estabelecimentos comerciais por nicho e localização, apresentando os resultados em uma interface web interativa com exportação imediata para planilhas.

Contexto e Motivação

A coleta e estruturação de dados não estruturados da web é uma habilidade essencial para áreas de inteligência de mercado, análise de dados e automação de processos. Este projeto foi construído com o objetivo de aplicar boas práticas de engenharia de dados e automação web na prática, transformando buscas manuais demoradas em um pipeline automatizado, visual e pronto para tomada de decisão.

Funcionalidades Principais

• Busca Parametrizada via Interface Web: Configuração dinâmica de nicho de mercado, cidade/região e limite máximo de registros diretamente pelo navegador, eliminando a dependência do terminal.
• Navegação Automatizada e Dinâmica: Uso do Playwright para interagir com elementos carregados via JavaScript, realizar rolagem controlada de listas e simular o comportamento de navegação real.
• Extração e Limpeza de Dados: Coleta e tratamento de nome do estabelecimento, categoria, avaliação média, volume de avaliações, endereço, telefone/WhatsApp e URL do website.
• Classificação Automática (Filtro de Oportunidade): Identificação automática de empresas com ou sem presença digital (COM SITE / SEM SITE), ordenando os resultados por relevância.
• Acompanhamento em Tempo Real: Barra de progresso dinâmica, feedback de status por registro e painel de métricas consolidadas durante e após a execução.
• Exportação em Memória: Geração instantânea de relatórios nos formatos .xlsx (Excel) e .csv (com encoding utf-8-sig compatível com acentuação no Excel em português), além de atalhos diretos para contato.

Arquitetura e Decisões Técnicas

• Playwright (Sync API): Escolhido no lugar de bibliotecas puramente estáticas (BeautifulSoup/Requests) devido à necessidade de renderizar conteúdo dinâmico e lidar com carregamento assíncrono em páginas modernas.
• Resiliência e Anti-Bloqueio: Implementação de intervalos aleatórios (random.uniform) entre ações, tratamento granular de exceções (try/except) para registros com campos ausentes e opção de execução em modo visível (headless=False) para monitoramento.
• Streamlit + CSS Customizado: Construção de uma interface limpa e utilitária (tema escuro minimalista), garantindo compatibilidade com o loop de eventos assíncronos do Windows (WindowsProactorEventLoopPolicy).
• Pandas & OpenPyXL: Estruturação tabular dos dados extraídos, higienização de strings e serialização direta em buffer (io.BytesIO) para download imediato sem gerar arquivos temporários desnecessários no disco.

Tecnologias Utilizadas

• Linguagem: Python 3.10+
• Automação e Scraping: Playwright
• Interface Web (UI): Streamlit
• Manipulação e Exportação de Dados: Pandas, OpenPyXL






Desenvolvido por [Seu Nome]
• LinkedIn: [Cole o link do seu LinkedIn aqui]
• GitHub: [Cole o link do seu GitHub aqui]
