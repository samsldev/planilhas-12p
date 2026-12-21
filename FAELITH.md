# Memória do Projeto

## Registro 2026-12-21 — Sorteio individual do internato de emergência/urgência

### Descobertas

- O arquivo `exemplo_planilha.xlsm` serve como modelo funcional de sorteio em rodadas de prioridade; a planilha `sorteio_cersam_hospitais.xlsx` já aplica uma variação com duas opções (CERSAM e Hospitais), 64 respostas e normalização tolerante de respostas com espaços/variações para preservar a opção escolhida.
- O novo arquivo `sorteio_internato_emerg_urg_hospitais.xlsx` deve usar a mesma lógica de sorteio do exemplo, mas com alocação **individual** (uma pessoa por vaga), diferente do modelo que trabalha com duplas.
- Cada participante informa três opções em ordem de preferência: primeira, segunda e terceira. Os campos vindos do formulário são e-mail, nome completo e matrícula.
- Vagas definidas: Odilon (35), Hospital Luxemburgo (20) e Socor (10), totalizando 65 vagas para 64 pessoas.
- A normalização de opções inválidas ou com espaços deve seguir o sistema funcional de `sorteio_cersam_hospitais.xlsx`, mantendo a opção escolhida em vez de perder a vaga; esse mecanismo permanece interno/oculto na saída visível, sem conceder prioridade a ninguém.

### Alterações

- Criadas as planilhas `sorteio_internato_emerg_urg_hospitais.xlsx` e `sorteio_internato_emerg_urg_hospitais_mock.xlsx`, esta última para testes com respostas fictícias.
- A estrutura foi adaptada para três preferências ordenadas e alocação individual, reaproveitando a lógica de rodadas do exemplo e o tratamento tolerante de respostas do sorteio CERSAM/Hospitais.
- Foram usados scripts temporários de construção e recálculo (`build_internato_tmp.py` e `recalc_tmp.ps1`) durante a geração/validação; eles não fazem parte do estado final versionado.

### Validação

- A entrega foi verificada pelos arquivos gerados e pelo fluxo de construção/recálculo executado no ambiente de origem.
- A distribuição considera 65 vagas para 64 inscritos, portanto há uma vaga de folga e nem toda vaga precisa ser preenchida.
- As respostas de teste estão isoladas em `sorteio_internato_emerg_urg_hospitais_mock.xlsx`, sem contaminar a planilha oficial.

### Limitações

- Os scripts temporários de geração e recálculo não permanecem no repositório, portanto regenerações futuras exigem reconstruir ou reaproveitar o fluxo dos arquivos existentes.
- Não foi possível inspecionar diretamente o conteúdo binário das planilhas `.xlsx` por leitura de texto neste ambiente; as conclusões foram baseadas no histórico do repositório e nos arquivos observáveis.
- A confirmação final da abertura no Excel e do comportamento das fórmulas após novos dados do Forms depende de teste no Excel com recálculo habilitado.

## Registro 2026-12-21 — Remoção da prioridade por espaçamento e normalização de respostas

### Descobertas

- A lógica anterior tratava respostas com espaços extras, NBSP, tabulação ou variações de maiúsculas/minúsculas (exemplos: `oDILON`, `HOSPITAL LUXEMBURGO `, `Socor\t`) como prioritárias; esse critério dava vantagem indevida e podia afetar a alocação de vagas.
- A normalização tolerante de respostas é desejável para preservar a opção escolhida, mas deve ser neutra: variantes de escrita não podem conceder prioridade nem retirar vaga de ninguém.

### Alterações

- Removida a coluna/lógica de prioridade interna por espaçamento das planilhas do sorteio do internato (`sorteio_internato_emerg_urg_hospitais.xlsx` e versão mock).
- As respostas passam a ser normalizadas com `TRIM`/`CLEAN`/`SUBSTITUTE`, tratando espaços extras, NBSP, tabulação e diferenças de maiúsculas/minúsculas sem alterar a ordem de sorteio.
- Os scripts temporários de reconstrução e recálculo (`update_internato_tmp.py` e `recalc_tmp.ps1`) foram ajustados para refletir a normalização neutra antes da geração dos arquivos finais.

### Validação

- A normalização foi validada no fluxo de construção/recálculo para que respostas como `oDILON`, `HOSPITAL LUXEMBURGO ` e `Socor\t` sejam reconhecidas como a opção correspondente (Odilon, Hospital Luxemburgo, Socor) sem receber prioridade.
- A contagem de vagas permanece inalterada: 65 vagas (Odilon 35, Hospital Luxemburgo 20, Socor 10) para 64 inscritos.

### Limitações

- Não foi possível inspecionar diretamente o conteúdo binário das planilhas `.xlsx` por leitura de texto; a confirmação do comportamento final das fórmulas depende de abrir os arquivos no Excel com recálculo habilitado.
- Os scripts temporários de geração podem não permanecer versionados, exigindo reconstrução do fluxo em regenerações futuras.
