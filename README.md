# Atualização das bases NPS (B2C DMA e AR)

Todo mês a empresa terceira envia duas bases: **B2C + DMA** e **AR**. Você as salva, com os
mesmos nomes de sempre, nas pastas sincronizadas do SharePoint. Este projeto compara o
`ID_PESQUISA` de cada linha com a base que alimenta o Power BI e **insere só os registros que
ainda não existem**. Depois, atualiza a Análise Crítica.

A regra de negócio é a mesma do projeto validado. O que mudou é a proteção ao redor dela.

---

## 1. Como usar

| Arquivo | Para quê |
|---|---|
| `simular.bat` | Só analisa e mostra o que seria inserido. **Não altera nada.** Use sempre que tiver dúvida. |
| `executar_manual.bat` | Mostra o resumo e pergunta `S/N` antes de inserir (igual ao fluxo antigo). |
| `executar_pipeline.bat` | Sem perguntas. **É este que vai no Agendador de Tarefas.** |
| `instalar_ambiente.bat` | Cria a `.venv` e instala as dependências (só na primeira vez / em outra máquina). |

Linha de comando equivalente:

```
.venv\Scripts\python.exe pipeline_nps.py                       # interativo
.venv\Scripts\python.exe pipeline_nps.py --simular             # só analisa
.venv\Scripts\python.exe pipeline_nps.py --auto                # sem perguntas
.venv\Scripts\python.exe pipeline_nps.py --auto --somente ads  # só um processo (ads | ar | analise)
```

### Primeira vez (faça nesta ordem)

1. Copie a pasta do projeto para a máquina (sem a `.venv`) e rode `instalar_ambiente.bat`.
2. Rode `simular.bat`. Leia o resultado: os **AVISOS** de "colunas ausentes no fornecedor" listam
   as colunas da sua base que o fornecedor não envia. Se isso é esperado, copie a lista para
   `colunas_fora_do_fornecedor` no `config.py` do processo (os avisos somem).
3. Teste a gravação numa **cópia** (veja a seção 6) antes de rodar na base oficial.
4. Só então configure o Agendador.

---

## 2. O que o projeto verifica

Qualquer **ERRO** interrompe aquele processo **antes de tocar na base**. **AVISO** não bloqueia
(a menos que `AUTO_BLOQUEAR_SE_AVISO = True`), mas fica no log e na notificação.

| Verificação | Nível |
|---|---|
| Arquivo não existe, está vazio (0 bytes), não é `.xlsx`, ou BI e fornecedor são o mesmo arquivo | ERRO |
| Base histórica ou do fornecedor sem registros (aba errada, arquivo incompleto) | ERRO |
| `ID_PESQUISA` ausente em qualquer das bases | ERRO |
| Coluna mapeada (ex.: `JUST_COMPLETA`) não veio no fornecedor: o layout mudou | ERRO |
| Fornecedor enviou a coluna original **e** a renomeada ao mesmo tempo; colunas repetidas | ERRO |
| Linhas do fornecedor sem ID | ERRO |
| Mesmo ID repetido no fornecedor com conteúdo diferente | ERRO |
| Novos registros acima de 30% da base histórica (`max_percentual_novos`) ou do limite absoluto | ERRO |
| Regras do `config.py`: `colunas_nao_nulas`, `regras_intervalo` (ex.: nota de 0 a 10) | ERRO |
| Cabeçalho da planilha diferente do lido, ou última linha com ID diferente do esperado (linhas em branco, filtro) | ERRO (nada é gravado) |
| Colunas do BI que o fornecedor não enviou / colunas novas do fornecedor (serão ignoradas) | AVISO |
| Coluna normalmente preenchida que veio quase vazia no lote novo | AVISO |
| Coluna numérica ou de data no histórico que veio como texto no lote novo | AVISO |
| Linhas 100% idênticas repetidas no fornecedor (inseridas uma vez só) | AVISO |
| IDs duplicados já existentes na base do BI | AVISO |
| Muitos IDs do BI que sumiram do fornecedor (>2%) | AVISO (abaixo disso, só INFO no log) |
| Excel alterou valores ao gravar (texto cortado, data, erro de fórmula) | AVISO |
| Tabela do Excel que não cobre as linhas novas | AVISO |

**Comparação de ID tolerante a tipo:** `123456`, `"123456"`, `123456.0` e `" 123456 "` são tratados
como o mesmo ID. No projeto original, um ID lido como número num arquivo e como texto no outro
faria *todos* os registros parecerem novos e duplicaria a base.

---

## 3. Como a base é protegida

1. **Backup antes de gravar**, em `backups\<processo>\` (guarda os 12 mais recentes; a pasta fica
   fora do SharePoint). O backup é conferido (tamanho e integridade do `.xlsx`).
2. **Só salva depois de conferir.** Os dados são gravados na planilha aberta, relidos e
   comparados (IDs, quantidade, última linha, e célula a célula). Se algo falhar, o Excel fecha
   **sem salvar** e o arquivo no disco continua exatamente como estava.
3. **Conferência do arquivo salvo.** Depois do `Save`, o arquivo é relido: precisa ter
   `histórico + novos` linhas, as mesmas colunas e todos os IDs antigos e novos. Se não bater, o
   **backup é restaurado automaticamente**.
4. **Excel próprio e invisível.** Não fecha nem reaproveita o Excel que você está usando. Se o
   arquivo estiver aberto por você, o processo espera e tenta de novo (4 tentativas, 30 s de
   intervalo); depois disso falha com mensagem clara, sem gravar.
5. **Instância única.** Duas execuções simultâneas (ex.: manual + agendada) são impedidas por uma
   trava em `estado\pipeline.lock` (considerada velha após 3 h).
6. **Textos protegidos.** Texto começando com `=`, `+`, `-`, `@` e códigos com zero à esquerda
   (`00123`) são gravados como texto, e não como fórmula/número.
7. **Colunas vazias não são sobrescritas.** Colunas que o fornecedor não envia ficam intocadas, o
   que preserva fórmulas e preenchimento automático de tabela.

---

## 4. Agendador de Tarefas do Windows

1. *Criar Tarefa* (não "Criar Tarefa Básica").
2. **Geral:** nome `Atualizar bases NPS`; marque **"Executar somente quando o usuário estiver
   conectado"** (o Excel e o Outlook por COM precisam de sessão de usuário; não use "executar
   estando o usuário conectado ou não").
3. **Disparadores:** escolha conforme seu fluxo. O processo é idempotente: rodar sem arquivo novo
   resulta em "nenhum registro novo". Duas opções que funcionam bem:
   - diária, em dias úteis, num horário em que a pasta já esteja sincronizada; ou
   - mensal, em um dia/horário depois de você salvar as bases novas.
4. **Ações:** *Iniciar um programa* →
   - Programa/script: `C:\caminho\do\projeto\nps-data-update\executar_pipeline.bat`
   - Iniciar em: `C:\caminho\do\projeto\nps-data-update`
5. **Condições:** desmarque "Iniciar somente se o computador estiver ligado na energia CA" se for notebook.
6. **Configurações:** marque "Parar a tarefa se ela for executada por mais de" **1 hora** (protege
   contra o Excel travado numa atualização de consulta) e "Não iniciar nova instância" se já em execução.

**Códigos de saída** (coluna "Resultado da última execução"): `0` ok · `1` falha ou bloqueio por
validação · `2` já em execução · `3` concluído com avisos · `9` ambiente virtual não encontrado.

**Importante:** a máquina precisa estar ligada, com você logado e com a pasta do SharePoint
sincronizada. Marque a pasta como **"Sempre manter neste dispositivo"** no OneDrive para os
arquivos não ficarem só na nuvem.

---

## 5. Logs, histórico e avisos

Pasta `logs\`:

| Arquivo | Conteúdo |
|---|---|
| `pipeline.log` | Tudo, em ordem cronológica (rotativo). |
| `ads_update.log`, `ar.log`, `analise_critica_update.log` | Um por processo, mesmos nomes de antes. |
| `agendador.log` | Saída do `.bat` agendado (inclui o código de saída de cada execução). |
| `historico_execucoes.csv` | Uma linha por processo por execução: status, quantidades, avisos, erros, duração. Abre direto no Excel. |

**E-mail opcional:** em `src\shared\config_global.py`, preencha `EMAIL_DESTINO` e o Outlook envia um
resumo quando houver erro ou aviso (e, com `EMAIL_NOTIFICAR_SUCESSO = True`, quando inserir
registros). Falha no envio é só registrada; nunca derruba o pipeline.

Cada linha do log é `data | nível | processo | mensagem`, fácil de pesquisar por `ERROR` ou `WARNING`.

---

## 6. Testar numa cópia (sem risco)

1. Copie para uma pasta de teste, mantendo as subpastas: `BASE GERAL NPS - ADS_DMA - POWER BI.xlsx`,
   `BASE NPS AR.xlsx`, `Jumppi\NPS-B2C-DMA\...`, `Jumppi\NPS-AR\...` e `Analise-Critica\...`.
2. No terminal: `set NPS_PASTA_BASE=C:\Temp\Base_NPS_TESTE`
3. Rode `executar_manual.bat` (ou `.venv\Scripts\python.exe pipeline_nps.py`) na mesma janela e confira o resultado.

---

## 7. Manutenção

```
pipeline_nps.py            orquestrador (modos, códigos de saída, histórico, e-mail)
src/shared/                código comum aos processos
    motor.py               o fluxo: validar -> comparar -> backup -> gravar -> conferir
    validacoes.py          todas as validações (adicione novas aqui)
    consolidacao.py        comparação por ID e montagem dos registros novos
    excel_writer.py        gravação via Excel (COM)
    leitura.py backup.py lock.py retry.py logger.py notificacao.py config_global.py
src/ads_update/            B2C DMA:  config.py (caminhos, mapeamento, regras) + atualizar.py
src/ar_update/             AR:       idem
src/analise_critica/       atualização da Análise Crítica
tests/                     testes automáticos (python -m pytest)
```

**Ajustes comuns, todos no `config.py` do processo:**

- Fornecedor renomeou uma coluna → ajuste `MAPEAMENTO_COLUNAS`.
- Coluna que só você preenche → `colunas_fora_do_fornecedor`.
- Nota fora de 0-10 deve bloquear → `regras_intervalo={"NOTA": (0, 10)}` (use o nome real da coluna).
- Carga legítima maior que 30% da base → aumente `max_percentual_novos` por aquela execução.
- Modo mais rígido (qualquer aviso bloqueia no automático) → `AUTO_BLOQUEAR_SE_AVISO = True` em `config_global.py`.

**Novo processo (outra base):** copie a pasta `ar_update`, ajuste o `config.py` (chave, nome, log,
caminhos, mapeamento) e registre em `pipeline_nps.py`. Nenhuma lógica nova é necessária.

**Rodar os testes** (na máquina de desenvolvimento): `pip install -r requirements-dev.txt` e `python -m pytest`.

---

## 8. Se algo der errado

| Sintoma | O que fazer |
|---|---|
| `BLOQUEADO` com `COLUNA_MAPEADA_AUSENTE` | O fornecedor mudou o layout. Confira o arquivo e ajuste `MAPEAMENTO_COLUNAS`. |
| `BLOQUEADO` com `NOVOS_ACIMA_DO_LIMITE` | Quase sempre é ID em formato diferente ou arquivo errado. Compare os IDs das duas bases. |
| "arquivo em uso" | Feche o Excel com a base aberta e confira se o OneDrive terminou de sincronizar. Se existir `~$nome.xlsx` sobrando na pasta, apague. |
| "Última linha com ID ... esperadas ..." | Há linhas em branco, filtro ou dados soltos abaixo da base. Limpe a aba e rode de novo. Nada foi gravado. |
| "base foi restaurada do backup" | A gravação falhou na conferência e o backup voltou. Veja o log, corrija a causa e rode de novo. |
| Código `2` repetido | Trava esquecida: apague `estado\pipeline.lock`. |
| Restaurar manualmente | Copie o arquivo mais recente de `backups\<processo>\` por cima da base (com o Excel fechado). |

## 9. Limitações conhecidas

- Só **insere** registros novos (como no projeto validado). Não atualiza registros que o fornecedor
  tenha corrigido depois de já terem entrado na base.
- A gravação depende do Excel instalado e de sessão de usuário aberta (limite do Excel via COM).
- A Análise Crítica usa `RefreshAll`. Se uma consulta do Power Query falhar sem esvaziar a tabela,
  o Excel não sinaliza erro; o projeto só detecta tabela vazia/reduzida.
