# Relatório Funil

> **EN:** Python automation that builds the daily collection-funnel report straight from the database (MySQL), updates the day's spreadsheet and cross-checks daily production — with a desktop app, real-time log and tests.

![App rodando no modo demonstração: localiza a Produção Diária, aplica as regras de validação e mostra cada correção no log.](docs/app.png)
<sub>App rodando no modo demonstração: localiza a Produção Diária, aplica as regras de validação e mostra cada correção no log.</sub>

![Planilha do funil atualizada pelo app (dados fictícios).](docs/planilha.png)
<sub>Planilha do funil atualizada pelo app (dados fictícios).</sub>


Automação em Python que monta o relatório diário de funil de cobrança direto do banco de dados, atualiza a planilha do dia e cruza a Produção Diária. Tudo roda em uma execução, com log em tempo real e escolha da rotina.

> Versão anonimizada para portfólio. Cliente, escritório, gestores, servidores e caminhos de rede foram trocados por exemplos fictícios.

## O problema

Montar o funil exigia várias etapas manuais:
- rodar a consulta;
- colar o resultado na planilha do dia;
- acertar o mês e o dia útil;
- formatar os valores;
- cruzar a Produção Diária à mão.

Mesmo assim, o arquivo ainda podia voltar reprovado pelo validador do destinatário. A ferramenta faz tudo em uma execução. Antes de salvar, ela aplica as mesmas regras que o destinatário aplica ao receber o arquivo, então o resultado já sai no formato aceito, com o nome do dia útil correto.

## Como funciona

1. **Consulta** ([queries.py](queries.py)): devolve o funil por gestor, macro região e segmento.
   - Métricas: carteira, discagens, alô, CPC e CPC novo, em quantidade e em valor.
   - Os acionamentos são agregados por cadastro antes do join com a carteira, para o saldo de cada contrato entrar uma vez só.
   - O CPC novo é o CPC de quem não teve CPC nos três meses anteriores.
2. **Planilha do dia**:
   - Localiza a planilha pelo padrão do nome (`<nome-base> -NN DU.xlsm`), aceitando também nomes-base antigos.
   - Confere se a ordem das linhas bate com as colunas de macro e segmento. Se divergir, aborta sem gravar nada, porque a colagem é por posição.
   - Cola a partir da coluna D, corrige o mês, preenche o dia útil e aplica o formato R$.
3. **Produção Diária**:
   - Acha o arquivo mais recente do mês de referência: vence o maior número de DU, entre todos os nomes-base aceitos.
   - Lê uma cópia temporária e localiza as colunas pelo nome do cabeçalho.
   - Descarta as linhas "Balde" e apura propostas, aprovações, pagos, cash e contábil por macro e segmento.
4. **Regras de validação**: aplicadas em cascata, de baixo para cima no funil, para uma correção nunca desfazer a anterior:
   - propostas ≤ CPC + CPC novo (quantidade e valor);
   - CPC + CPC novo ≤ clientes com alô (quantidade e valor);
   - clientes com alô ≤ clientes discados.
5. Salva a planilha com o nome do dia útil e apaga o relatório intermediário.

As correções são rede de segurança, não maquiagem. Com a consulta certa, o esperado é que nenhuma dispare. Se passarem a aparecer no log com frequência, a base ou o mapeamento mudou.

### Duas rotinas

| Rotina | Período da consulta | Produção Diária |
|---|---|---|
| Diária (dias 2 em diante) | mês corrente, até hoje | mês corrente; sem arquivo, as colunas ficam zeradas (nunca usa o mês anterior como se fosse de hoje) |
| 1º dia do mês | mês anterior inteiro | último arquivo do mês que está fechando |

O dia útil é o último antes de hoje, descontando fins de semana e feriados nacionais (biblioteca `holidays`). Feriados locais entram em `FERIADOS_EXTRAS`.

## Rodar sem banco (demonstração)

```powershell
pip install -r requirements.txt
python gerar_exemplos.py
python funil.py --demo
python funil.py --demo --rotina primeiro-dia
```

O `gerar_exemplos.py` cria em `exemplos/` uma planilha do dia com o nome-base antigo e dois arquivos de Produção Diária com nomes diferentes. O resultado da consulta vem de [demo.py](demo.py). Cada uma das quatro linhas cai numa situação diferente das regras, e o log mostra cada correção.

## Uso real

1. Copie `.env.example` para `.env` e preencha:
   - credenciais do banco (de preferência um usuário só de leitura);
   - código da carteira;
   - pastas e nomes-base dos arquivos.
2. `python testar_conexao.py` confere a conexão.
3. `python app_relatorios.py` abre a janela: escolha a rotina e clique em **Iniciar**.
   - **Parar** encerra no próximo ponto seguro, sem deixar a planilha pela metade.
   - **Cancelar** derruba a conexão para interromper na hora.

Para o executável, rode `build.bat`. O `.env` e o logo opcional (`FUNIL_LOGO`, GIF animado ou PNG) ficam ao lado do `.exe`.

## Arquivos

| Arquivo | O que é |
|---|---|
| `app_relatorios.py` | Janela (Tkinter): rotina, destino, status da Produção Diária, log |
| `funil.py` | Núcleo: localização dos arquivos, datas, Produção Diária, colagem e regras; modo `--demo` |
| `queries.py` | As duas consultas, com carteira e nome do escritório vindos da configuração |
| `config.py` | Pastas, nomes-base e logo, lidos do `.env` |
| `demo.py`, `gerar_exemplos.py` | Resultado de consulta e arquivos fictícios |
| `testar_conexao.py` | Teste rápido do acesso ao banco |
| `tests/` | 28 testes: dias úteis e feriados, busca dos arquivos, Produção Diária, regras, trava de ordem, rotina do 1º dia |

```powershell
python -m pytest
```
