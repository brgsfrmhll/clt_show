# CLT SHOW — V12 refatorado

Jogo de perguntas e respostas em Python + NiceGUI, com visual de quiz de TV.

## O que foi melhorado nesta versão

- UI consolidada em um tema único, com cards de vidro, botões consistentes e tipografia mais forte.
- Home menos carregada e sem fundo “manchado”.
- Tela do jogador mais limpa, centralizada e responsiva.
- Tela do jogo com topbar, timer, pergunta, alternativas e ajudas visualmente padronizadas.
- Modal das cartas com layout mais estável em desktop e mobile.
- Tela de configurações mais profissional, com upload, downloads e ranking organizados.
- Uso opcional de variáveis de ambiente para `HOST`, `PORT` e `STORAGE_SECRET`.

## Como rodar

```bash
python -m venv .venv

# Windows
.venv\Scripts\activate

# Linux/macOS
source .venv/bin/activate

pip install -r requirements.txt
python app.py
```

Acesse:

```text
http://localhost:8080
```

Também é possível trocar a porta:

```bash
PORT=8090 python app.py
```

No Windows PowerShell:

```powershell
$env:PORT="8090"
python app.py
```

## Estrutura

- `app.py`: aplicação NiceGUI completa.
- `template_perguntas_clt_show.xlsx`: modelo para cadastro de perguntas.
- `data/questions.json`: banco local de perguntas.
- `data/scores.json`: ranking local.
- `assets/`: artes SVG/PNG e tema visual.

## Formato da planilha

A aba `Perguntas` deve conter:

| coluna | obrigatório | exemplo |
|---|---:|---|
| pergunta | sim | Qual é o limite diário padrão da jornada? |
| opcao_a | sim | 6 horas |
| opcao_b | sim | 8 horas |
| opcao_c | sim | 10 horas |
| opcao_d | sim | 12 horas |
| correta | sim | B |
| categoria | não | Jornada |
| dificuldade | não | Fácil |
| explicacao | não | Texto opcional para revisão futura |

## Regras implementadas

- Tempo por pergunta = 30 segundos + 1 segundo por palavra.
- O jogador pode selecionar uma resposta e confirmar.
- Se o tempo acabar, confirma a resposta selecionada; se não houver resposta, conta como erro.
- Ajuda por cartas: elimina 0, 1, 2 ou 3 alternativas erradas.
- Ajuda para pular uma pergunta.
- Ajuda para ganhar +60 segundos.
- Ranking local persistido em JSON.
- Reset de score na tela de configurações.
- Importação de perguntas por `.xlsx` ou `.csv`.

## Observações importantes

Este projeto ainda usa JSON local. Para produção real/multiusuário, o melhor caminho é migrar perguntas, pontuação e permissões para PostgreSQL e proteger a tela de configurações com login.


## Versão V8 — UI premium

Esta versão refatora principalmente a camada visual:

- home em estilo game-show premium;
- logo principal usando SVG limpo, sem bloco retangular;
- fundo `bg.svg` redesenhado com palco, arcos e iluminação;
- ranking com card intencional e ícone;
- botões principais maiores, com gradientes e brilho;
- responsividade ajustada para desktop e mobile.

A lógica do jogo e a importação de perguntas foram preservadas.


## V12

- Layout do jogo corrigido e centralizado.
- Logo oficial aplicado.
- Modal visual para acerto, erro e tempo esgotado.
- Timer com texto limpo e sem valor decimal sobre a barra.


## V14

- Banco de perguntas de férias incluído.
- Rodadas com 15 perguntas aleatórias.
- Escalonamento de dificuldade: fácil, médio, difícil e avançado.
