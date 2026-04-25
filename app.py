from nicegui import ui, app, events
from pathlib import Path
import csv
import json
import os
import random
import re
import shutil
import unicodedata
from datetime import datetime
from typing import Any, Dict, List, Optional

try:
    from openpyxl import load_workbook
except Exception:
    load_workbook = None

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
UPLOAD_DIR = BASE_DIR / "uploads"
ASSET_DIR = BASE_DIR / "assets"
QUESTIONS_FILE = DATA_DIR / "questions.json"
SCORES_FILE = DATA_DIR / "scores.json"
TEMPLATE_FILE = BASE_DIR / "template_perguntas_clt_show.xlsx"
CONFIG_PASSWORD = os.getenv("CONFIG_PASSWORD", "6105/*")

DATA_DIR.mkdir(exist_ok=True)
UPLOAD_DIR.mkdir(exist_ok=True)

ROUND_SIZE = 15
LEVELS = [100, 200, 300, 500, 800, 1200, 1800, 2500, 3500, 5000, 7500, 10000, 15000, 25000, 50000]
LETTERS = ["A", "B", "C", "D"]

DEFAULT_QUESTIONS = [
    {
        "pergunta": "Qual documento formaliza o vínculo empregatício quando há relação de emprego regida pela CLT?",
        "opcoes": ["Contrato de trabalho", "Nota fiscal avulsa", "Ordem de compra", "Recibo simples"],
        "correta": "A",
        "categoria": "Conceitos básicos",
        "dificuldade": "Fácil",
        "explicacao": "A relação celetista é formalizada pelo contrato de trabalho e registro correspondente.",
    },
    {
        "pergunta": "Em regra geral, qual é o limite diário de jornada previsto para empregados urbanos antes de horas extras?",
        "opcoes": ["6 horas", "8 horas", "10 horas", "12 horas"],
        "correta": "B",
        "categoria": "Jornada",
        "dificuldade": "Fácil",
        "explicacao": "A jornada padrão é de 8 horas diárias, salvo regimes específicos.",
    },
    {
        "pergunta": "Qual adicional mínimo costuma incidir sobre a hora extra em dias normais?",
        "opcoes": ["10%", "25%", "50%", "100%"],
        "correta": "C",
        "categoria": "Remuneração",
        "dificuldade": "Médio",
        "explicacao": "A Constituição prevê adicional mínimo de 50% sobre a hora normal.",
    },
    {
        "pergunta": "O que significa FGTS?",
        "opcoes": ["Fundo Geral de Tributação Social", "Fundo de Garantia do Tempo de Serviço", "Folha Geral de Trabalho Semanal", "Fator Garantidor de Terceiros e Sindicatos"],
        "correta": "B",
        "categoria": "Benefícios",
        "dificuldade": "Fácil",
        "explicacao": "FGTS é o Fundo de Garantia do Tempo de Serviço.",
    },
    {
        "pergunta": "Qual período aquisitivo dá direito às férias do empregado?",
        "opcoes": ["6 meses", "9 meses", "12 meses", "24 meses"],
        "correta": "C",
        "categoria": "Férias",
        "dificuldade": "Fácil",
        "explicacao": "Após cada período de 12 meses de vigência do contrato, o empregado adquire direito às férias.",
    },
]


def load_json(path: Path, default: Any) -> Any:
    if not path.exists():
        save_json(path, default)
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        backup = path.with_suffix(f".corrompido_{datetime.now():%Y%m%d_%H%M%S}.json")
        shutil.copy2(path, backup)
        save_json(path, default)
        return default


def save_json(path: Path, data: Any) -> None:
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)


def normalize_letter(value: Any) -> str:
    txt = str(value or "").strip().upper()
    if txt in LETTERS:
        return txt
    map_words = {
        "1": "A",
        "2": "B",
        "3": "C",
        "4": "D",
        "OPCAO_A": "A",
        "OPÇÃO_A": "A",
        "OPCAO A": "A",
        "OPÇÃO A": "A",
        "OPCAO_B": "B",
        "OPÇÃO_B": "B",
        "OPCAO B": "B",
        "OPÇÃO B": "B",
        "OPCAO_C": "C",
        "OPÇÃO_C": "C",
        "OPCAO C": "C",
        "OPÇÃO C": "C",
        "OPCAO_D": "D",
        "OPÇÃO_D": "D",
        "OPCAO D": "D",
        "OPÇÃO D": "D",
    }
    return map_words.get(txt, "")


def validate_question(q: Dict[str, Any]) -> Optional[str]:
    if not q.get("pergunta") or len(str(q["pergunta"]).strip()) < 5:
        return "pergunta vazia ou curta demais"
    options = q.get("opcoes") or []
    if len(options) != 4 or any(not str(o).strip() for o in options):
        return "a pergunta precisa ter 4 opções preenchidas"
    if q.get("correta") not in LETTERS:
        return "coluna correta deve ser A, B, C ou D"
    return None


def parse_xlsx(path: Path) -> List[Dict[str, Any]]:
    if load_workbook is None:
        raise RuntimeError("openpyxl não está instalado. Rode: pip install -r requirements.txt")

    wb = load_workbook(path, data_only=True)
    ws = wb["Perguntas"] if "Perguntas" in wb.sheetnames else wb.active
    headers = [str(c.value or "").strip().lower() for c in ws[1]]
    required = ["pergunta", "opcao_a", "opcao_b", "opcao_c", "opcao_d", "correta"]
    missing = [h for h in required if h not in headers]
    if missing:
        raise ValueError(f"Colunas obrigatórias ausentes: {', '.join(missing)}")

    idx = {h: headers.index(h) for h in headers if h}
    questions = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not any(row):
            continue
        q = {
            "pergunta": str(row[idx["pergunta"]] or "").strip(),
            "opcoes": [
                str(row[idx["opcao_a"]] or "").strip(),
                str(row[idx["opcao_b"]] or "").strip(),
                str(row[idx["opcao_c"]] or "").strip(),
                str(row[idx["opcao_d"]] or "").strip(),
            ],
            "correta": normalize_letter(row[idx["correta"]]),
            "categoria": str(row[idx["categoria"]] or "").strip() if "categoria" in idx else "",
            "dificuldade": str(row[idx["dificuldade"]] or "").strip() if "dificuldade" in idx else "",
            "explicacao": str(row[idx["explicacao"]] or "").strip() if "explicacao" in idx else "",
        }
        err = validate_question(q)
        if err:
            raise ValueError(f"Erro na linha {len(questions) + 2}: {err}")
        questions.append(q)

    if not questions:
        raise ValueError("Nenhuma pergunta válida encontrada.")
    return questions


def parse_csv_file(path: Path) -> List[Dict[str, Any]]:
    raw = path.read_text(encoding="utf-8-sig")
    first_line = raw.splitlines()[0] if raw.splitlines() else ""
    delimiter = ";" if first_line.count(";") >= first_line.count(",") else ","

    with path.open("r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f, delimiter=delimiter))

    questions = []
    for i, row in enumerate(rows, start=2):
        q = {
            "pergunta": str(row.get("pergunta", "")).strip(),
            "opcoes": [str(row.get(f"opcao_{x.lower()}", "")).strip() for x in LETTERS],
            "correta": normalize_letter(row.get("correta")),
            "categoria": str(row.get("categoria", "")).strip(),
            "dificuldade": str(row.get("dificuldade", "")).strip(),
            "explicacao": str(row.get("explicacao", "")).strip(),
        }
        err = validate_question(q)
        if err:
            raise ValueError(f"Erro na linha {i}: {err}")
        questions.append(q)

    if not questions:
        raise ValueError("Nenhuma pergunta válida encontrada.")
    return questions


def import_questions(path: Path) -> int:
    suffix = path.suffix.lower()
    if suffix in [".xlsx", ".xlsm"]:
        questions = parse_xlsx(path)
    elif suffix == ".csv":
        questions = parse_csv_file(path)
    else:
        raise ValueError("Formato não suportado. Envie .xlsx ou .csv.")

    normalized = []
    for i, q in enumerate(questions, start=1):
        q["id"] = i
        normalized.append(q)
    save_json(QUESTIONS_FILE, normalized)
    return len(normalized)


def get_questions() -> List[Dict[str, Any]]:
    return load_json(QUESTIONS_FILE, DEFAULT_QUESTIONS)


def get_scores() -> List[Dict[str, Any]]:
    return load_json(SCORES_FILE, [])


def save_score(player: str, points: int, correct: int, total: int) -> None:
    scores = get_scores()
    scores.append(
        {
            "jogador": player,
            "pontos": points,
            "acertos": correct,
            "total": total,
            "data": datetime.now().strftime("%d/%m/%Y %H:%M"),
        }
    )
    scores = sorted(scores, key=lambda x: x.get("pontos", 0), reverse=True)[:50]
    save_json(SCORES_FILE, scores)


def reset_scores() -> None:
    save_json(SCORES_FILE, [])


def question_time(question: str) -> int:
    words = re.findall(r"\w+", question or "")
    return 30 + len(words)


def strip_accents(value: str) -> str:
    normalized = unicodedata.normalize("NFKD", str(value or ""))
    return "".join(ch for ch in normalized if not unicodedata.combining(ch)).lower().strip()


def question_difficulty(question: Dict[str, Any]) -> str:
    raw = strip_accents(question.get("dificuldade", ""))
    category = strip_accents(question.get("categoria", ""))

    if "avanc" in raw or "avanc" in category or "faculdade" in category:
        return "Avançado"
    if "dific" in raw or "pegadinha" in category or "caso" in category:
        return "Difícil"
    if "medio" in raw or "intermedi" in category or "situac" in category:
        return "Médio"
    if "facil" in raw or "basico" in category:
        return "Fácil"
    return "Médio"


def select_round_questions(all_questions: List[Dict[str, Any]], round_size: int = ROUND_SIZE) -> List[Dict[str, Any]]:
    """Seleciona perguntas aleatórias em curva de dificuldade.

    Ordem-alvo de 15 perguntas:
    - 1 a 4: fáceis
    - 5 a 8: médias
    - 9 a 12: difíceis
    - 13 a 15: avançadas

    Se algum grupo não tiver perguntas suficientes, o algoritmo completa com
    perguntas restantes sem repetir.
    """
    if not all_questions:
        return []

    round_size = min(round_size, len(all_questions), len(LEVELS))
    difficulty_plan = (["Fácil"] * 4 + ["Médio"] * 4 + ["Difícil"] * 4 + ["Avançado"] * 3)[:round_size]

    buckets: Dict[str, List[Dict[str, Any]]] = {"Fácil": [], "Médio": [], "Difícil": [], "Avançado": []}
    for q in all_questions:
        buckets.setdefault(question_difficulty(q), []).append(q)

    for bucket in buckets.values():
        random.shuffle(bucket)

    selected: List[Dict[str, Any]] = []
    used_ids = set()
    fallback_order = {
        "Fácil": ["Médio", "Difícil", "Avançado"],
        "Médio": ["Fácil", "Difícil", "Avançado"],
        "Difícil": ["Avançado", "Médio", "Fácil"],
        "Avançado": ["Difícil", "Médio", "Fácil"],
    }

    def draw_from(label: str) -> Optional[Dict[str, Any]]:
        for candidate_label in [label] + fallback_order.get(label, []):
            bucket = buckets.get(candidate_label, [])
            while bucket:
                candidate = bucket.pop()
                marker = candidate.get("id") or id(candidate)
                if marker not in used_ids:
                    used_ids.add(marker)
                    return candidate
        return None

    for target in difficulty_plan:
        question = draw_from(target)
        if question:
            selected.append(question)

    if len(selected) < round_size:
        remaining = [q for q in all_questions if (q.get("id") or id(q)) not in used_ids]
        random.shuffle(remaining)
        selected.extend(remaining[: round_size - len(selected)])

    return selected


class GameSession:
    def __init__(self, player: str):
        all_questions = get_questions()
        self.player = player.strip() or "Jogador"
        self.questions = select_round_questions(all_questions, ROUND_SIZE)
        self.index = 0
        self.points = 0
        self.correct = 0
        self.selected: Optional[int] = None
        self.disabled_options = set()
        self.used_help = {"cards": False, "skip": False, "time": False}
        self.remaining = question_time(self.current["pergunta"])
        self.finished = False

    @property
    def current(self) -> Dict[str, Any]:
        return self.questions[self.index]

    @property
    def level_points(self) -> int:
        return LEVELS[min(self.index, len(LEVELS) - 1)]

    def next_question(self) -> None:
        self.index += 1
        self.selected = None
        self.disabled_options = set()
        if self.index >= len(self.questions):
            self.finished = True
            save_score(self.player, self.points, self.correct, len(self.questions))
            return
        self.remaining = question_time(self.current["pergunta"])

    def answer(self, idx: Optional[int]) -> bool:
        correct_idx = LETTERS.index(self.current["correta"])
        ok = idx == correct_idx
        if ok:
            self.points += self.level_points
            self.correct += 1
        else:
            self.finished = True
            save_score(self.player, self.points, self.correct, len(self.questions))
        return ok


def money(value: int) -> str:
    return f"R$ {int(value):,}".replace(",", ".")


def render_shell() -> None:
    ui.add_head_html(
        """
        <link rel="preconnect" href="https://fonts.googleapis.com">
        <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
        <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700;800;900&family=Oswald:wght@600;700&display=swap" rel="stylesheet">
        <style>
            :root {
                --bg: #030814;
                --bg-2: #07152d;
                --panel: rgba(5, 17, 42, .76);
                --panel-strong: rgba(4, 12, 31, .92);
                --line: rgba(255, 211, 93, .36);
                --line-blue: rgba(70, 188, 255, .28);
                --gold: #f6c945;
                --gold-2: #b66b08;
                --blue: #2bc5ff;
                --cyan: #67e8ff;
                --text: #f7fbff;
                --muted: #b9c9df;
                --danger: #ef4444;
                --ok: #37d67a;
            }

            * { box-sizing: border-box; }
            html, body, #app { min-height: 100%; }
            body {
                margin: 0;
                color: var(--text);
                background: var(--bg);
                font-family: Inter, Arial, sans-serif;
                overflow-x: hidden;
            }
            .nicegui-content { min-height: 100vh; }

            .page {
                min-height: 100vh;
                width: 100%;
                position: relative;
                isolation: isolate;
                background-image: url('/assets/bg.svg');
                background-size: cover;
                background-position: center;
                padding: clamp(18px, 3vw, 42px) 16px;
                display: flex;
                flex-direction: column;
                align-items: center;
            }
            .page::before {
                content: "";
                position: absolute;
                inset: 0;
                background:
                    linear-gradient(180deg, rgba(0,0,0,.10), rgba(0,0,0,.48)),
                    radial-gradient(circle at 50% 10%, rgba(255, 208, 64, .11), transparent 26%),
                    radial-gradient(circle at 50% 48%, rgba(0, 110, 255, .10), transparent 36%);
                pointer-events: none;
                z-index: -1;
            }
            .page::after {
                content:"";
                position:absolute;
                inset:0;
                background-image: linear-gradient(rgba(255,255,255,.035) 1px, transparent 1px), linear-gradient(90deg, rgba(255,255,255,.025) 1px, transparent 1px);
                background-size: 64px 64px;
                mask-image: radial-gradient(circle at center, rgba(0,0,0,.46), transparent 78%);
                pointer-events:none;
                z-index:-1;
            }
            .container { width: min(1180px, 96vw); margin-inline: auto; }
            .center { align-items: center; text-align: center; }
            .row-wrap { flex-wrap: wrap; }
            .q-card { color: var(--text); }

            .logo-hero {
                width: min(400px, 78vw);
                max-height: 300px;
                object-fit: contain;
                filter: drop-shadow(0 24px 28px rgba(0,0,0,.64)) drop-shadow(0 0 24px rgba(246,201,69,.18));
            }
            .logo-small {
                width: min(250px, 66vw);
                object-fit: contain;
                filter: drop-shadow(0 22px 24px rgba(0,0,0,.58));
            }

            .glass-card {
                border-radius: 32px !important;
                background:
                    linear-gradient(180deg, rgba(8, 26, 63, .70), rgba(2, 8, 22, .90)) !important;
                border: 1px solid rgba(255, 211, 93, .34) !important;
                box-shadow: 0 28px 78px rgba(0,0,0,.46), inset 0 1px 0 rgba(255,255,255,.10) !important;
                backdrop-filter: blur(14px);
            }
            .glass-card-blue {
                border-color: rgba(91, 210, 255, .34) !important;
                background: linear-gradient(180deg, rgba(8, 31, 76, .78), rgba(2, 8, 22, .94)) !important;
            }
            .page-title {
                font-family: Oswald, Impact, 'Arial Black', sans-serif;
                font-size: clamp(34px, 4vw, 58px);
                line-height: 1;
                letter-spacing: .035em;
                color: var(--gold);
                text-transform: uppercase;
                text-shadow: 0 8px 24px rgba(0,0,0,.62);
            }
            .section-title {
                font-size: 21px;
                line-height: 1.15;
                font-weight: 900;
                color: var(--gold);
            }
            .muted { color: var(--muted); font-size: 15px; line-height: 1.45; }
            .status { min-height: 28px; font-weight: 800; text-align:center; }
            .status.ok { color: #8af7b1; }
            .status.err { color: #ff9a9a; }

            .btn-primary, .btn-secondary, .btn-ghost, .small-btn, .danger-btn, .help-btn, .start-game-btn, .home-action-btn {
                border-radius: 999px !important;
                font-weight: 900 !important;
                letter-spacing: .045em;
                text-transform: uppercase;
                box-shadow: 0 16px 34px rgba(0,0,0,.34), inset 0 1px 0 rgba(255,255,255,.38) !important;
            }
            .btn-primary, .small-btn, .start-game-btn, .home-play {
                color: #07152d !important;
                background: linear-gradient(180deg, #fff58c 0%, #ffd23d 35%, #e5a31d 72%, #a95f05 100%) !important;
                border: 1px solid rgba(255,255,255,.50) !important;
            }
            .btn-secondary, .help-btn, .home-config {
                color: #06142b !important;
                background: linear-gradient(180deg, #8df3ff 0%, #2ac7ff 46%, #116ec4 100%) !important;
                border: 1px solid rgba(255,255,255,.38) !important;
            }
            .btn-ghost, .back-btn, .player-back-btn {
                color: #e9f3ff !important;
                border: 1px solid rgba(255,255,255,.16) !important;
                background: rgba(255,255,255,.06) !important;
            }
            .danger-btn {
                color: white !important;
                background: linear-gradient(180deg, #ff8181, #bd1d35) !important;
                border: 1px solid rgba(255,255,255,.35) !important;
            }
            .small-btn { min-height: 46px; padding-inline: 20px !important; }
            .back-btn, .player-back-btn { min-height: 42px; padding-inline: 18px !important; }
            .stage-free {
                background: transparent !important;
                border: 0 !important;
                box-shadow: none !important;
                backdrop-filter: none !important;
            }

            /* Home */
            .home-screen { justify-content: center; gap: 18px; width:100%; max-width:1160px; margin:0 auto; }
            .home-hero-card {
                width: min(1040px, 94vw);
                padding: clamp(24px, 4vw, 40px) !important;
                align-items: center;
                gap: 18px;
                background: transparent !important;
                border: 0 !important;
                box-shadow: none !important;
                backdrop-filter: none !important;
            }
            .home-subtitle {
                max-width: 820px;
                color: #e6f1ff;
                font-size: clamp(18px, 2.1vw, 26px);
                line-height: 1.35;
                text-align: center;
                text-shadow: 0 4px 18px rgba(0,0,0,.62);
            }
            .home-meta-row { gap: 12px; justify-content: center; flex-wrap: wrap; }
            .meta-pill {
                border-radius: 999px;
                padding: 10px 16px;
                color: #eaf4ff;
                border: 1px solid rgba(246,201,69,.36);
                background: linear-gradient(180deg, rgba(8, 27, 62, .80), rgba(3, 10, 24, .90));
                box-shadow: inset 0 1px 0 rgba(255,255,255,.06), 0 12px 26px rgba(0,0,0,.20);
                font-weight: 800;
                font-size: 14px;
            }
            .home-button-row { gap: 16px; justify-content: center; flex-wrap: wrap; margin-top: 8px; }
            .home-action-btn {
                min-width: min(270px, 86vw) !important;
                min-height: 74px !important;
                font-family: Oswald, Impact, 'Arial Black', sans-serif;
                font-size: 28px !important;
            }

            /* Player */
            .player-screen { justify-content: center; gap: 16px; width:100%; max-width:1080px; margin:0 auto; }
            .player-title-row { align-items:center; justify-content:center; gap:16px; width:min(1050px,96vw); }
            .player-title {
                font-family: Oswald, Impact, 'Arial Black', sans-serif;
                font-size: clamp(30px, 4vw, 54px) !important;
                letter-spacing: .045em;
                color: var(--gold);
                text-align: center;
                text-transform: uppercase;
                text-shadow: 0 8px 22px rgba(0,0,0,.58);
            }
            .gold-line {
                width:min(170px,15vw);
                height:2px;
                display:inline-block;
                background:linear-gradient(90deg, transparent, #ffe070, transparent);
                box-shadow:0 0 18px rgba(246,201,69,.55);
            }
            .spark { color:var(--gold); font-size:25px; }
            .player-form-card {
                width:min(860px, 92vw) !important;
                min-height: auto !important;
                position: relative;
                padding: 68px clamp(18px, 5vw, 42px) 24px !important;
                align-items:center;
                gap:24px;
                background: transparent !important;
                border: 0 !important;
                box-shadow: none !important;
                backdrop-filter: none !important;
            }
            .avatar-medal {
                position:absolute;
                top:-38px;
                left:50%;
                transform:translateX(-50%);
                width:78px;
                height:78px;
                border-radius:999px;
                display:flex;
                align-items:center;
                justify-content:center;
                background:linear-gradient(180deg,#fff0a2,#e0a520 65%,#8b5205);
                color:#07152d;
                font-size:36px;
                border:3px solid rgba(255,255,255,.42);
                box-shadow:0 18px 32px rgba(0,0,0,.55), 0 0 22px rgba(246,201,69,.42);
            }
            .player-input-wrap { position:relative; width:min(780px, 84vw); height:86px; }
            .player-input-icon {
                position:absolute;
                left:22px;
                top:50%;
                transform:translateY(-50%);
                z-index:3;
                font-size:28px;
                width:52px;
                height:52px;
                display:flex;
                align-items:center;
                justify-content:center;
                border-radius:999px;
                background:rgba(103,232,255,.09);
                border:1px solid rgba(103,232,255,.22);
            }
            .player-name-input {
                width:100% !important;
                height:86px !important;
                padding:0 24px 0 88px !important;
                border-radius:28px !important;
                background:linear-gradient(180deg, rgba(2,10,28,.98), rgba(1,6,18,.98)) !important;
                border:2px solid rgba(91,159,255,.92) !important;
                box-shadow: inset 0 0 34px rgba(21, 82, 190, .30), 0 0 0 1px rgba(103,232,255,.26), 0 0 26px rgba(42,113,255,.32) !important;
            }
            .player-name-input .q-field__control { height:82px !important; padding:0 !important; }
            .player-name-input .q-field__native, .player-name-input input {
                color:#edf6ff !important;
                font-size:clamp(21px, 2.3vw, 34px) !important;
                font-weight:700 !important;
            }
            .player-name-input input::placeholder { color: rgba(218,231,255,.66) !important; }
            .start-game-btn {
                min-width:min(500px, 78vw) !important;
                min-height:86px !important;
                font-family: Oswald, Impact, 'Arial Black', sans-serif;
                font-size: clamp(30px, 3.8vw, 48px) !important;
            }

            /* Config */
            .config-page { gap: 18px; width:100%; max-width:1100px; margin:0 auto; align-items:center; }
            .panel-card {
                width:min(980px, 94vw) !important;
                padding: 24px !important;
                gap: 14px;
                background: linear-gradient(180deg, rgba(8, 24, 56, .82), rgba(3, 10, 24, .94)) !important;
                border: 1px solid rgba(103,232,255,.16) !important;
                box-shadow: 0 24px 60px rgba(0,0,0,.36), inset 0 1px 0 rgba(255,255,255,.06) !important;
            }
            .upload-box {
                width:100%;
                border-radius:22px;
                border:1px dashed rgba(103,232,255,.42);
                background:rgba(3,12,31,.36);
                padding:10px;
            }

            /* Ranking */
            .score-card {
                width:min(720px, 90vw) !important;
                padding:18px !important;
                border-radius:24px !important;
                gap:10px;
                background:rgba(4,13,32,.64) !important;
                border:1px solid rgba(255,211,93,.26) !important;
                box-shadow: inset 0 0 34px rgba(20,87,201,.12), 0 18px 44px rgba(0,0,0,.25) !important;
            }
            .score-row {
                width:100%;
                min-height:44px;
                align-items:center;
                gap:12px;
                padding: 9px 12px;
                border-radius:16px;
                background:rgba(255,255,255,.045);
                border:1px solid rgba(255,255,255,.06);
            }
            .score-pos {
                width:46px;
                height:30px;
                display:flex;
                align-items:center;
                justify-content:center;
                border-radius:999px;
                background:rgba(246,201,69,.16);
                color:var(--gold);
                font-weight:900;
            }
            .score-name { flex:1; min-width:0; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; font-weight:800; color:#edf6ff; }
            .score-money { font-weight:1000; color:#8af7b1; }

            /* Game */
            .game-page {
                gap: 16px;
                justify-content:flex-start;
                width: 100% !important;
                max-width: none !important;
                align-items: center;
            }
            .game-wrap {
                width:min(1260px, 96vw);
                align-items:center;
                gap:16px;
                margin: 0 auto;
            }
            .topbar {
                width:min(1160px, 96vw);
                justify-content:space-between;
                gap:12px;
                padding:12px;
                border-radius:24px;
                border:1px solid rgba(103,232,255,.20);
                background:rgba(3,12,31,.62);
                box-shadow:0 18px 48px rgba(0,0,0,.34);
                backdrop-filter: blur(10px);
            }
            .player-chip, .money-chip, .level-chip {
                min-height:42px;
                display:flex;
                align-items:center;
                justify-content:center;
                border-radius:999px;
                padding: 8px 16px;
                font-weight:900;
                border:1px solid rgba(255,255,255,.10);
                background:rgba(255,255,255,.06);
                color:#eaf3ff;
            }
            .money-chip { color:#07152d; background:linear-gradient(180deg,#fff48a,#f0b82d) !important; }
            .level-chip { color:#bfefff; border-color:rgba(103,232,255,.22); }
            .timer-wrap { width:min(1160px, 96vw); gap:8px; align-items:center; }
            .timer-row { width:100%; align-items:center; gap:12px; }
            .timer-text { min-width:58px; text-align:right; color:#f6c945; font-weight:1000; font-size:20px; }
            .timer-bar { height: 14px !important; border-radius:999px; overflow:hidden; background:rgba(255,255,255,.10) !important; box-shadow: inset 0 1px 0 rgba(255,255,255,.08), 0 10px 22px rgba(0,0,0,.22) !important; }
            .timer-bar .q-linear-progress__model { background:linear-gradient(90deg,#37d67a,#f6c945,#ef4444) !important; }
            .timer-bar .q-linear-progress__track, .timer-bar .q-linear-progress__model { border-radius:999px !important; }
            .timer-bar .q-linear-progress__value { display:none !important; }
            .question-card {
                width:min(1160px, 96vw) !important;
                padding: clamp(22px, 3vw, 34px) !important;
                border-radius: 34px !important;
                text-align:center;
                align-items:center;
                gap:12px;
            }
            .category {
                color:#9deaff;
                border:1px solid rgba(103,232,255,.24);
                background:rgba(103,232,255,.08);
                padding:6px 14px;
                border-radius:999px;
                font-weight:900;
                letter-spacing:.04em;
                text-transform: uppercase;
                font-size: 13px;
            }
            .question {
                max-width: 1040px;
                color:#fff;
                font-size: clamp(26px, 3.2vw, 46px);
                line-height:1.15;
                font-weight:900;
                text-shadow: 0 8px 24px rgba(0,0,0,.55);
            }
            .answers-grid {
                width:min(1160px, 96vw);
                gap:16px !important;
            }
            .answer-card {
                width:100%;
                min-height:82px !important;
                border-radius: 28px !important;
                padding: 14px 20px !important;
                color:#edf6ff !important;
                background:linear-gradient(180deg, rgba(12, 31, 66, .96), rgba(5, 13, 30, .98)) !important;
                border:1px solid rgba(138, 198, 255, .22) !important;
                box-shadow:0 16px 34px rgba(0,0,0,.28), inset 0 1px 0 rgba(255,255,255,.08) !important;
                font-size: clamp(16px, 1.5vw, 20px) !important;
                font-weight: 900 !important;
                text-align:left !important;
                text-transform:none !important;
                letter-spacing:0 !important;
            }
            .answer-card:hover {
                transform: translateY(-2px);
                border-color: rgba(246,201,69,.74) !important;
                box-shadow:0 22px 46px rgba(0,0,0,.36), 0 0 0 3px rgba(246,201,69,.10) !important;
            }
            .answer-card.eliminated {
                opacity:.38;
                filter:grayscale(.8);
                text-decoration:line-through;
            }
            .help-row {
                width:min(1160px, 96vw);
                justify-content:center;
                gap:12px;
                flex-wrap:wrap;
            }
            .help-btn { min-height:50px; padding-inline:18px !important; }

            /* Modals */
            .stable-modal { max-height:92vh; overflow:auto; }
            .confirm-card {
                width:min(520px, 92vw) !important;
                padding:24px !important;
                border-radius:26px !important;
                background:linear-gradient(180deg, rgba(7, 24, 56, .98), rgba(2, 8, 22, .99)) !important;
                border:1px solid rgba(255,211,93,.34) !important;
                box-shadow:0 30px 74px rgba(0,0,0,.62) !important;
                color:#fff !important;
            }
            .premium-cards-modal {
                width:min(1060px, 94vw) !important;
                padding:26px !important;
                border-radius:34px !important;
                background:linear-gradient(180deg, rgba(7, 24, 58, .98), rgba(2, 8, 22, .99)) !important;
                border:1px solid rgba(255,211,93,.42) !important;
                box-shadow:0 34px 90px rgba(0,0,0,.68) !important;
            }
            .modal-head { width:100%; align-items:center; gap:16px; }
            .modal-card-icon { width:68px; filter:drop-shadow(0 10px 20px rgba(0,0,0,.55)); }
            .modal-title-box { min-width:0; flex:1; }
            .modal-title {
                color:#fff;
                font-family:Oswald, Impact, 'Arial Black', sans-serif;
                font-size:clamp(24px, 3vw, 38px);
                letter-spacing:.04em;
                font-weight:900;
            }
            .modal-close {
                width:48px !important;
                height:48px !important;
                border-radius:999px !important;
                color:#fff !important;
                background:rgba(255,255,255,.08) !important;
                border:1px solid rgba(255,255,255,.12) !important;
                font-size:26px !important;
            }
            .premium-cards-grid {
                width:100%;
                grid-template-columns:repeat(4, 1fr) !important;
                gap:18px !important;
                margin-top:18px;
            }
            .custom-help-card {
                height:330px;
                border-radius:30px !important;
                padding:12px !important;
                cursor:pointer;
                align-items:center;
                justify-content:center;
                background:linear-gradient(180deg, rgba(255,255,255,.10), rgba(255,255,255,.025)) !important;
                border:1px solid rgba(246,201,69,.54) !important;
                box-shadow:0 18px 45px rgba(0,0,0,.42) !important;
                transition: transform .18s ease, filter .18s ease, border-color .18s ease;
            }
            .custom-help-card:hover { transform: translateY(-8px) scale(1.025); filter:brightness(1.12); border-color:rgba(103,232,255,.78) !important; }
            .custom-help-card-img { width:100%; height:236px; object-fit:contain; filter:drop-shadow(0 16px 22px rgba(0,0,0,.52)); }
            .custom-help-card-brand { margin-top:-2px; color:white; font-weight:1000; letter-spacing:.08em; font-size:18px; text-shadow:0 4px 10px rgba(0,0,0,.62); }
            .custom-help-card-caption { color:var(--gold); font-weight:1000; font-size:12px; letter-spacing:.09em; text-align:center; }
            .modal-note { margin-top:14px; color:var(--muted); text-align:center; }

            .result-modal {
                width:min(680px, 92vw) !important;
                padding: 28px !important;
                border-radius: 30px !important;
                color: #fff !important;
                border: 1px solid rgba(255,255,255,.16) !important;
                box-shadow: 0 36px 90px rgba(0,0,0,.62) !important;
                overflow: hidden;
                position: relative;
                gap: 14px;
            }
            .result-modal.correct {
                background: linear-gradient(180deg, rgba(8, 40, 26, .98), rgba(5, 18, 12, .99)) !important;
                border-color: rgba(55, 214, 122, .42) !important;
            }
            .result-modal.wrong {
                background: linear-gradient(180deg, rgba(58, 13, 20, .98), rgba(24, 5, 8, .99)) !important;
                border-color: rgba(239, 68, 68, .42) !important;
            }
            .result-modal::before {
                content: "";
                position: absolute;
                inset: 0;
                pointer-events: none;
                background: radial-gradient(circle at top center, rgba(255,255,255,.10), transparent 42%);
            }
            .result-badge {
                width: 96px;
                height: 96px;
                margin: 0 auto 6px;
                border-radius: 999px;
                display: flex;
                align-items: center;
                justify-content: center;
                font-size: 48px;
                font-weight: 1000;
                box-shadow: 0 0 0 8px rgba(255,255,255,.04), 0 20px 45px rgba(0,0,0,.30);
                animation: result-pop .36s ease-out;
            }
            .result-modal.correct .result-badge {
                background: radial-gradient(circle at 30% 20%, #9cffc1, #37d67a 58%, #166534);
                color: #062515;
            }
            .result-modal.wrong .result-badge {
                background: radial-gradient(circle at 30% 20%, #ffb0b0, #ef4444 58%, #7f1d1d);
                color: #2b0606;
            }
            .result-title {
                text-align: center;
                font-family: Oswald, Impact, 'Arial Black', sans-serif;
                font-size: clamp(32px, 4vw, 52px);
                letter-spacing: .04em;
                text-transform: uppercase;
                font-weight: 900;
                line-height: 1;
                text-shadow: 0 8px 22px rgba(0,0,0,.38);
            }
            .result-modal.correct .result-title { color: #8af7b1; }
            .result-modal.wrong .result-title { color: #ff9a9a; }
            .result-subtitle {
                text-align: center;
                color: #eef6ff;
                font-size: 18px;
                line-height: 1.45;
            }
            .result-highlight {
                border-radius: 22px;
                padding: 16px 18px;
                background: rgba(255,255,255,.05);
                border: 1px solid rgba(255,255,255,.10);
                display: flex;
                flex-direction: column;
                gap: 6px;
            }
            .result-label {
                color: var(--muted);
                font-size: 13px;
                font-weight: 800;
                letter-spacing: .04em;
                text-transform: uppercase;
            }
            .result-answer {
                color: #fff;
                font-size: 20px;
                font-weight: 900;
                line-height: 1.3;
            }
            .result-explanation {
                color: #dfeeff;
                font-size: 15px;
                line-height: 1.5;
            }
            .result-actions {
                width: 100%;
                justify-content: center;
                margin-top: 4px;
            }
            .result-btn {
                min-width: min(320px, 82vw) !important;
                min-height: 58px !important;
                font-size: 20px !important;
            }
            .q-dialog__backdrop {
                backdrop-filter: blur(6px);
                background: rgba(0, 4, 14, .72) !important;
            }
            @keyframes result-pop {
                0% { transform: scale(.72); opacity: 0; }
                100% { transform: scale(1); opacity: 1; }
            }

            /* Finish */
            .finish-screen {
                min-height:100vh;
                width:100%;
                max-width:1080px;
                margin:0 auto;
                justify-content:center;
                align-items:center;
                text-align:center;
                gap:16px;
            }
            .final-score {
                color:#8af7b1;
                font-size:clamp(30px, 4.4vw, 58px);
                font-weight:1000;
                text-shadow:0 0 24px rgba(55,214,122,.20);
            }

            @media (max-width: 880px) {
                .premium-cards-grid { grid-template-columns:repeat(2, 1fr) !important; }
                .custom-help-card { height:280px; }
                .custom-help-card-img { height:204px; }
                .topbar { justify-content:center; }
                .answers-grid { grid-template-columns: 1fr !important; }
            }
            @media (max-width: 640px) {
                .page { padding: 18px 12px 30px; }
                .logo-hero { width:min(340px, 92vw); }
                .home-action-btn { width:84vw !important; min-width:0 !important; min-height:66px !important; font-size:25px !important; }
                .player-title-row .spark, .player-title-row .gold-line { display:none !important; }
                .player-form-card { padding: 62px 16px 32px !important; min-height:300px !important; }
                .player-input-wrap { width:84vw; height:76px; }
                .player-name-input { height:76px !important; border-radius:24px !important; padding-left:76px !important; }
                .player-name-input .q-field__control { height:72px !important; }
                .player-input-icon { left:16px; width:46px; height:46px; font-size:24px; }
                .start-game-btn { min-height:74px !important; }
                .question { font-size: clamp(24px, 7vw, 34px); }
                .answer-card { min-height:74px !important; border-radius:22px !important; }
                .premium-cards-grid { grid-template-columns:1fr !important; }
                .modal-card-icon { display:none; }
                .premium-cards-modal { padding:18px !important; }
                .score-money { font-size: 14px; }
            }
        
/* ============================================================
   V8 PREMIUM THEME OVERRIDES — CLT SHOW
   Foco: home mais cinematográfica, limpa e profissional.
   ============================================================ */
body {
    background:
        radial-gradient(circle at 50% 8%, rgba(26, 91, 184, .30), transparent 32%),
        radial-gradient(circle at 50% 78%, rgba(246, 201, 69, .09), transparent 34%),
        #020713;
}
.page {
    background-image: url('/assets/bg.svg') !important;
    background-size: cover !important;
    background-position: center center !important;
}
.page::before {
    background:
        radial-gradient(circle at 50% 6%, rgba(60, 150, 255, .16), transparent 33%),
        radial-gradient(circle at 50% 53%, rgba(255, 211, 93, .075), transparent 42%),
        linear-gradient(180deg, rgba(0,0,0,.08), rgba(0,0,0,.56)) !important;
}
.page::after {
    opacity: .58;
    background-image:
        linear-gradient(rgba(255,255,255,.028) 1px, transparent 1px),
        linear-gradient(90deg, rgba(255,255,255,.020) 1px, transparent 1px);
    background-size: 90px 90px;
    mask-image: radial-gradient(ellipse at 50% 50%, rgba(0,0,0,.54), transparent 73%);
}

/* Logo sem aparência de imagem colada */
.logo-hero {
    width: min(460px, 75vw) !important;
    max-height: 360px !important;
    margin-top: -8px;
    margin-bottom: -8px;
    filter:
        drop-shadow(0 28px 28px rgba(0,0,0,.60))
        drop-shadow(0 0 18px rgba(255,210,61,.45))
        drop-shadow(0 0 34px rgba(39,160,255,.18)) !important;
}
.logo-small {
    width: min(290px, 68vw) !important;
    filter:
        drop-shadow(0 22px 24px rgba(0,0,0,.62))
        drop-shadow(0 0 18px rgba(255,210,61,.25)) !important;
}

/* Home premium */
.home-screen {
    justify-content: center !important;
    gap: 0 !important;
    padding-block: clamp(18px, 3.2vh, 42px) !important;
}
.home-hero-card {
    width: min(1110px, 92vw) !important;
    min-height: min(830px, 91vh);
    position: relative;
    overflow: hidden;
    padding: clamp(22px, 3.2vw, 42px) clamp(26px, 4vw, 68px) clamp(22px, 3vw, 38px) !important;
    gap: clamp(14px, 1.8vh, 22px) !important;
    border-radius: 34px !important;
    background:
        radial-gradient(circle at 50% 13%, rgba(25, 95, 190, .34), transparent 30%),
        radial-gradient(circle at 50% 72%, rgba(12, 105, 205, .18), transparent 38%),
        linear-gradient(180deg, rgba(8, 28, 66, .86), rgba(2, 8, 22, .965)) !important;
    border: 1px solid rgba(255, 204, 76, .78) !important;
    box-shadow:
        0 0 0 1px rgba(255,255,255,.055) inset,
        0 0 0 4px rgba(246,201,69,.030),
        0 34px 110px rgba(0,0,0,.55),
        0 0 65px rgba(20,110,240,.16),
        inset 0 1px 0 rgba(255,255,255,.18) !important;
    backdrop-filter: blur(16px) saturate(1.16);
}
.home-hero-card::before {
    content: "";
    position: absolute;
    inset: 0;
    pointer-events: none;
    background:
        linear-gradient(90deg, transparent 0 20%, rgba(255,255,255,.16) 47%, rgba(255,238,170,.28) 50%, rgba(255,255,255,.12) 53%, transparent 78%),
        linear-gradient(180deg, rgba(255,255,255,.08), transparent 16%);
    height: 3px;
    border-radius: 34px 34px 0 0;
    box-shadow: 0 0 28px rgba(255,218,101,.42);
}
.home-hero-card::after {
    content: "";
    position: absolute;
    inset: 22px;
    border-radius: 28px;
    pointer-events: none;
    background:
        repeating-radial-gradient(circle at 50% 22%, rgba(255,211,93,.20) 0 1px, transparent 2px 82px),
        radial-gradient(circle at 50% 18%, rgba(43,197,255,.12), transparent 40%);
    opacity: .30;
    mix-blend-mode: screen;
}

.home-hero-card > * {
    position: relative;
    z-index: 1;
}
.home-subtitle {
    max-width: 690px !important;
    color: #f2f7ff !important;
    font-size: clamp(22px, 2.05vw, 30px) !important;
    line-height: 1.18 !important;
    font-weight: 800 !important;
    text-shadow: 0 8px 26px rgba(0,0,0,.70);
    margin-top: -4px;
}
.home-meta-row {
    width: 100%;
    gap: 16px !important;
    margin-top: 2px;
    margin-bottom: 6px;
}
.meta-pill {
    display: inline-flex;
    align-items: center;
    gap: 10px;
    min-height: 48px;
    padding: 10px 22px !important;
    color: #f3f8ff !important;
    border-radius: 999px !important;
    border: 1px solid rgba(255, 203, 70, .68) !important;
    background:
        linear-gradient(180deg, rgba(12, 33, 71, .88), rgba(4, 12, 30, .94)) !important;
    box-shadow:
        0 13px 26px rgba(0,0,0,.30),
        inset 0 1px 0 rgba(255,255,255,.13),
        0 0 18px rgba(246,201,69,.08) !important;
    font-size: clamp(14px, 1vw, 16px) !important;
    font-weight: 900 !important;
    white-space: nowrap;
}
.meta-pill .metric-icon {
    display: inline-flex;
    width: 24px;
    height: 24px;
    align-items: center;
    justify-content: center;
    color: #ffc93b;
    filter: drop-shadow(0 0 8px rgba(255,201,59,.35));
}

.home-button-row {
    width: 100%;
    gap: 28px !important;
    margin-top: 8px !important;
    margin-bottom: 2px;
}
.home-action-btn {
    width: min(410px, 42vw) !important;
    min-width: 300px !important;
    min-height: 88px !important;
    border-radius: 999px !important;
    font-family: Oswald, Impact, 'Arial Black', sans-serif !important;
    font-size: clamp(30px, 3vw, 45px) !important;
    line-height: 1 !important;
    letter-spacing: .06em !important;
    text-shadow: 0 1px 0 rgba(255,255,255,.22);
    transform: translateZ(0);
    transition: transform .16s ease, filter .16s ease, box-shadow .16s ease;
}
.home-action-btn:hover {
    transform: translateY(-2px) scale(1.01);
    filter: brightness(1.08);
}
.home-action-btn .q-btn__content {
    gap: 14px;
}
.home-play {
    color: #071126 !important;
    background:
        linear-gradient(180deg, #fff6a7 0%, #ffd747 34%, #e6a61b 72%, #965704 100%) !important;
    border: 1px solid rgba(255,255,255,.70) !important;
    box-shadow:
        0 22px 46px rgba(0,0,0,.42),
        0 0 26px rgba(246,201,69,.34),
        inset 0 2px 0 rgba(255,255,255,.55),
        inset 0 -5px 16px rgba(94,47,0,.34) !important;
}
.home-config {
    color: #061126 !important;
    background:
        linear-gradient(180deg, #90efff 0%, #27c8ff 42%, #107ed7 72%, #084b98 100%) !important;
    border: 1px solid rgba(195,247,255,.70) !important;
    box-shadow:
        0 22px 46px rgba(0,0,0,.42),
        0 0 28px rgba(43,197,255,.34),
        inset 0 2px 0 rgba(255,255,255,.46),
        inset 0 -5px 18px rgba(2,33,86,.42) !important;
}

/* Ranking redesenhado */
.score-card {
    position: relative;
    overflow: hidden;
}
.home-hero-card .score-card {
    width: min(920px, 100%) !important;
    margin-top: 8px;
    padding: 18px 24px !important;
    border-radius: 20px !important;
    background:
        linear-gradient(180deg, rgba(3, 22, 55, .90), rgba(1, 8, 24, .96)) !important;
    border: 1px solid rgba(39, 154, 255, .55) !important;
    box-shadow:
        inset 0 1px 0 rgba(255,255,255,.10),
        inset 0 0 40px rgba(13, 95, 205, .14),
        0 18px 44px rgba(0,0,0,.34) !important;
}
.score-card::after {
    content: "";
    position: absolute;
    left: 118px;
    right: 26px;
    top: 52px;
    height: 1px;
    background: linear-gradient(90deg, rgba(246,201,69,.75), transparent);
    opacity: .70;
    pointer-events: none;
}
.score-header-row {
    width: 100%;
    display: flex;
    align-items: center;
    gap: 18px;
}
.score-trophy {
    width: 72px;
    height: 72px;
    flex: 0 0 auto;
    display: flex;
    align-items: center;
    justify-content: center;
    color: #ffd23d;
    font-size: 35px;
    background:
        radial-gradient(circle at 50% 35%, rgba(255,220,95,.22), transparent 56%),
        rgba(5, 23, 55, .72);
    border: 1px solid rgba(255, 211, 93, .62);
    clip-path: polygon(50% 0%, 90% 24%, 90% 76%, 50% 100%, 10% 76%, 10% 24%);
    filter: drop-shadow(0 14px 18px rgba(0,0,0,.38));
}
.score-header-text {
    flex: 1;
    min-width: 0;
}
.score-header-text .section-title {
    font-size: clamp(24px, 2vw, 32px) !important;
    letter-spacing: .01em;
}
.score-header-text .muted {
    margin-top: 12px;
    color: #d6e4f4 !important;
    font-size: 16px !important;
}
.score-list {
    width: 100%;
    margin-top: 16px;
    display: flex;
    flex-direction: column;
    gap: 10px;
}

/* Demais telas ganham um pouco do acabamento da home */
.glass-card,
.panel-card,
.question-card,
.confirm-card,
.premium-cards-modal {
    backdrop-filter: blur(14px) saturate(1.12);
}
.topbar,
.question-card,
.panel-card,
.player-form-card {
    border-color: rgba(255, 211, 93, .28) !important;
}

/* Ajustes responsivos da home */
@media (max-width: 980px) {
    .home-hero-card {
        min-height: auto;
        padding: 22px 18px 28px !important;
    }
    .home-button-row { gap: 14px !important; }
    .home-action-btn {
        width: min(380px, 82vw) !important;
        min-width: 0 !important;
    }
}
@media (max-width: 640px) {
    .home-screen {
        justify-content: flex-start !important;
    }
    .logo-hero {
        width: min(360px, 92vw) !important;
    }
    .home-subtitle {
        font-size: 20px !important;
    }
    .meta-pill {
        width: min(330px, 86vw);
        justify-content: center;
    }
    .home-action-btn {
        width: 86vw !important;
        min-height: 72px !important;
        font-size: 29px !important;
    }
    .home-hero-card .score-card {
        padding: 16px !important;
    }
    .score-header-row {
        align-items: flex-start;
        gap: 12px;
    }
    .score-trophy {
        width: 56px;
        height: 56px;
        font-size: 27px;
    }
    .score-card::after {
        left: 84px;
        top: 48px;
    }
}
/* ============================================================
   V15 UNIFORMIZAÇÃO GLOBAL — CLT SHOW
   Foco: home e jogo no mesmo padrão visual.
   ============================================================ */
.home-action-btn {
    min-width: min(390px, 42vw) !important;
}
.home-action-btn .q-btn__content {
    display: inline-flex !important;
    flex-wrap: nowrap !important;
    align-items: center !important;
    justify-content: center !important;
    white-space: nowrap !important;
    gap: 12px !important;
}
.home-action-btn .q-icon {
    font-size: 1.0em !important;
}
.home-config {
    font-size: clamp(26px, 2.5vw, 40px) !important;
}

.game-page {
    justify-content: center !important;
    padding-top: clamp(18px, 3vw, 30px) !important;
    padding-bottom: clamp(22px, 4vw, 36px) !important;
}
.game-wrap {
    width: min(1110px, 92vw) !important;
    position: relative;
    overflow: hidden;
    padding: clamp(20px, 3vw, 30px) clamp(18px, 3vw, 28px) clamp(26px, 3vw, 34px) !important;
    border-radius: 34px !important;
    background:
        radial-gradient(circle at 50% 14%, rgba(25, 95, 190, .28), transparent 30%),
        radial-gradient(circle at 50% 76%, rgba(12, 105, 205, .12), transparent 38%),
        linear-gradient(180deg, rgba(8, 28, 66, .84), rgba(2, 8, 22, .965)) !important;
    border: 1px solid rgba(255, 204, 76, .52) !important;
    box-shadow:
        0 0 0 1px rgba(255,255,255,.05) inset,
        0 0 0 4px rgba(246,201,69,.025),
        0 28px 90px rgba(0,0,0,.46),
        0 0 46px rgba(20,110,240,.12),
        inset 0 1px 0 rgba(255,255,255,.14) !important;
    backdrop-filter: blur(14px) saturate(1.1);
}
.game-wrap::before {
    content: "";
    position: absolute;
    inset: 0;
    pointer-events: none;
    background:
        linear-gradient(90deg, transparent 0 20%, rgba(255,255,255,.12) 47%, rgba(255,238,170,.22) 50%, rgba(255,255,255,.10) 53%, transparent 78%),
        linear-gradient(180deg, rgba(255,255,255,.06), transparent 16%);
    height: 3px;
    border-radius: 34px 34px 0 0;
    box-shadow: 0 0 24px rgba(255,218,101,.30);
}
.game-wrap::after {
    content: "";
    position: absolute;
    inset: 18px;
    border-radius: 28px;
    pointer-events: none;
    background:
        repeating-radial-gradient(circle at 50% 20%, rgba(255,211,93,.16) 0 1px, transparent 2px 86px),
        radial-gradient(circle at 50% 20%, rgba(43,197,255,.10), transparent 42%);
    opacity: .22;
    mix-blend-mode: screen;
}
.game-wrap > * {
    position: relative;
    z-index: 1;
}
.topbar,
.timer-wrap,
.question-card,
.answers-grid,
.help-row {
    width: 100% !important;
    max-width: 100% !important;
}
.topbar {
    background: linear-gradient(180deg, rgba(3, 22, 55, .80), rgba(1, 8, 24, .88)) !important;
    border: 1px solid rgba(255, 211, 93, .22) !important;
    box-shadow: inset 0 1px 0 rgba(255,255,255,.08), 0 16px 40px rgba(0,0,0,.28) !important;
}
.timer-wrap {
    margin-top: 8px !important;
}
.timer-text {
    min-width: 70px;
    text-align: left !important;
}
.timer-bar .q-linear-progress__label,
.timer-bar .q-linear-progress__text,
.timer-bar .q-linear-progress__value {
    display: none !important;
}
.question-card {
    margin-top: 12px !important;
    padding: clamp(28px, 3vw, 40px) !important;
    border: 1px solid rgba(255, 211, 93, .20) !important;
    box-shadow: inset 0 1px 0 rgba(255,255,255,.07), 0 20px 48px rgba(0,0,0,.28) !important;
}
.question {
    max-width: 920px !important;
}
.answers-grid {
    margin-top: 22px !important;
    gap: 18px !important;
}
.answer-card {
    min-height: 92px !important;
    border-radius: 24px !important;
    padding: 18px 22px !important;
    text-align: center !important;
    justify-content: center !important;
    background: linear-gradient(180deg, rgba(107, 170, 226, .94), rgba(89, 147, 205, .96)) !important;
    color: #f7fbff !important;
    border: 1px solid rgba(255,255,255,.18) !important;
    box-shadow: 0 14px 32px rgba(0,0,0,.22), inset 0 1px 0 rgba(255,255,255,.16) !important;
}
.answer-card:hover {
    transform: translateY(-2px);
    filter: brightness(1.04);
    border-color: rgba(255, 226, 129, .72) !important;
    box-shadow: 0 18px 42px rgba(0,0,0,.28), 0 0 0 3px rgba(246,201,69,.08) !important;
}
.help-row {
    margin-top: 10px !important;
}

@media (max-width: 980px) {
    .game-wrap {
        width: min(1080px, 94vw) !important;
        padding: 18px 16px 26px !important;
    }
    .home-action-btn {
        width: min(380px, 82vw) !important;
        min-width: 0 !important;
    }
}
@media (max-width: 640px) {
    .game-wrap {
        width: 94vw !important;
        padding: 16px 14px 22px !important;
        border-radius: 28px !important;
    }
    .topbar {
        gap: 8px !important;
    }
    .question-card {
        margin-top: 10px !important;
        padding: 22px 14px !important;
        border-radius: 24px !important;
    }
    .answers-grid {
        margin-top: 18px !important;
        gap: 14px !important;
    }
    .answer-card {
        min-height: 82px !important;
        font-size: 18px !important;
    }
    .home-action-btn {
        font-size: 24px !important;
    }
    .home-config {
        font-size: 22px !important;
    }
}

/* ============================================================
   V16 FUNDO UNIFICADO — CLT SHOW
   Foco: usar o mesmo palco/background do jogo em todas as telas.
   ============================================================ */
.home-screen,
.player-screen,
.config-page,
.finish-screen {
    justify-content: center !important;
    padding-top: clamp(18px, 3vw, 30px) !important;
    padding-bottom: clamp(22px, 4vw, 36px) !important;
}

.home-hero-card,
.player-form-card,
.panel-card {
    width: min(1110px, 92vw) !important;
    position: relative;
    overflow: hidden;
    padding: clamp(22px, 3vw, 34px) clamp(20px, 3vw, 30px) clamp(24px, 3vw, 34px) !important;
    border-radius: 34px !important;
    background:
        radial-gradient(circle at 50% 14%, rgba(25, 95, 190, .28), transparent 30%),
        radial-gradient(circle at 50% 76%, rgba(12, 105, 205, .12), transparent 38%),
        linear-gradient(180deg, rgba(8, 28, 66, .84), rgba(2, 8, 22, .965)) !important;
    border: 1px solid rgba(255, 204, 76, .52) !important;
    box-shadow:
        0 0 0 1px rgba(255,255,255,.05) inset,
        0 0 0 4px rgba(246,201,69,.025),
        0 28px 90px rgba(0,0,0,.46),
        0 0 46px rgba(20,110,240,.12),
        inset 0 1px 0 rgba(255,255,255,.14) !important;
    backdrop-filter: blur(14px) saturate(1.1) !important;
}
.home-hero-card::before,
.player-form-card::before,
.panel-card::before {
    content: "";
    position: absolute;
    inset: 0;
    pointer-events: none;
    background:
        linear-gradient(90deg, transparent 0 20%, rgba(255,255,255,.12) 47%, rgba(255,238,170,.22) 50%, rgba(255,255,255,.10) 53%, transparent 78%),
        linear-gradient(180deg, rgba(255,255,255,.06), transparent 16%);
    height: 3px;
    border-radius: 34px 34px 0 0;
    box-shadow: 0 0 24px rgba(255,218,101,.30);
}
.home-hero-card::after,
.player-form-card::after,
.panel-card::after {
    content: "";
    position: absolute;
    inset: 18px;
    border-radius: 28px;
    pointer-events: none;
    background:
        repeating-radial-gradient(circle at 50% 20%, rgba(255,211,93,.16) 0 1px, transparent 2px 86px),
        radial-gradient(circle at 50% 20%, rgba(43,197,255,.10), transparent 42%);
    opacity: .22;
    mix-blend-mode: screen;
}
.home-hero-card > *,
.player-form-card > *,
.panel-card > * {
    position: relative;
    z-index: 1;
}

.home-hero-card {
    min-height: min(830px, 91vh) !important;
}
.player-form-card {
    max-width: 860px !important;
    min-height: auto !important;
    padding-top: 68px !important;
}
.panel-card {
    max-width: 980px !important;
}

.finish-screen .score-card {
    width: min(820px, 92vw) !important;
    position: relative;
    overflow: hidden;
    background:
        radial-gradient(circle at 50% 14%, rgba(25, 95, 190, .24), transparent 30%),
        linear-gradient(180deg, rgba(8, 28, 66, .84), rgba(2, 8, 22, .965)) !important;
    border: 1px solid rgba(255, 204, 76, .42) !important;
    box-shadow:
        0 0 0 1px rgba(255,255,255,.05) inset,
        0 24px 72px rgba(0,0,0,.40),
        inset 0 1px 0 rgba(255,255,255,.12) !important;
}

@media (max-width: 980px) {
    .home-hero-card,
    .player-form-card,
    .panel-card {
        width: min(1080px, 94vw) !important;
        padding: 20px 16px 24px !important;
    }
    .player-form-card {
        padding-top: 64px !important;
    }
}
@media (max-width: 640px) {
    .home-hero-card,
    .player-form-card,
    .panel-card {
        width: 94vw !important;
        padding: 18px 14px 22px !important;
        border-radius: 28px !important;
    }
    .player-form-card {
        padding-top: 60px !important;
    }
    .home-hero-card::after,
    .player-form-card::after,
    .panel-card::after {
        inset: 12px;
        border-radius: 20px;
    }
}

/* ============================================================
   V17/V18 AJUSTES FINAIS
   ============================================================ */
.home-hero-card {
    gap: 14px !important;
}
.home-subtitle,
.home-meta-row {
    display: none !important;
}

/* Fundo global igual ao da tela de perguntas */
.home-screen,
.player-screen,
.config-page,
.finish-screen {
    width: 100% !important;
    max-width: none !important;
    justify-content: center !important;
}
.home-hero-card,
.player-form-card,
.panel-card {
    background: transparent !important;
    border: 0 !important;
    box-shadow: none !important;
    backdrop-filter: none !important;
}
.home-hero-card::before,
.home-hero-card::after,
.player-form-card::before,
.player-form-card::after,
.panel-card::before,
.panel-card::after {
    content: none !important;
    display: none !important;
}
.home-hero-card {
    width: min(1040px, 92vw) !important;
    min-height: auto !important;
    padding: clamp(18px, 2.5vw, 28px) clamp(16px, 2.8vw, 30px) !important;
}
.player-form-card {
    width: min(860px, 92vw) !important;
    max-width: 860px !important;
    min-height: auto !important;
    padding: 68px clamp(18px, 4vw, 34px) 20px !important;
}
.panel-card {
    width: min(980px, 92vw) !important;
    max-width: 980px !important;
    padding: 22px clamp(16px, 2.5vw, 24px) !important;
}
.home-hero-card .score-card,
.finish-screen .score-card {
    background: linear-gradient(180deg, rgba(3, 22, 55, .90), rgba(1, 8, 24, .96)) !important;
    border: 1px solid rgba(39, 154, 255, .55) !important;
    box-shadow: inset 0 1px 0 rgba(255,255,255,.10), inset 0 0 40px rgba(13, 95, 205, .14), 0 18px 44px rgba(0,0,0,.34) !important;
    backdrop-filter: blur(10px) saturate(1.08) !important;
}
@media (max-width: 640px) {
    .home-hero-card {
        width: 94vw !important;
        padding: 14px 12px 20px !important;
    }
    .player-form-card {
        width: 94vw !important;
        padding: 60px 14px 18px !important;
    }
    .panel-card {
        width: 94vw !important;
        padding: 18px 14px !important;
    }
}


/* ============================================================
   V19 RESPONSIVO — CLT SHOW
   Foco: caber melhor em tela cheia, notebook e dispositivos móveis.
   ============================================================ */
html, body, #app, .nicegui-content {
    min-height: 100dvh !important;
    width: 100% !important;
}
body {
    overflow-x: hidden !important;
}
.q-page, .q-layout, .q-page-container {
    min-height: 100dvh !important;
}
.page {
    min-height: 100dvh !important;
    width: 100% !important;
    overflow-x: hidden !important;
    padding: clamp(8px, 2vh, 26px) clamp(8px, 1.8vw, 18px) !important;
}
.q-btn {
    max-width: 100% !important;
}
.logo-hero {
    width: min(380px, 72vw) !important;
    max-height: min(280px, 34dvh) !important;
}
.logo-small {
    width: min(240px, 64vw) !important;
    max-height: min(190px, 28dvh) !important;
}

/* Home */
.home-screen {
    gap: clamp(8px, 1.2vh, 16px) !important;
}
.home-hero-card {
    width: min(1040px, 94vw) !important;
    padding: clamp(10px, 2vh, 22px) clamp(10px, 2vw, 28px) !important;
    gap: clamp(8px, 1.4vh, 16px) !important;
}
.home-button-row {
    gap: clamp(10px, 1.6vw, 22px) !important;
    margin-top: clamp(2px, .8vh, 10px) !important;
}
.home-action-btn {
    min-height: clamp(56px, 8.5vh, 82px) !important;
    width: min(380px, 42vw) !important;
    min-width: 280px !important;
    font-size: clamp(22px, 2.6vw, 40px) !important;
}
.home-hero-card .score-card {
    width: min(850px, 100%) !important;
    padding: clamp(12px, 1.8vh, 18px) clamp(14px, 2vw, 24px) !important;
}
.score-trophy {
    width: clamp(48px, 7vh, 72px) !important;
    height: clamp(48px, 7vh, 72px) !important;
    font-size: clamp(24px, 3.4vh, 35px) !important;
}
.score-header-text .section-title {
    font-size: clamp(21px, 2.4vw, 30px) !important;
}

/* Player / Config / Finish */
.player-screen, .config-page, .finish-screen {
    padding-top: clamp(10px, 2vh, 24px) !important;
    padding-bottom: clamp(12px, 2.4vh, 28px) !important;
}
.player-title {
    font-size: clamp(26px, 4vw, 48px) !important;
}
.player-form-card {
    width: min(820px, 94vw) !important;
    padding-top: clamp(56px, 8vh, 68px) !important;
}
.player-input-wrap {
    width: min(720px, 86vw) !important;
    height: clamp(64px, 9vh, 86px) !important;
}
.player-name-input {
    height: clamp(64px, 9vh, 86px) !important;
}
.start-game-btn {
    min-height: clamp(60px, 8.8vh, 82px) !important;
    font-size: clamp(25px, 4vw, 42px) !important;
}
.panel-card {
    width: min(960px, 94vw) !important;
}

/* Jogo */
.game-page {
    min-height: 100dvh !important;
    justify-content: center !important;
    padding: clamp(8px, 1.8vh, 22px) clamp(8px, 1.5vw, 16px) !important;
}
.game-wrap {
    width: min(1110px, 94vw) !important;
    max-height: calc(100dvh - 20px) !important;
    overflow-y: auto !important;
    scrollbar-width: thin;
    padding: clamp(12px, 2vh, 28px) clamp(12px, 2vw, 28px) !important;
    gap: clamp(8px, 1.4vh, 16px) !important;
}
.topbar {
    min-height: clamp(42px, 6vh, 58px) !important;
    padding: clamp(7px, 1.2vh, 12px) !important;
}
.player-chip, .money-chip, .level-chip {
    min-height: clamp(32px, 4.6vh, 42px) !important;
    padding: 6px clamp(10px, 1.6vw, 16px) !important;
    font-size: clamp(11px, 1.2vw, 14px) !important;
}
.timer-wrap {
    margin-top: clamp(4px, .8vh, 8px) !important;
    gap: clamp(4px, .8vh, 8px) !important;
}
.timer-row {
    gap: clamp(6px, 1vw, 12px) !important;
}
.timer-text {
    min-width: clamp(48px, 6vw, 70px) !important;
    font-size: clamp(15px, 1.8vw, 20px) !important;
}
.timer-bar {
    height: clamp(9px, 1.7vh, 14px) !important;
}
.question-card {
    margin-top: clamp(6px, 1vh, 12px) !important;
    padding: clamp(18px, 3.2vh, 36px) clamp(14px, 2.4vw, 34px) !important;
    border-radius: clamp(20px, 2.8vw, 34px) !important;
}
.category {
    font-size: clamp(10px, 1vw, 13px) !important;
    padding: 5px 12px !important;
}
.question {
    max-width: 940px !important;
    font-size: clamp(21px, 2.7vw, 40px) !important;
    line-height: 1.14 !important;
}
.answers-grid {
    margin-top: clamp(14px, 2.4vh, 24px) !important;
    gap: clamp(10px, 1.7vh, 18px) !important;
}
.answer-card {
    min-height: clamp(60px, 8.5vh, 92px) !important;
    padding: clamp(10px, 1.6vh, 18px) clamp(12px, 2vw, 22px) !important;
    font-size: clamp(14px, 1.55vw, 20px) !important;
}
.help-row {
    margin-top: clamp(6px, 1.2vh, 12px) !important;
    gap: clamp(8px, 1.3vw, 12px) !important;
}
.help-btn {
    min-height: clamp(38px, 5.6vh, 50px) !important;
    padding-inline: clamp(10px, 1.4vw, 18px) !important;
    font-size: clamp(11px, 1.2vw, 14px) !important;
}
.back-btn {
    min-height: clamp(34px, 5vh, 42px) !important;
    padding-inline: 14px !important;
    font-size: clamp(11px, 1vw, 13px) !important;
}

/* Modais */
.result-modal {
    width: min(640px, 94vw) !important;
    max-height: 92dvh !important;
    overflow-y: auto !important;
    padding: clamp(18px, 3vw, 28px) !important;
}
.result-badge {
    width: clamp(68px, 11vw, 96px) !important;
    height: clamp(68px, 11vw, 96px) !important;
    font-size: clamp(34px, 6vw, 48px) !important;
}
.result-title {
    font-size: clamp(28px, 5vw, 52px) !important;
}
.result-subtitle, .result-answer {
    font-size: clamp(15px, 2.2vw, 20px) !important;
}
.result-explanation {
    font-size: clamp(13px, 1.8vw, 15px) !important;
}

@media (max-height: 760px) and (min-width: 900px) {
    .logo-hero {
        width: min(300px, 56vw) !important;
        max-height: 190px !important;
    }
    .home-action-btn {
        min-height: 60px !important;
        font-size: 28px !important;
    }
    .home-hero-card .score-card {
        margin-top: 2px !important;
    }
    .game-wrap {
        max-height: calc(100dvh - 16px) !important;
        padding: 12px 18px !important;
        gap: 8px !important;
    }
    .question {
        font-size: clamp(21px, 2.1vw, 32px) !important;
    }
    .question-card {
        padding: 18px 22px !important;
    }
    .answer-card {
        min-height: 60px !important;
    }
}

@media (max-width: 880px) {
    .home-button-row {
        flex-direction: column !important;
        align-items: center !important;
    }
    .home-action-btn {
        width: min(420px, 88vw) !important;
        min-width: 0 !important;
    }
    .answers-grid {
        grid-template-columns: 1fr !important;
    }
    .topbar {
        justify-content: center !important;
        flex-wrap: wrap !important;
    }
}

@media (max-width: 640px) {
    .page {
        padding: 8px 8px 14px !important;
    }
    .logo-hero {
        width: min(250px, 78vw) !important;
        max-height: 160px !important;
        margin-top: 0 !important;
        margin-bottom: 0 !important;
    }
    .logo-small {
        width: min(210px, 72vw) !important;
        max-height: 140px !important;
    }
    .home-hero-card {
        width: 96vw !important;
        padding: 8px 8px 14px !important;
        gap: 10px !important;
    }
    .home-action-btn {
        width: min(360px, 88vw) !important;
        min-height: 56px !important;
        font-size: 22px !important;
        letter-spacing: .035em !important;
    }
    .home-config {
        font-size: 20px !important;
    }
    .home-hero-card .score-card,
    .finish-screen .score-card {
        width: 92vw !important;
        padding: 12px !important;
        border-radius: 18px !important;
    }
    .score-header-row {
        gap: 10px !important;
    }
    .score-trophy {
        width: 46px !important;
        height: 46px !important;
        font-size: 22px !important;
    }
    .score-row {
        min-height: 38px !important;
        gap: 8px !important;
        padding: 7px 9px !important;
    }
    .score-name, .score-money {
        font-size: 12px !important;
    }

    .player-title {
        font-size: 25px !important;
    }
    .player-form-card {
        width: 96vw !important;
        padding: 56px 10px 14px !important;
    }
    .avatar-medal {
        width: 64px !important;
        height: 64px !important;
        top: -30px !important;
        font-size: 28px !important;
    }
    .player-input-wrap {
        width: 88vw !important;
        height: 62px !important;
    }
    .player-input-icon {
        left: 12px !important;
        width: 40px !important;
        height: 40px !important;
        font-size: 20px !important;
    }
    .player-name-input {
        height: 62px !important;
        padding-left: 62px !important;
        border-radius: 20px !important;
    }
    .player-name-input .q-field__control {
        height: 58px !important;
    }
    .start-game-btn {
        min-height: 58px !important;
        font-size: 25px !important;
        width: min(340px, 86vw) !important;
    }

    .game-page {
        justify-content: flex-start !important;
        padding: 8px !important;
    }
    .game-wrap {
        width: 96vw !important;
        max-height: none !important;
        overflow-y: visible !important;
        padding: 10px !important;
        border-radius: 22px !important;
        gap: 8px !important;
    }
    .topbar {
        padding: 7px !important;
        gap: 6px !important;
        border-radius: 18px !important;
    }
    .player-chip, .money-chip, .level-chip {
        min-height: 30px !important;
        padding: 5px 9px !important;
        font-size: 10.5px !important;
    }
    .timer-row {
        flex-wrap: wrap !important;
        gap: 4px !important;
    }
    .timer-text {
        order: -1;
        width: 100% !important;
        min-width: 100% !important;
        text-align: center !important;
        font-size: 15px !important;
    }
    .timer-bar {
        height: 9px !important;
        width: 100% !important;
    }
    .question-card {
        margin-top: 6px !important;
        padding: 16px 10px !important;
        border-radius: 20px !important;
        gap: 8px !important;
    }
    .category {
        font-size: 10px !important;
        padding: 4px 10px !important;
    }
    .question {
        font-size: clamp(19px, 6vw, 28px) !important;
        line-height: 1.12 !important;
    }
    .answers-grid {
        margin-top: 12px !important;
        gap: 10px !important;
    }
    .answer-card {
        min-height: 58px !important;
        border-radius: 18px !important;
        padding: 9px 10px !important;
        font-size: 14px !important;
    }
    .help-row {
        margin-top: 6px !important;
        gap: 7px !important;
    }
    .help-btn {
        min-height: 34px !important;
        padding-inline: 9px !important;
        font-size: 10.5px !important;
    }
    .back-btn {
        min-height: 30px !important;
        font-size: 10px !important;
    }
    .premium-cards-modal {
        width: 94vw !important;
        padding: 14px !important;
        border-radius: 22px !important;
    }
    .custom-help-card {
        height: 240px !important;
    }
    .custom-help-card-img {
        height: 170px !important;
    }
    .result-modal {
        width: 94vw !important;
        max-height: 90dvh !important;
        padding: 16px !important;
        border-radius: 22px !important;
    }
    .result-highlight {
        padding: 12px !important;
        border-radius: 16px !important;
    }
    .result-btn {
        min-width: 78vw !important;
        min-height: 48px !important;
        font-size: 16px !important;
    }
}


/* ============================================================
   V20 FIX MOBILE HORIZONTAL OVERFLOW
   Foco: impedir que botões, grids e palco vazem lateralmente.
   ============================================================ */
html,
body,
#app,
.nicegui-content,
.q-layout,
.q-page-container,
.q-page {
    width: 100% !important;
    max-width: 100% !important;
    overflow-x: hidden !important;
}
* {
    min-width: 0;
}
.game-page,
.page {
    max-width: 100vw !important;
    overflow-x: hidden !important;
}
.game-wrap {
    box-sizing: border-box !important;
    max-width: calc(100vw - 16px) !important;
    overflow-x: hidden !important;
}
.topbar,
.timer-wrap,
.timer-row,
.question-card,
.answers-grid,
.help-row {
    box-sizing: border-box !important;
    width: 100% !important;
    max-width: 100% !important;
    min-width: 0 !important;
    overflow-x: hidden !important;
}
.answers-grid {
    display: grid !important;
    grid-template-columns: minmax(0, 1fr) minmax(0, 1fr) !important;
}
.answer-card,
.help-btn,
.home-action-btn,
.start-game-btn,
.small-btn,
.danger-btn {
    box-sizing: border-box !important;
    max-width: 100% !important;
    min-width: 0 !important;
}
.answer-card .q-btn__content,
.help-btn .q-btn__content,
.home-action-btn .q-btn__content,
.start-game-btn .q-btn__content {
    min-width: 0 !important;
    max-width: 100% !important;
    white-space: normal !important;
    overflow-wrap: anywhere !important;
    word-break: normal !important;
}
.answer-card .q-btn__content {
    width: 100% !important;
    text-align: center !important;
}

@media (max-width: 640px) {
    .page {
        padding-left: 6px !important;
        padding-right: 6px !important;
    }
    .game-wrap {
        width: calc(100vw - 14px) !important;
        max-width: calc(100vw - 14px) !important;
        padding: 8px !important;
        border-radius: 20px !important;
    }
    .topbar {
        width: 100% !important;
        max-width: 100% !important;
        padding: 6px !important;
        gap: 5px !important;
    }
    .player-chip,
    .money-chip,
    .level-chip {
        flex: 1 1 auto !important;
        max-width: 100% !important;
        padding-left: 7px !important;
        padding-right: 7px !important;
        font-size: 10px !important;
        white-space: nowrap !important;
    }
    .money-chip {
        flex: 0 0 auto !important;
        min-width: 54px !important;
    }
    .timer-wrap,
    .timer-row {
        width: 100% !important;
        max-width: 100% !important;
    }
    .question-card {
        width: 100% !important;
        max-width: 100% !important;
        padding: 15px 9px !important;
    }
    .answers-grid {
        width: 100% !important;
        max-width: 100% !important;
        grid-template-columns: minmax(0, 1fr) !important;
        gap: 10px !important;
        margin-left: 0 !important;
        margin-right: 0 !important;
    }
    .answer-card {
        width: 100% !important;
        max-width: 100% !important;
        min-width: 0 !important;
        margin: 0 !important;
        padding-left: 8px !important;
        padding-right: 8px !important;
        border-radius: 17px !important;
    }
    .help-row {
        width: 100% !important;
        max-width: 100% !important;
        justify-content: center !important;
        gap: 6px !important;
        padding: 0 2px !important;
    }
    .help-btn {
        flex: 0 1 auto !important;
        padding-left: 8px !important;
        padding-right: 8px !important;
        font-size: 10px !important;
    }
}

@media (max-width: 420px) {
    .game-wrap {
        width: calc(100vw - 10px) !important;
        max-width: calc(100vw - 10px) !important;
        padding: 7px !important;
    }
    .player-chip,
    .money-chip,
    .level-chip {
        font-size: 9.5px !important;
        padding-left: 6px !important;
        padding-right: 6px !important;
    }
    .question {
        font-size: clamp(18px, 5.7vw, 25px) !important;
    }
    .answer-card {
        min-height: 56px !important;
        font-size: 13.5px !important;
    }
}


/* ============================================================
   V21 MOBILE PAGE FIX — CLT SHOW
   Foco: corrigir overflow específico da tela de perguntas no mobile.
   ============================================================ */
.game-page,
.game-page .game-wrap,
.game-page .answers-grid,
.game-page .answers-grid > *,
.game-page .answer-card,
.game-page .answer-card .q-btn__content,
.game-page .question-card,
.game-page .help-row {
    box-sizing: border-box !important;
    min-width: 0 !important;
    max-width: 100% !important;
}
.game-page .answers-grid > * {
    width: 100% !important;
    justify-self: stretch !important;
}
.game-page .answer-card {
    width: 100% !important;
    display: flex !important;
}
.game-page .answer-card .q-btn__content {
    width: 100% !important;
    justify-content: center !important;
}

@media (max-width: 640px) {
    .game-page {
        width: 100% !important;
        max-width: 100% !important;
        padding: 6px !important;
    }
    .game-page .game-wrap {
        width: 100% !important;
        max-width: 100% !important;
        margin: 0 !important;
        padding: 8px 6px 10px !important;
        border-radius: 18px !important;
    }
    .game-page .topbar,
    .game-page .timer-wrap,
    .game-page .timer-row,
    .game-page .question-card,
    .game-page .answers-grid,
    .game-page .help-row {
        width: 100% !important;
        max-width: 100% !important;
        margin-left: 0 !important;
        margin-right: 0 !important;
    }
    .game-page .question-card {
        padding-left: 8px !important;
        padding-right: 8px !important;
    }
    .game-page .answers-grid {
        grid-template-columns: minmax(0, 1fr) !important;
        gap: 10px !important;
    }
    .game-page .answers-grid > * {
        width: 100% !important;
        max-width: 100% !important;
        min-width: 0 !important;
        margin: 0 !important;
    }
    .game-page .answer-card {
        width: 100% !important;
        max-width: 100% !important;
        min-width: 0 !important;
        margin: 0 !important;
        padding: 9px 8px !important;
        border-radius: 16px !important;
    }
    .game-page .help-row {
        flex-wrap: wrap !important;
        justify-content: center !important;
        gap: 6px !important;
    }
}

@media (max-width: 420px) {
    .game-page { padding: 4px !important; }
    .game-page .game-wrap {
        padding: 8px 5px 10px !important;
        border-radius: 16px !important;
    }
    .game-page .topbar { padding: 5px !important; gap: 4px !important; }
    .game-page .question-card { padding-left: 7px !important; padding-right: 7px !important; }
    .game-page .answer-card { padding: 8px 6px !important; }
}


/* ============================================================
   V22 FIX HOME CONFIG BUTTON — CLT SHOW
   Corrige quebra da palavra CONFIGURAÇÕES no botão da home.
   ============================================================ */
.home-button-row {
    flex-wrap: nowrap !important;
    align-items: center !important;
    justify-content: center !important;
}
.home-action-btn {
    flex: 0 1 auto !important;
}
.home-config {
    width: min(440px, 46vw) !important;
    min-width: 340px !important;
    font-size: clamp(22px, 2.15vw, 34px) !important;
    letter-spacing: .035em !important;
}
.home-config .q-btn__content,
.home-play .q-btn__content {
    display: inline-flex !important;
    flex-direction: row !important;
    flex-wrap: nowrap !important;
    align-items: center !important;
    justify-content: center !important;
    white-space: nowrap !important;
    gap: 12px !important;
}
.home-config .q-btn__content > *,
.home-play .q-btn__content > * {
    white-space: nowrap !important;
    overflow-wrap: normal !important;
    word-break: keep-all !important;
    flex: 0 0 auto !important;
}
.home-config .q-icon,
.home-play .q-icon {
    flex: 0 0 auto !important;
    font-size: .95em !important;
}

/* Em telas intermediárias, empilha os botões antes de forçar quebra do texto */
@media (max-width: 900px) {
    .home-button-row {
        flex-wrap: wrap !important;
    }
    .home-config,
    .home-play {
        width: min(420px, 88vw) !important;
        min-width: 0 !important;
    }
    .home-config {
        font-size: clamp(20px, 5.2vw, 30px) !important;
    }
}

@media (max-width: 420px) {
    .home-config,
    .home-play {
        width: 90vw !important;
        min-height: 56px !important;
    }
    .home-config {
        font-size: 19px !important;
        letter-spacing: .015em !important;
    }
    .home-config .q-btn__content,
    .home-play .q-btn__content {
        gap: 8px !important;
    }
}


/* ============================================================
   V23 CONFIG PASSWORD — CLT SHOW
   Proteção simples para a tela de configurações.
   ============================================================ */
.config-page .btn-ghost,
.config-page .back-btn {
    min-width: 180px !important;
}


        </style>
        """
    )


def render_scoreboard(limit: int = 5) -> None:
    scores = get_scores()[:limit]
    with ui.card().classes("score-card"):
        with ui.row().classes("score-header-row"):
            ui.html('<div class="score-trophy">🏆</div>')
            with ui.column().classes("score-header-text gap-0"):
                ui.label("Ranking").classes("section-title")
                if not scores:
                    ui.label("Ainda sem partidas registradas.").classes("muted")
        if scores:
            with ui.column().classes("score-list"):
                for pos, s in enumerate(scores, start=1):
                    with ui.row().classes("score-row"):
                        ui.label(f"{pos}º").classes("score-pos")
                        ui.label(str(s.get("jogador", "Jogador"))).classes("score-name")
                        ui.label(money(int(s.get("pontos", 0)))).classes("score-money")


@ui.page("/")
def home() -> None:
    ui.add_head_html('<link rel="preload" href="/assets/logo_main.png" as="image">')
    render_shell()

    with ui.column().classes("page home-screen"):
        with ui.card().classes("glass-card home-hero-card center"):
            ui.image("/assets/logo_main.png").classes("logo-hero")
            with ui.row().classes("home-button-row"):
                ui.button("JOGAR", icon="play_arrow", on_click=lambda: ui.navigate.to("/player")).classes("home-action-btn home-play")
                ui.button("CONFIGURAÇÕES", icon="settings", on_click=lambda: ui.navigate.to("/config-login")).classes("home-action-btn home-config")
            render_scoreboard(limit=5)


@ui.page("/player")
def player_page() -> None:
    render_shell()
    with ui.column().classes("page player-screen"):
        ui.image("/assets/logo_main.png").classes("logo-hero")
        with ui.row().classes("player-title-row"):
            ui.html('<span class="gold-line"></span><span class="spark">✦</span>')
            ui.label("Informe o nome do jogador").classes("player-title")
            ui.html('<span class="spark">✦</span><span class="gold-line"></span>')
        with ui.card().classes("glass-card player-form-card"):
            ui.html('<div class="avatar-medal"><span>👤</span></div>')
            with ui.element("div").classes("player-input-wrap"):
                ui.html('<div class="player-input-icon">👤</div>')
                name = ui.input(placeholder="Digite seu nome aqui...").props("borderless").classes("player-name-input")
            ui.button("▶ Começar", on_click=lambda: start_game(name.value)).classes("start-game-btn")
        ui.button("← Voltar", on_click=lambda: ui.navigate.to("/")).props("flat").classes("player-back-btn")


def start_game(name: str) -> None:
    app.storage.user["player"] = name.strip() if name else "Jogador"
    ui.navigate.to("/game")




def is_config_authenticated() -> bool:
    return bool(app.storage.user.get("config_authenticated"))


@ui.page("/config-login")
def config_login_page() -> None:
    render_shell()

    def validate_password() -> None:
        password = str(password_input.value or "")
        if password == CONFIG_PASSWORD:
            app.storage.user["config_authenticated"] = True
            ui.navigate.to("/config")
            return
        status.text = "Senha incorreta."
        status.classes(replace="status err")
        password_input.value = ""

    with ui.column().classes("page player-screen"):
        ui.image("/assets/logo_main.png").classes("logo-small")
        ui.label("Área restrita").classes("page-title")
        with ui.card().classes("glass-card player-form-card"):
            ui.html('<div class="avatar-medal"><span>🔐</span></div>')
            with ui.element("div").classes("player-input-wrap"):
                ui.html('<div class="player-input-icon">🔑</div>')
                password_input = ui.input(placeholder="Digite a senha...").props("borderless password").classes("player-name-input")
                password_input.on("keydown.enter", lambda _: validate_password())
            ui.button("Entrar", on_click=validate_password).classes("start-game-btn")
            status = ui.label("").classes("status")
        ui.button("← Voltar", on_click=lambda: ui.navigate.to("/")).props("flat").classes("player-back-btn")


@ui.page("/config")
def config_page() -> None:
    render_shell()
    if not is_config_authenticated():
        ui.navigate.to("/config-login")
        return

    with ui.column().classes("page config-page"):
        ui.image("/assets/logo_main.png").classes("logo-small")
        ui.label("Configurações").classes("page-title")

        with ui.card().classes("glass-card panel-card"):
            ui.label("Banco de perguntas").classes("section-title")
            ui.label("Envie um arquivo .xlsx baseado no template. Também aceito .csv com os mesmos nomes de colunas.").classes("muted")
            with ui.row().classes("gap-3 row-wrap"):
                ui.button("Baixar template XLSX", on_click=lambda: ui.download(str(TEMPLATE_FILE))).classes("small-btn")
                ui.button("Baixar perguntas atuais", on_click=lambda: ui.download(str(QUESTIONS_FILE))).classes("small-btn")

            async def handle_upload(e: events.UploadEventArguments) -> None:
                try:
                    dest = UPLOAD_DIR / e.name
                    content = e.content.read()
                    dest.write_bytes(content)
                    count = import_questions(dest)
                    status.text = f"{count} perguntas importadas com sucesso."
                    status.classes(replace="status ok")
                except Exception as exc:
                    status.text = f"Falha ao importar: {exc}"
                    status.classes(replace="status err")

            ui.upload(on_upload=handle_upload, auto_upload=True, max_file_size=5_000_000).props("accept=.xlsx,.xlsm,.csv").classes("upload-box")
            status = ui.label("").classes("status")

        with ui.card().classes("glass-card panel-card"):
            ui.label("Score").classes("section-title")
            ui.label("Resetar score apaga apenas o ranking local; as perguntas permanecem intactas.").classes("muted")

            def ask_reset() -> None:
                with ui.dialog() as dialog, ui.card().classes("confirm-card stable-modal"):
                    ui.label("Resetar ranking?").classes("section-title")
                    ui.label("Essa ação não pode ser desfeita.").classes("muted")
                    with ui.row().classes("justify-end w-full gap-2"):
                        ui.button("Cancelar", on_click=dialog.close).props("flat").classes("btn-ghost")
                        ui.button("Resetar", on_click=lambda: (reset_scores(), dialog.close(), ui.notify("Score resetado."))).classes("danger-btn")
                dialog.open()

            ui.button("Resetar score", on_click=ask_reset).classes("danger-btn")
            render_scoreboard(limit=10)

        with ui.row().classes("gap-3 row-wrap justify-center"):
            ui.button("Sair da área restrita", on_click=lambda: (app.storage.user.__setitem__("config_authenticated", False), ui.navigate.to("/"))).props("flat").classes("btn-ghost")
            ui.button("Voltar", on_click=lambda: ui.navigate.to("/")).props("flat").classes("back-btn")


@ui.page("/game")
def game_page() -> None:
    render_shell()
    player = app.storage.user.get("player") or "Jogador"
    session = GameSession(player)
    with ui.column().classes("page game-page"):
        content = ui.column().classes("game-wrap")
    timer_ref = {"timer": None}
    refs: Dict[str, Any] = {}
    result_open = {"value": False}

    with ui.dialog().props("persistent") as result_dialog:
        with ui.card().classes("result-modal correct stable-modal") as result_card:
            result_badge = ui.label("✔").classes("result-badge")
            result_title = ui.label("Resposta correta!").classes("result-title")
            result_subtitle = ui.label("").classes("result-subtitle")

            with ui.element("div").classes("result-highlight") as selected_box:
                ui.label("Sua resposta").classes("result-label")
                selected_answer_label = ui.label("").classes("result-answer")

            with ui.element("div").classes("result-highlight"):
                ui.label("Resposta correta").classes("result-label")
                correct_answer_label = ui.label("").classes("result-answer")
                ui.label("Por que esta é a correta").classes("result-label")
                explanation_label = ui.label("").classes("result-explanation")

            with ui.row().classes("result-actions"):
                next_result_btn = ui.button("Próxima pergunta", on_click=lambda: handle_result_next()).classes("small-btn result-btn")
                finish_result_btn = ui.button("Ver resultado final", on_click=lambda: handle_result_finish()).classes("danger-btn result-btn")

    def refresh_timer_only() -> None:
        if session.finished:
            return
        total_time = question_time(session.current["pergunta"])
        if refs.get("timer_bar"):
            refs["timer_bar"].value = min(max(session.remaining, 0) / max(total_time, 1), 1.0)
        if refs.get("timer_text"):
            refs["timer_text"].text = f"{session.remaining}s"

    def render() -> None:
        content.clear()
        refs.clear()
        with content:
            if session.finished:
                render_finish(session)
                if timer_ref["timer"]:
                    timer_ref["timer"].cancel()
                return

            q = session.current
            total_time = question_time(q["pergunta"])
            with ui.row().classes("topbar"):
                ui.label(session.player).classes("player-chip")
                ui.label(f"Pergunta {session.index + 1}/{len(session.questions)}").classes("level-chip")
                ui.label(f"Prêmio: {money(session.level_points)}").classes("level-chip")
                ui.label(money(session.points)).classes("money-chip")

            with ui.column().classes("timer-wrap"):
                with ui.row().classes("timer-row"):
                    refs["timer_bar"] = ui.linear_progress(value=min(max(session.remaining, 0) / max(total_time, 1), 1.0)).classes("timer-bar")
                    refs["timer_text"] = ui.label(f"{session.remaining}s").classes("timer-text")

            with ui.card().classes("glass-card-blue question-card"):
                ui.label(q.get("categoria") or "CLT").classes("category")
                ui.label(q["pergunta"]).classes("question")

            with ui.grid(columns=2).classes("answers-grid"):
                for i, option in enumerate(q["opcoes"]):
                    disabled = i in session.disabled_options
                    text = f"{LETTERS[i]}. {option}" if not disabled else f"{LETTERS[i]}. Eliminada"
                    btn = ui.button(text, on_click=lambda i=i: choose_answer(i)).classes("answer-card")
                    if disabled:
                        btn.disable()
                        btn.classes(add="eliminated")

            with ui.row().classes("help-row"):
                cards_btn = ui.button("🃏 Cartas", on_click=open_help_cards).classes("help-btn")
                skip_btn = ui.button("⏭️ Pular", on_click=skip_question).classes("help-btn")
                time_btn = ui.button("⏱️ +1 min", on_click=extra_time).classes("help-btn")
                if session.used_help["cards"]:
                    cards_btn.disable()
                if session.used_help["skip"]:
                    skip_btn.disable()
                if session.used_help["time"]:
                    time_btn.disable()

            ui.button("Sair", on_click=lambda: ui.navigate.to("/")).props("flat").classes("back-btn")

    def choose_answer(i: int) -> None:
        if i in session.disabled_options or session.finished:
            return
        session.selected = i
        with ui.dialog() as dialog, ui.card().classes("confirm-card stable-modal"):
            refs["confirm_dialog"] = dialog
            ui.label("Confirmar resposta?").classes("section-title")
            ui.label(f"{LETTERS[i]}. {session.current['opcoes'][i]}").classes("muted")
            with ui.row().classes("justify-end w-full gap-2"):
                ui.button("Trocar", on_click=dialog.close).props("flat").classes("btn-ghost")
                ui.button("Confirmar", on_click=lambda: confirm_answer(i, dialog)).classes("small-btn")
        dialog.open()

    def set_visible(element: Any, visible: bool) -> None:
        try:
            element.set_visibility(visible)
        except Exception:
            element.visible = visible

    def handle_result_next() -> None:
        result_open["value"] = False
        result_dialog.close()
        session.next_question()
        render()

    def handle_result_finish() -> None:
        result_open["value"] = False
        result_dialog.close()
        render()

    def show_result_modal(ok: bool, selected_idx: Optional[int], timed_out: bool = False) -> None:
        result_open["value"] = True
        correct_idx = LETTERS.index(session.current["correta"])
        correct_text = f"{LETTERS[correct_idx]}. {session.current['opcoes'][correct_idx]}"
        chosen_text = "Tempo esgotado" if timed_out and selected_idx is None else (f"{LETTERS[selected_idx]}. {session.current['opcoes'][selected_idx]}" if selected_idx is not None else "Nenhuma resposta selecionada")
        explanation = (session.current.get("explicacao") or "Sem explicação cadastrada para esta pergunta.").strip()
        explanation = re.sub(r'^(Explica\w*:\s*|Resposta correta:\s*[A-D]\.\s*)', '', explanation, flags=re.I)

        result_card.classes(replace="result-modal correct stable-modal" if ok else "result-modal wrong stable-modal")
        result_badge.text = "✔" if ok else "✖"
        result_title.text = "Resposta correta!" if ok else ("Tempo esgotado!" if timed_out else "Resposta incorreta!")
        result_subtitle.text = f"Você ganhou {money(session.level_points)} nesta pergunta." if ok else "A rodada foi encerrada. Veja abaixo a resposta correta."
        selected_answer_label.text = chosen_text
        correct_answer_label.text = correct_text
        explanation_label.text = explanation

        set_visible(selected_box, not ok)
        set_visible(next_result_btn, ok)
        set_visible(finish_result_btn, not ok)

        result_dialog.open()
        ui.run_javascript("setTimeout(() => { navigator.vibrate && navigator.vibrate([80,40,80]); }, 80);" if ok else "setTimeout(() => { navigator.vibrate && navigator.vibrate([160,60,160]); }, 80);")

    def confirm_answer(i: Optional[int], dialog=None, timed_out: bool = False) -> None:
        if result_open["value"]:
            return
        if dialog:
            dialog.close()
        ok = session.answer(i)
        show_result_modal(ok, i, timed_out=timed_out)

    def tick() -> None:
        if result_open["value"]:
            return
        if session.finished:
            render()
            return
        session.remaining -= 1
        if session.remaining <= 0:
            if refs.get("confirm_dialog"):
                refs["confirm_dialog"].close()
            confirm_answer(None, None, timed_out=True)
        else:
            refresh_timer_only()

    def open_help_cards() -> None:
        if session.used_help["cards"] or session.finished:
            return
        cards = [
            {"label": "ELIMINAR 1", "remove": 1, "desc": "Remove 1 alternativa errada"},
            {"label": "ELIMINAR 2", "remove": 2, "desc": "Remove 2 alternativas erradas"},
            {"label": "ELIMINAR 3", "remove": 3, "desc": "Remove 3 alternativas erradas"},
            {"label": "AZAR", "remove": 0, "desc": "Não remove nenhuma opção"},
        ]
        random.shuffle(cards)
        with ui.dialog() as dialog:
            with ui.card().classes("premium-cards-modal stable-modal"):
                with ui.row().classes("modal-head"):
                    ui.image("/assets/card_back.svg").classes("modal-card-icon")
                    with ui.column().classes("gap-0 modal-title-box"):
                        ui.label("Suas cartas de ajuda").classes("modal-title")
                        ui.label("Escolha uma carta. O efeito só aparece depois da escolha.").classes("muted")
                    ui.space()
                    ui.button("×", on_click=dialog.close).classes("modal-close")
                with ui.grid(columns=4).classes("premium-cards-grid"):
                    for c in cards:
                        with ui.card().classes("custom-help-card") as card_el:
                            card_el.on("click", lambda c=c: apply_card(c, dialog))
                            ui.image("/assets/card_back.svg").classes("custom-help-card-img")
                            ui.label("CLT SHOW").classes("custom-help-card-brand")
                            ui.label("CLIQUE PARA VIRAR").classes("custom-help-card-caption")
                ui.label("Regra: as cartas podem ser usadas apenas uma vez por partida.").classes("modal-note")
        dialog.open()

    def apply_card(card: Dict[str, Any], dialog) -> None:
        dialog.close()
        session.used_help["cards"] = True
        correct_idx = LETTERS.index(session.current["correta"])
        wrong = [i for i in range(4) if i != correct_idx and i not in session.disabled_options]
        random.shuffle(wrong)
        for i in wrong[: card["remove"]]:
            session.disabled_options.add(i)
        ui.notify(f"Carta revelada: {card['label']} — {card.get('desc', '')}")
        render()

    def skip_question() -> None:
        if session.used_help["skip"] or session.finished:
            return
        session.used_help["skip"] = True
        ui.notify("Pergunta pulada.")
        session.next_question()
        render()

    def extra_time() -> None:
        if session.used_help["time"] or session.finished:
            return
        session.used_help["time"] = True
        session.remaining += 60
        ui.notify("+60 segundos adicionados.")
        render()

    render()
    timer_ref["timer"] = ui.timer(1.0, tick)


def render_finish(session: GameSession) -> None:
    with ui.column().classes("finish-screen"):
        ui.image("/assets/logo_main.png").classes("logo-small")
        ui.label("Fim de jogo").classes("page-title")
        ui.label(f"{session.player}, sua pontuação foi {money(session.points)}").classes("final-score")
        ui.label(f"Acertos: {session.correct}/{len(session.questions)}").classes("muted")
        with ui.row().classes("gap-3 row-wrap justify-center"):
            ui.button("Jogar novamente", on_click=lambda: ui.navigate.to("/player")).classes("small-btn")
            ui.button("Início", on_click=lambda: ui.navigate.to("/")).classes("small-btn")
        render_scoreboard(limit=10)


app.add_static_files("/assets", ASSET_DIR)

if not QUESTIONS_FILE.exists():
    save_json(QUESTIONS_FILE, DEFAULT_QUESTIONS)
if not SCORES_FILE.exists():
    save_json(SCORES_FILE, [])

if __name__ in {"__main__", "__mp_main__"}:
    ui.run(
        title="CLT SHOW",
        host=os.getenv("HOST", "0.0.0.0"),
        port=int(os.getenv("PORT", "8080")),
        storage_secret=os.getenv("STORAGE_SECRET", "clt-show-dev-secret"),
        reload=False,
    )
