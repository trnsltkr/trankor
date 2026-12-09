import base64, json, os, pathlib, subprocess, sys

from docx import Document
from docx.shared import Pt

ROOT = pathlib.Path(__file__).resolve().parent.parent
INBOX, OUT = ROOT / "inbox", ROOT / "outputs"
PROMPT = (ROOT / "prompt.md").read_text(encoding="utf-8")
MODEL = os.environ.get("CLAUDE_MODEL", "claude-sonnet-5-5")
OUT.mkdir(exist_ok=True)


def extract_json(text: str) -> dict:
    a, b = text.find("{"), text.rfind("}")
    if a < 0 or b < 0:
        raise ValueError("В ответе модели нет JSON:\n" + text[:500])
    return json.loads(text[a : b + 1])


def run_api(pdf: pathlib.Path) -> dict:
    import anthropic

    client = anthropic.Anthropic()
    data = base64.standard_b64encode(pdf.read_bytes()).decode()
    resp = client.messages.create(
        model=MODEL,
        max_tokens=32000,
        tools=[{"type": "web_search_20250305", "name": "web_search", "max_uses": 20}],
        messages=[{"role": "user", "content": [
            {"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": data}},
            {"type": "text", "text": PROMPT},
        ]}],
    )
    return extract_json("".join(b.text for b in resp.content if b.type == "text"))


def run_cli(pdf: pathlib.Path) -> dict:
    prompt = f"Прочитай файл {pdf} (инструмент Read) и выполни задание.\n\n{PROMPT}"
    r = subprocess.run(
        ["claude", "-p", prompt, "--model", MODEL, "--allowedTools", "Read", "WebSearch", "WebFetch"],
        capture_output=True, text=True, timeout=3000,
    )
    if r.returncode != 0:
        raise RuntimeError(r.stderr[-1000:])
    return extract_json(r.stdout)


def build_docx(pdf: pathlib.Path, res: dict) -> pathlib.Path:
    doc = Document()
    doc.styles["Normal"].font.size = Pt(11)
    doc.add_heading(f"Вопросы к автору: {pdf.name}", level=1)
    if res.get("limitations"):
        p = doc.add_paragraph()
        p.add_run("Ограничения анализа: ").bold = True
        p.add_run(res["limitations"])
    qs = res.get("questions", [])
    if not qs:
        doc.add_paragraph("Проблем не найдено.")
    for i, q in enumerate(qs, 1):
        doc.add_heading(f"{q.get('n', i)}. {q.get('place', '')}", level=2)
        for label, key in (("Проблема", "problem"), ("Обоснование и стандарты", "rationale")):
            p = doc.add_paragraph()
            p.add_run(label + ": ").bold = True
            p.add_run(str(q.get(key, "")))
        doc.add_paragraph().add_run("Варианты решения/перевода:").bold = True
        for o in q.get("options", []):
            doc.add_paragraph(str(o), style="List Bullet")
    if res.get("sources"):
        doc.add_heading("Источники", level=2)
        for s in res["sources"]:
            doc.add_paragraph(str(s), style="List Bullet")
    path = OUT / f"{pdf.stem}.docx"
    doc.save(path)
    return path


def main() -> int:
    only = os.environ.get("ONLY_FILE", "").strip()
    force = os.environ.get("FORCE", "").lower() == "true"
    pdfs = [INBOX / only] if only else sorted(INBOX.glob("*.pdf"))
    todo = [p for p in pdfs if p.exists() and (force or not (OUT / f"{p.stem}.docx").exists())]
    print(f"К обработке: {[p.name for p in todo]}")

    if os.environ.get("ANTHROPIC_API_KEY"):
        runner = run_api
    elif os.environ.get("CLAUDE_CODE_OAUTH_TOKEN"):
        runner = run_cli
    else:
        print("Нет ни ANTHROPIC_API_KEY, ни CLAUDE_CODE_OAUTH_TOKEN", file=sys.stderr)
        return 1

    failed = 0
    for pdf in todo:
        try:
            print("->", build_docx(pdf, runner(pdf)))
        except Exception as e:  # продолжаем с остальными файлами
            failed += 1
            print(f"ОШИБКА {pdf.name}: {e}", file=sys.stderr)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
