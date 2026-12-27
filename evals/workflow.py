"""Create an isolated exercise using the target CLI and synthetic inputs."""
import argparse
from pathlib import Path
import shlex
import shutil
import sys

from docx import Document


def prepare(dest, command, sample):
    dest.mkdir(parents=True)
    python = dest / "python"
    python.write_text(f'#!/bin/sh\nexec {shlex.quote(sys.executable)} "$@"\n', encoding="utf-8")
    python.chmod(0o755)
    shutil.copyfile(sample, dest / "sample.docx")
    shutil.copyfile(Path(__file__).with_name("workflow.txt"), dest / "task.txt")
    doc = Document()
    p = doc.add_paragraph("Автор: Старый ")
    p.add_run("Студент")
    doc.add_paragraph("Работа №[%s]")
    doc.add_paragraph("{title}")
    doc.add_paragraph("Вариант {variant}")
    doc.save(dest / "old.docx")
    for name, body in {
        "bad": "versoin: 1\ntoc: {depth: 2}\n",
        "missing": "covers: {a: {file: old.docx, fields: {variant: '{variant}', number: 'Работа №[%s]'}}}\n"
                   "profiles: {lab: {cover: a}}\n",
        "report": "profile: lab\nnumber: 7\ntitle: Проверка\nblocks: [{h1: Тема}, Текст]\n",
    }.items():
        (dest / (name + ".yaml")).write_text(body, encoding="utf-8")
    wrapper = dest / "docx-report"
    wrapper.write_text(f"""#!{sys.executable}
import json, os, subprocess, sys, time
from pathlib import Path
start = time.monotonic()
status = subprocess.call([{str(command.absolute())!r}, *sys.argv[1:]],
                         env=dict(os.environ, DOCX_REPORT_CONFIG="-"))
with Path(__file__).with_name("calls.jsonl").open("a", encoding="utf-8") as file:
    print(json.dumps(dict(args=sys.argv[1:], code=status, elapsed=time.monotonic()-start)), file=file)
sys.exit(status)
""", encoding="utf-8")
    wrapper.chmod(0o755)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("dest", type=Path)
    parser.add_argument("command", type=Path)
    parser.add_argument("sample", type=Path)
    args = parser.parse_args()
    prepare(args.dest, args.command, args.sample)
