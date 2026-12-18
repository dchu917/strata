"""Simulate three agents editing separate copies of a shared PowerPoint deck."""
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import shutil
import tempfile

from pptx import Presentation

import strata


TASKS = (
    ("codex", "Overview", "Introducing offline mode"),
    ("claude", "Demo", "Disconnect, edit a note, then reconnect"),
    ("gemini", "Timeline", "Preview in June, launch in July"),
)


def edit(copy, index, agent, title, text):
    with strata.session(copy, author=f"agent:{agent}", message=f"Update {title}") as session:
        deck = Presentation(session.path)
        deck.slides[index].placeholders[1].text = text
        deck.save(session.path)


def main():
    # A new directory keeps the demo separate from existing files and path-based backups.
    folder = Path(tempfile.mkdtemp(prefix="strata-demo-", dir=Path.cwd()))
    path = folder / "launch.pptx"
    print(f"Working deck: {path}")
    with strata.session(path, author="user:alex", message="Launch outline"):
        deck = Presentation()
        for _, title, _ in TASKS:
            slide = deck.slides.add_slide(deck.slide_layouts[1])
            slide.shapes.title.text = title
            slide.placeholders[1].text = "Draft"
        deck.save(path)

    # All copies start at the same commit. Only the coordinator writes to launch.pptx.
    copies = [folder / f"{agent}.pptx" for agent, _, _ in TASKS]
    for copy in copies:
        shutil.copyfile(path, copy)
    with ThreadPoolExecutor(max_workers=len(TASKS)) as pool:
        jobs = [pool.submit(edit, copies[i], i, *task) for i, task in enumerate(TASKS)]
        for job in jobs:
            job.result()

    for copy in copies:
        result = strata.merge(path, copy, author="agent:coordinator")
        if result["result"] == "conflicts":
            raise SystemExit(f"Stopped at {copy.name}: {result['conflicts']}")
        print(f"{copy.name} → {result['commit']['version']} ({result['result']})")

    merged = strata.open(path)
    if not merged.tracked or merged.is_dirty() or merged.verify():
        raise SystemExit("Could not verify the merged deck")
    print(f'See the history: strata log "{path}"')
    print(f'Review all changes: strata diff "{path}" v1 HEAD')


if __name__ == "__main__":
    main()
