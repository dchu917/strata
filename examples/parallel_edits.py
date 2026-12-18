"""Simulate three agents editing separate copies of a shared PowerPoint deck."""
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import tempfile

from pptx import Presentation

import strata


TASKS = (
    ("agent1", "Overview", "Introducing offline mode"),
    ("agent2", "Demo", "Disconnect, edit a note, then reconnect"),
    ("agent3", "Timeline", "Preview in June, launch in July"),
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

    workspace = strata.Workspace(path)
    workspace.branch([name for name, _, _ in TASKS])
    original = path.read_bytes()
    with ThreadPoolExecutor(max_workers=len(TASKS)) as pool:
        jobs = [pool.submit(edit, workspace.path(task[0]), i, *task) for i, task in enumerate(TASKS)]
        for job in jobs:
            job.result()

    for name, _, _ in TASKS:
        result = workspace.submit(name)
        if result["result"] != "synced":
            raise SystemExit(f"Stopped at {name}: {result}")
        print(f"{name} submitted → draft {result['head'][:10]}")

    # Simulated reviewer for this disposable example only.
    review = workspace.review("request", author="agent:coordinator", reviewer="user:alex")
    if path.read_bytes() != original:
        raise SystemExit("Main changed before approval")
    print("Main still at v1. Review pending:", review["request"])
    workspace.review("approve", request=review["request"], author="user:alex",
                     message="Reviewed all three slides in the demo")
    print("Simulated approval → main v2")

    merged = strata.open(path)
    if not merged.tracked or merged.is_dirty() or merged.verify():
        raise SystemExit("Could not verify the merged deck")
    print(f'See the history: strata log "{path}"')
    print(f'Review all changes: strata diff "{path}" v1 HEAD')


if __name__ == "__main__":
    main()
