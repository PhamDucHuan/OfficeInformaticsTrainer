"""Validate every exam.json before build and packaging."""
from __future__ import annotations

import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
EXAMS = ROOT / "MosTrainer" / "Exams"
PROGRAMS = {"mos", "cntt-basic", "cntt-advanced"}
VERSIONS = {"2016", "2019", "365"}
CATEGORIES = {"practice", "mock-1", "mock-2"}
APPS = {"word", "excel", "powerpoint", "ppt", "windows", "combined"}


def fail(errors: list[str], path: Path, message: str) -> None:
    errors.append(f"{path.relative_to(ROOT)}: {message}")


def main() -> int:
    errors: list[str] = []
    ids: set[str] = set()
    if not EXAMS.is_dir():
        fail(errors, EXAMS, "missing exams directory")
        print("\n".join(errors))
        return 1

    for path in sorted(EXAMS.rglob("exam.json")):
        try:
            data = json.loads(path.read_text(encoding="utf-8-sig"))
        except (json.JSONDecodeError, UnicodeDecodeError) as error:
            fail(errors, path, f"invalid JSON: {error}")
            continue

        if not isinstance(data, dict):
            fail(errors, path, "root value must be an object")
            continue

        exam_id = data.get("id")
        if not isinstance(exam_id, str) or not exam_id.strip():
            fail(errors, path, "missing non-empty id")
        elif exam_id in ids:
            fail(errors, path, f"duplicate id: {exam_id}")
        else:
            ids.add(exam_id)

        program = data.get("program", "mos")
        if program not in PROGRAMS:
            fail(errors, path, f"invalid program: {program}")

        office = data.get("officeVersion", "365")
        if program == "mos" and office not in VERSIONS:
            fail(errors, path, f"invalid Office version: {office}")

        category = data.get("category", "practice")
        if category not in CATEGORIES:
            fail(errors, path, f"invalid category: {category}")

        app = data.get("app")
        if app not in APPS:
            fail(errors, path, f"invalid app: {app}")

        study_only = data.get("studyOnly", False)
        if not isinstance(study_only, bool):
            fail(errors, path, "studyOnly must be a boolean")

        template = data.get("template")
        if not study_only:
            if not isinstance(template, str) or not template.strip():
                fail(errors, path, "missing template name")
            elif not (path.parent / template).is_file():
                fail(errors, path, f"missing template file: {template}")

        task_groups = []
        if program == "mos":
            tasks = data.get("tasks")
            if not isinstance(tasks, list):
                fail(errors, path, "tasks must be an array")
            else:
                task_groups = [tasks]
        else:
            sections = data.get("sections")
            if not isinstance(sections, list) or not sections:
                fail(errors, path, "sections must be a non-empty array")
            else:
                for section_index, section in enumerate(sections, start=1):
                    if not isinstance(section, dict):
                        fail(errors, path, f"sections[{section_index}] must be an object")
                        continue
                    tasks = section.get("tasks")
                    if not isinstance(tasks, list):
                        fail(errors, path, f"sections[{section_index}].tasks must be an array")
                    else:
                        task_groups.append(tasks)

        for group_index, tasks in enumerate(task_groups, start=1):
            for index, task in enumerate(tasks, start=1):
                if not isinstance(task, dict):
                    fail(errors, path, f"task group {group_index}, task {index} must be an object")
                    continue
                checks = task.get("checks")
                if not isinstance(checks, list):
                    fail(errors, path, f"task group {group_index}, task {index}.checks must be an array")
                else:
                    for check_index, check in enumerate(checks, start=1):
                        if not isinstance(check, dict):
                            fail(errors, path, f"task group {group_index}, task {index}.checks[{check_index}] must be an object")
                        elif not isinstance(check.get("type"), str) or not check["type"].strip():
                            fail(errors, path, f"task group {group_index}, task {index}.checks[{check_index}] missing type")

    if errors:
        print(f"Exam validation failed: {len(errors)} error(s)")
        print("\n".join(errors))
        return 1

    print(f"Exam validation passed: {len(list(EXAMS.rglob('exam.json')))} exam.json files.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
