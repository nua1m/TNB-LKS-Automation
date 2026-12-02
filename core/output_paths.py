"""Choose readable names for generated files without reusing an existing path."""
from pathlib import Path


def next_available_path(path: Path) -> Path:
    path = Path(path)
    if not path.exists():
        return path
    for number in range(2, 10000):
        candidate = path.with_name(f"{path.stem} ({number}){path.suffix}")
        if not candidate.exists():
            return candidate
    raise FileExistsError(f"Could not find a free filename beside {path.name}")
