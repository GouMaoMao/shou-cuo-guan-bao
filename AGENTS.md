# 手搓管报 Project Guidelines

## Python Environment

This repository uses the Conda-style Python environment located at `.venv`.

On Windows, always run Python through:

```powershell
.\.venv\python.exe
```

Do not use the system `python`, a globally installed `pytest`, or
`.\.venv\Scripts\python.exe`. The interpreter for this repository is located
directly at `.venv\python.exe`.

## Required Reading

Follow [Coding Standards](docs/coding-standards.md) when changing code. It is the
source for development conventions, dependency boundaries, and
[quality checks](docs/coding-standards.md#10-质量门禁).

Read other documentation as needed:

- [README](README.md): end-user introduction, quick start, and usage notes for finance users.
- [Development](docs/development.md): source setup, technical stack, local development, and build/release instructions.
- [Roadmap](docs/roadmap.md): optional, unscheduled enhancements, not current capabilities or authorization to implement them.
