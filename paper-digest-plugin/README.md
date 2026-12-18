# Paper digest

DeepSeek Harness Host plugin that bundles the `paper-digest` skill. It registers the skill into the Host `skills` registry on activation, so the skill shows up in the agent catalog without copying files into `~/.dsh/skills`.

## What it does

`paper-digest` turns one paper PDF into a Chinese Word reading report:

1. Converts the PDF to `.docx` (pdf2docx) and reads the text, or extracts text directly when the conversion is poor.
2. Organises the body as 背景 / 问题 / 动机 / 方法 / 结果 / 总结.
3. Crops every figure out of the rendered PDF pages and inserts it next to the paragraph that discusses it.
4. Rebuilds every table as a native Word table.
5. Adds a 读法 paragraph after each figure and table, and expands English abbreviations in parentheses at first mention.
6. Asks the user for the working directory and the output `.docx` path before starting when they were not specified.

The full workflow lives in [skill/SKILL.md](skill/SKILL.md).

## Usage

Ask for a paper to be turned into a reading report, or load the skill explicitly:

```
skill paper-digest
```

The plugin only registers the skill; the conversion itself runs with Python (`python-docx`, `Pillow`, `pdf2docx`), poppler (`pdftotext`, `pdftoppm`) and LibreOffice, all of which the report pipeline detects at run time.

## Configuration

The plugin row accepts an optional `skillFile` override (absolute path, or relative to the package root) to load a different `SKILL.md`. Empty or omitted uses the bundled `skill/SKILL.md`.

## Install

Install this directory as a local bundle from the workspace: it is a package with `dsh.bundle.patch`, so Plugin Manager can link it directly. Removing the bundle unregisters the skill.

> **Note:** if a user-level copy of `paper-digest` also exists under `~/.dsh/skills`, the `@weibaohui/skills-management` provider (`ntd-skills`, rank 100) outranks runtime-registered skills (rank 250) and keeps the plugin copy shadowed. Move that directory out of `~/.dsh/skills` so the bundled skill takes effect.
