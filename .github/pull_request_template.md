## What and why

<!-- What this changes and the problem it solves. -->

## Checklist

- [ ] I edited the sources (`.agents/skills/`, `shared/`, `plugin.yaml`), ran `python tools/sync_plugins.py` and committed what it wrote.
- [ ] I bumped the version of every skill and plugin I changed (`python tools/check_versions.py`).
- [ ] Tests cover the change and `python -m pytest -q` passes.
- [ ] `ruff check .`, `python tools/check_skills.py` and `python tools/check_public.py --commits origin/main..HEAD` pass.
- [ ] No personal data, confidential content, tokens or internal host names in the code, tests, docs or commit messages.
- [ ] My commits are signed off (`git commit -s`, see CONTRIBUTING.md) and use a noreply e-mail address.
