# Contributing

Thank you for helping. Issues and pull requests are welcome; the README's
*Developing a skill* section describes how the repository is put together.

## Before you open an issue

- **No personal or confidential data.** Do not paste real mail, documents,
  names, e-mail addresses, tokens, host names or screenshots of them into an
  issue, a pull request or a commit. Reduce the problem to a made-up example.
- **Security problems** go through private reporting, never a public issue:
  see [SECURITY.md](SECURITY.md).

## Pull requests

1. Edit the source, never a generated copy: a skill lives in
   `.agents/skills/<skill>/`, shared code in `shared/`. Files under
   `plugins/*/skills/`, `plugin.json` and the marketplaces are generated.
2. Run, and commit what they write:

   ```bash
   python tools/sync_plugins.py
   python tools/check_skills.py
   python tools/check_versions.py      # bump the version of what you changed
   python tools/check_public.py --commits origin/main..HEAD
   ruff check .
   python -m pytest -q
   ```

3. Add or update a test for every behaviour you change. Tests build their
   own files and stand in for Office, GitHub and Microsoft Graph; they must
   not need a real document, mailbox, account or network.
4. Write in English (code, comments, docs, test data), except where another
   language is the point of a test; say so in a comment there.
5. Use a GitHub noreply address for your commits
   (GitHub → Settings → Emails → *Keep my email addresses private*).
   `check_public.py` refuses any other address in commit metadata.

## Developer Certificate of Origin

Contributions are accepted under the [MIT licence](LICENSE) of this
repository. Every commit must be signed off, certifying the
[Developer Certificate of Origin 1.1](https://developercertificate.org/):
that you wrote the change or otherwise have the right to submit it under
that licence.

```bash
git commit -s -m "Describe the change"
```

adds the line `Signed-off-by: Your Name <your-noreply-address>`. Do not copy
code from other projects into a pull request; a dependency with a permissive
licence is the way to reuse someone else's work, and it needs a word in the
pull request.

## Conduct

Everyone taking part follows the [Code of Conduct](CODE_OF_CONDUCT.md).
