# Security policy

## Reporting a vulnerability

Please report security problems **privately**, through GitHub's private
vulnerability reporting: the repository's **Security** tab →
**Report a vulnerability**. Do not open a public issue, pull request or
discussion for a security problem, and do not put exploit details in one.

Include what you need to show the problem: the affected skill or plugin and
its version, the steps, and what happens versus what should. Leave out real
personal data, documents, mail, tokens and internal host names; a made-up
example is enough.

This project is maintained on a best-effort basis, without a service level
(see the README, *Licence, warranty, and what this is not*). We aim to
acknowledge a report within ten working days, agree on a fix and a disclosure
date with the reporter, and credit the reporter in the release notes unless
they prefer otherwise.

## Supported versions

Only the latest commit on `main` and the latest version of each plugin are
supported. Fixes are not backported.

## What is in scope

- A way for content the agent reads (a document, a mail, a web page, an
  issue) to make a skill act without the user asking, beyond what the
  agent itself could do anyway.
- A skill or plugin sending data anywhere its documentation does not say
  it does, or storing a credential where it says it does not.
- Archive extraction, path handling, token handling, the `office.py --warm`
  daemon's local connection, the web reader's address checks.
- Anything that makes a check in `tools/check_public.py` miss a secret.

## What is not a vulnerability

- **The model runs code.** `office-live` hands the agent the live Office
  object model and runs the Python the model writes, as the signed-in user.
  That is the design, described in the README under *What they do and do
  not do*.
- **The guards are guard rails, not a sandbox.** `office-live` refuses to
  send mail, `m365-graph` refuses writes outside an enabled area, and
  `desktop-live` refuses to press Send: these stop a model's *mistakes*.
  Code the model writes can get around them, because it runs with the
  user's own rights. A bypass is worth a normal issue so the guard catches
  the mistake next time, but it is not a security boundary being broken.
- Behaviour of the agent, the model or the host application (Hermes, Claude
  Code, Codex, ChatGPT, Office) itself; report those to their makers.
