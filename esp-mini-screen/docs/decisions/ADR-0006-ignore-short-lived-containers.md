# ADR-0006: Ignore short-lived containers by image or name
Status: **Accepted 2027-01-02 by the owner** (asked for it in chat and to implement it)
Date: 2027-01-02

## Context
A system that runs a self-hosted CI runner starts job containers many times a day from one
local image. Each removes itself after seconds to minutes. The app learns every container it
sees running (F-6), so each job became an "expected" container that then went missing: a
"container gone" card and a growing list under "Remove containers that are gone for good".
ADR-0005 does not help: the system stays in Beszel, only its containers come and go.

## Decision
- A settings-page list `ignore_containers` of rules. Each rule is a pattern (shell-style `*`
  wildcards, case-sensitive) matched against the container's **image** (Beszel `image`) **and
  name**. Image catches jobs whatever Docker names them; name catches a naming scheme (e.g.
  `myjob-*`). A rule can end in ` on <system>` (Beszel system name, any case) so it applies to
  that system only (owner: "on the runner's system only"); without it, it applies everywhere.
- Matching containers are removed from the snapshot before the expected-container rule: never
  learned, never counted in the Containers tile, never an alert.
- A matching container already in memory (learned before the pattern was set) is forgotten the
  next time it is seen.
- A "Forget all N" button on the gone list clears what was remembered before, since those rows
  carry no image to match.

## Consequences (good and bad)
- Good: no schema change; the image is read on each poll, not stored.
- Good: works for any future job-style workload, not just this runner.
- Bad: a long-running container that matches a pattern is not watched either; keep patterns
  narrow. `*` alone ignores every container.
- Bad: job containers that were learned before the pattern and are already gone must be cleared
  once with "Forget all".

## Alternatives considered
- Only learn containers seen running for N reads: delays watching real new containers and
  still catches longer jobs.
- Ignore a whole system's containers: that system also runs containers worth watching.
- A per-system column on the Systems table: a migration; the ` on <system>` suffix covers it.
- Rule keyed by system id: ids are not shown on the page; names are what the owner sees.
- Store the image in `known_containers` so old rows can be matched: a migration for a one-time
  clean-up that "Forget all" already covers.
