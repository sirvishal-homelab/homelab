# ADR-0005: Forget systems that are deleted from Beszel
Status: **Accepted 2027-01-01 by the owner** (asked for it in chat and to implement it)
Date: 2027-01-01

## Context
New automation registers short-lived systems in Beszel and deletes them again. The app
remembered their containers as "expected" (F-6), so once a system was deleted its containers
counted as gone: a red "container gone" card on the screen and a stale entry under "Remove
containers that are gone for good" that had to be forgotten by hand, every time.

## Decision
After each good Beszel read, the app compares its memory with the systems Beszel reports:
- Containers of systems that are no longer reported are forgotten at once.
- Such systems are removed from the settings page, unless they are a focus system. A deleted
  focus system keeps its row (NOT FOUND) so a mistaken delete stays visible; the owner unticks it.
- If Beszel reports no systems at all, nothing is forgotten: that is more likely a broken hub or
  permissions change than an empty lab.

A deleted system is different from a down one: down systems keep their containers (absence
says nothing), deleted ones have nothing left to watch.

## Consequences (good and bad)
- Good: ephemeral systems come and go without alerts or manual clean-up.
- Good: no schema change; containers are re-learned if a system comes back.
- Bad: display name and "ignore alerts" of a deleted non-focus system are lost. Beszel gives a
  re-registered system a new id anyway, so they would not have applied.
- Bad: if a system is deleted by mistake and re-added, its stopped containers are no longer
  expected until they run again.
- Not covered: a short-lived system that goes **down** before it is deleted still raises a
  "system down" card until it is deleted (tick "ignore alerts" or pause it first).

## Alternatives considered
- Grace period (forget after N reads missing): more state for no gain; Beszel's system list is
  authoritative, and an empty list is already guarded.
- Forget on a settings-page click only: the manual clean-up the owner wants to avoid.
