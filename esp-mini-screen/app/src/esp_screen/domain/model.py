"""Domain objects. Pure data: no I/O, no knowledge of Beszel's JSON or the screen's API."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from enum import StrEnum


class SystemState(StrEnum):
    UP = "up"
    DOWN = "down"
    PAUSED = "paused"  # monitored-off on purpose: never a problem (owner, 2026-11-15)
    PENDING = "pending"


@dataclass(frozen=True)
class System:
    id: str
    name: str
    state: SystemState
    cpu_pct: float
    mem_pct: float
    # Pending OS package updates (total, security) from the agent's hourly check (Beszel 0.21+,
    # `info.pu`). None: not reported (Docker agent, inside a container, or an older agent).
    updates: tuple[int, int] | None = None


@dataclass(frozen=True)
class Container:
    system_id: str
    name: str  # key is system_id + name: Docker ids change when a container is recreated
    image: str = field(default="", compare=False)  # e.g. "nginx:latest"; for ignore_containers


@dataclass(frozen=True)
class Snapshot:
    systems: tuple[System, ...]
    containers: tuple[Container, ...]  # running only: stale Beszel records already dropped
    taken_at: datetime


class Level(StrEnum):
    OK = "ok"
    WARN = "warn"
    BAD = "bad"


class RowState(StrEnum):
    UP = "up"
    DOWN = "down"
    PAUSED = "paused"
    PENDING = "pending"
    MISSING = "missing"  # a focus system that Beszel does not report


@dataclass(frozen=True)
class Row:
    label: str
    state: RowState
    cpu_pct: float = 0.0
    mem_pct: float = 0.0
    cpu_level: Level = Level.OK
    mem_level: Level = Level.OK
    updates: Level | None = None  # dot after the name: WARN updates, BAD security; None: none


@dataclass(frozen=True)
class Tile:
    up: int
    total: int
    paused: int = 0

    @property
    def level(self) -> Level:
        return Level.OK if self.up >= self.total else Level.BAD


@dataclass(frozen=True)
class Status:
    rows: tuple[Row, ...]
    containers: Tile
    others: Tile
    down_containers: tuple[str, ...] = field(default=())  # "system/name"
    down_systems: tuple[str, ...] = field(default=())  # labels; focus first, paused never
    updated_at: datetime | None = None
