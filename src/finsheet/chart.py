"""The chart of accounts: a plain JSON file, so any business can swap in its own."""
from __future__ import annotations

import json
from dataclasses import dataclass
from importlib import resources


@dataclass(frozen=True)
class Account:
    id: str
    name: str
    group: str  # revenue, cogs, opex, below, profit or kpi
    kind: str   # line, contra, income, total, money or count
    synonyms: tuple = ()

    @property
    def is_money(self):
        return self.kind != "count"

    @property
    def is_cost(self):
        return self.kind != "income" and self.group in {"cogs", "opex", "below"}


class Chart:
    def __init__(self, data: dict):
        self.name = data.get("name", "custom")
        self.accounts = {a["id"]: Account(a["id"], a["name"], a["group"], a["kind"], tuple(a.get("synonyms", ())))
                         for a in data["accounts"]}
        self.sections = data.get("sections", {})

    @classmethod
    def load(cls, path=None):
        if path:
            with open(path, encoding="utf-8") as f:
                return cls(json.load(f))
        return cls(json.loads(resources.files("finsheet").joinpath("data/chart.json").read_text("utf-8")))

    def __getitem__(self, key) -> Account:
        return self.accounts[key]

    def __contains__(self, key):
        return key in self.accounts
