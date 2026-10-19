"""Create, load and save the daily JSON state file."""

from __future__ import annotations

import json
from pathlib import Path

from AutoLayouts.v2.config.settings import Settings
from AutoLayouts.v2.models.daily_state import DailyState


class StateManager:
    """Persists incremental progress so the daily flow can be re-run safely."""

    def __init__(self, app_settings: Settings) -> None:
        self._settings = app_settings
        self._state_path = app_settings.daily_state_path

    @property
    def state_path(self) -> Path:
        return self._state_path

    def ensure_today_state(self) -> DailyState:
        self._settings.state_directory.mkdir(parents=True, exist_ok=True)

        if not self._state_path.exists():
            state = DailyState(fecha=self._settings.today_json_date)
            self.save(state)
            print(f"State file created: {self._state_path}")
            return state

        print(f"State file already exists: {self._state_path}")
        return self.load()

    def load(self) -> DailyState:
        with open(self._state_path, encoding="utf-8") as file:
            data = json.load(file)
        return DailyState.from_dict(data)

    def save(self, state: DailyState) -> None:
        with open(self._state_path, "w", encoding="utf-8") as file:
            json.dump(state.to_dict(), file, indent=4, ensure_ascii=False)
        print("State saved.")
