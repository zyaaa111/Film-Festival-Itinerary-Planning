#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Plan film festival itineraries from an official schedule workbook.

The first version intentionally stays local-first:
- read the official Excel schedule
- read a wishlist CSV/XLSX
- optionally use a manual/API-backed travel matrix
- output an auditable HTML + XLSX report
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import difflib
import html
import json
import math
import os
import re
import sys
import time
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from itertools import combinations
from pathlib import Path
from typing import Any, Callable, Iterable

import openpyxl


PRIORITY_SCORES = {
    "must": 100,
    "want": 50,
    "optional": 20,
}

PRIORITY_ALIASES = {
    "must": "must",
    "required": "must",
    "必看": "must",
    "高": "must",
    "high": "must",
    "want": "want",
    "normal": "want",
    "想看": "want",
    "中": "want",
    "medium": "want",
    "optional": "optional",
    "fallback": "optional",
    "可妥协": "optional",
    "可放弃": "optional",
    "低": "optional",
    "low": "optional",
}

TRUE_VALUES = {"1", "true", "yes", "y", "是", "允许", "可以", "可", "是的"}
FALSE_VALUES = {"0", "false", "no", "n", "否", "不", "不允许", "不可"}

REQUIRED_HEADERS = [
    "中文片名",
    "英文片名",
    "时长",
    "日期",
    "放映时间",
    "影院",
    "影厅",
    "影院地址",
]

MEAL_WINDOWS = [
    ("午饭", dt.time(11, 30), dt.time(13, 30)),
    ("晚饭", dt.time(17, 30), dt.time(19, 30)),
]


def normalize_title(value: Any) -> str:
    text = "" if value is None else str(value)
    text = text.strip().lower()
    text = re.sub(r"\s+", "", text)
    text = re.sub(r"[·・,，。:：;；!！?？'\"“”‘’\-—_（）()【】\[\]<>《》]", "", text)
    return text


def parse_bool(value: Any, default: bool = False) -> bool:
    if value is None:
        return default
    text = str(value).strip().lower()
    if text == "":
        return default
    if text in TRUE_VALUES:
        return True
    if text in FALSE_VALUES:
        return False
    return default


def parse_priority(value: Any) -> str:
    text = "want" if value is None else str(value).strip().lower()
    return PRIORITY_ALIASES.get(text, "want")


def parse_time(value: Any) -> dt.time:
    if isinstance(value, dt.datetime):
        return value.time().replace(second=0, microsecond=0)
    if isinstance(value, dt.time):
        return value.replace(second=0, microsecond=0)
    text = str(value).strip()
    match = re.fullmatch(r"(\d{1,2}):(\d{2})", text)
    if not match:
        raise ValueError(f"Unsupported time value: {value!r}")
    return dt.time(int(match.group(1)), int(match.group(2)))


def parse_festival_date(value: Any, year: int) -> dt.date:
    if isinstance(value, dt.datetime):
        return value.date().replace(year=year)
    if isinstance(value, dt.date):
        return value.replace(year=year)
    text = str(value).strip()
    match = re.fullmatch(r"(\d{1,2})月(\d{1,2})日", text)
    if not match:
        raise ValueError(f"Unsupported date value: {value!r}")
    return dt.date(year, int(match.group(1)), int(match.group(2)))


def parse_duration_minutes(value: Any) -> int | None:
    if value is None:
        return None
    if isinstance(value, (int, float)) and value > 0:
        return int(value)
    text = str(value).strip()
    match = re.fullmatch(r"(\d+)分钟", text)
    if match:
        return int(match.group(1))
    return None


def format_minutes(minutes: int | float | None) -> str:
    if minutes is None:
        return ""
    minutes_int = int(round(minutes))
    hours, mins = divmod(minutes_int, 60)
    if hours:
        return f"{hours}小时{mins}分钟"
    return f"{mins}分钟"


def format_dt(value: dt.datetime) -> str:
    return value.strftime("%m-%d %H:%M")


def parse_hhmm(value: str) -> dt.time:
    match = re.fullmatch(r"(\d{1,2}):(\d{2})", value.strip())
    if not match:
        raise argparse.ArgumentTypeError(f"Expected HH:MM, got {value!r}")
    return dt.time(int(match.group(1)), int(match.group(2)))


def parse_optional_hhmm(value: str | None) -> dt.time | None:
    if value is None or str(value).strip() == "":
        return None
    return parse_hhmm(str(value))


def parse_env_bool(value: Any, default: bool = False) -> bool:
    if value is None:
        return default
    return parse_bool(value, default)


def parse_blocked_window(value: str) -> tuple[dt.datetime, dt.datetime]:
    try:
        start_text, end_text = value.split("/", 1)
        start = dt.datetime.fromisoformat(start_text)
        end = dt.datetime.fromisoformat(end_text)
    except Exception as exc:  # pragma: no cover - argparse path
        raise argparse.ArgumentTypeError(
            "Blocked windows must look like 2025-06-14T12:00/2025-06-14T14:00"
        ) from exc
    if end <= start:
        raise argparse.ArgumentTypeError("Blocked window end must be after start")
    return start, end


def overlaps(a_start: dt.datetime, a_end: dt.datetime, b_start: dt.datetime, b_end: dt.datetime) -> bool:
    return a_start < b_end and b_start < a_end


@dataclass(frozen=True)
class Settings:
    festival_year: int
    work_end_time: dt.time | None = None
    half_day_split: dt.time = dt.time(13, 0)
    am_leave_end: dt.time | None = None
    pm_leave_start: dt.time | None = None
    company_address: str = ""
    company_label: str = "公司"
    same_cinema_transfer_minutes: int = 10
    travel_buffer_minutes: int = 15
    meal_minutes: int = 45
    simple_meal_minutes: int = 15
    meet_greet_extra_minutes: int = 20
    long_duration_minutes: int = 240
    late_start_time: dt.time = dt.time(23, 0)
    fallback_transit_minutes: int = 45
    fallback_taxi_minutes: int = 30
    fallback_company_commute_minutes: int = 45
    max_bike_km: float = 4.0
    max_walk_km: float = 1.5
    route_prefetch_mode: str = "smart"
    route_time_bucket_minutes: int = 15
    blocked_windows: tuple[tuple[dt.datetime, dt.datetime], ...] = ()


@dataclass(frozen=True)
class FilmSession:
    row_number: int
    unit: str
    title_cn: str
    title_en: str
    director: str
    country: str
    duration_minutes: int | None
    date_label: str
    start: dt.datetime
    end: dt.datetime | None
    cinema: str
    hall: str
    address: str
    meet_greet: bool

    @property
    def valid_for_planning(self) -> bool:
        return self.duration_minutes is not None and self.end is not None

    @property
    def is_late_start(self) -> bool:
        return self.start.time() >= dt.time(23, 0)

    @property
    def is_overnight(self) -> bool:
        return self.end is not None and self.end.date() > self.start.date()

    @property
    def is_long(self) -> bool:
        return self.duration_minutes is not None and self.duration_minutes >= 240

    @property
    def cinema_key(self) -> tuple[str, str]:
        return self.cinema.strip(), self.address.strip()


@dataclass(frozen=True)
class WishlistItem:
    title: str
    priority: str = "want"
    allow_late: bool = False
    allow_overnight: bool = False
    notes: str = ""

    @property
    def normalized_title(self) -> str:
        return normalize_title(self.title)

    @property
    def score(self) -> int:
        return PRIORITY_SCORES[self.priority]


@dataclass(frozen=True)
class CandidateSession:
    session: FilmSession
    item_index: int
    item: WishlistItem

    @property
    def score(self) -> int:
        return self.item.score


@dataclass(frozen=True)
class RouteStep:
    mode: str
    instruction: str = ""
    line_name: str = ""
    from_stop: str = ""
    to_stop: str = ""
    minutes: int = 0
    distance_km: float | None = None


@dataclass(frozen=True)
class TravelMetric:
    mode: str
    minutes: int
    distance_km: float | None = None
    source: str = "unknown"
    steps: tuple[RouteStep, ...] = ()
    detail: str = ""
    transfers: int = 0
    walking_distance_km: float | None = None
    source_warning: str = ""


@dataclass(frozen=True)
class TravelDecision:
    feasible: bool
    mode: str = ""
    minutes: int = 0
    distance_km: float | None = None
    source: str = ""
    required_minutes: int = 0
    gap_minutes: int = 0
    note: str = ""
    meal_note: str = ""
    meal_penalty: int = 0
    steps: tuple[RouteStep, ...] = ()
    detail: str = ""
    source_warning: str = ""


@dataclass(frozen=True)
class LeavePlan:
    name: str
    half_units: frozenset[tuple[dt.date, str]] = field(default_factory=frozenset)
    include_weekday_evenings: bool = True
    weekend_only: bool = False

    @property
    def cost_days(self) -> float:
        return len(self.half_units) * 0.5

    def has(self, day: dt.date, half: str) -> bool:
        return (day, half) in self.half_units

    def label(self) -> str:
        if self.weekend_only:
            return "仅周末"
        if not self.half_units:
            return "不请假"
        grouped: dict[dt.date, set[str]] = {}
        for day, half in sorted(self.half_units):
            grouped.setdefault(day, set()).add(half)
        parts = []
        for day, halves in grouped.items():
            if halves == {"AM", "PM"}:
                half_label = "全天"
            elif halves == {"AM"}:
                half_label = "上午半天"
            else:
                half_label = "下午半天"
            parts.append(f"{day.isoformat()} {half_label}")
        return "；".join(parts)


@dataclass(frozen=True)
class ScheduleState:
    selected_indices: tuple[int, ...] = ()
    covered_mask: int = 0
    priority_score: int = 0
    travel_minutes: int = 0
    cinema_changes: int = 0
    backup_transitions: int = 0
    meal_warnings: int = 0
    late_or_overnight_count: int = 0

    def covered_count(self) -> int:
        return self.covered_mask.bit_count()


@dataclass
class ScheduleResult:
    name: str
    leave_plan: LeavePlan
    selected: list[CandidateSession]
    transitions: list[TravelDecision | None]
    covered_indices: set[int]
    missed_indices: set[int]
    priority_score: int
    travel_minutes: int
    cinema_changes: int
    backup_transitions: int
    meal_warnings: int
    late_or_overnight_count: int
    candidate_count: int

    @property
    def covered_count(self) -> int:
        return len(self.covered_indices)


@dataclass
class WorkbookStats:
    total_sessions: int
    valid_sessions: int
    invalid_sessions: int
    unique_films: int
    unique_cinemas: int
    date_range: str
    warnings: list[str]


@dataclass
class RouteFetchStats:
    route_groups: int = 0
    new_requests: int = 0
    cache_hits: int = 0
    skipped_requests: int = 0
    manual_preserved: int = 0


@dataclass(frozen=True)
class RouteRequest:
    from_cinema: str
    to_cinema: str
    depart_at: dt.datetime
    target_at: dt.datetime
    kind: str
    priority: int


@dataclass(frozen=True)
class UnverifiedRoute:
    context: str
    from_cinema: str
    to_cinema: str
    depart_at: dt.datetime
    target_at: dt.datetime
    mode: str
    minutes: int
    spare_minutes: int


class TravelMatrix:
    def __init__(self, settings: Settings) -> None:
        self.settings = settings
        self.metrics: dict[tuple[str, str, str, str], TravelMetric] = {}

    def _depart_key(self, depart_at: dt.datetime | None) -> str:
        if depart_at is None:
            return ""
        return bucket_datetime(depart_at, self.settings.route_time_bucket_minutes).strftime("%Y-%m-%dT%H:%M")

    def _key(self, from_cinema: str, to_cinema: str, mode: str, depart_at: dt.datetime | None = None) -> tuple[str, str, str, str]:
        return from_cinema.strip(), to_cinema.strip(), mode.strip().lower(), self._depart_key(depart_at)

    def add(
        self,
        from_cinema: str,
        to_cinema: str,
        metric: TravelMetric,
        bidirectional: bool = False,
        depart_at: dt.datetime | None = None,
    ) -> None:
        self.metrics[self._key(from_cinema, to_cinema, metric.mode, depart_at)] = metric
        if bidirectional:
            reverse = TravelMetric(
                metric.mode,
                metric.minutes,
                metric.distance_km,
                metric.source + "-reverse",
                metric.steps,
                metric.detail,
                metric.transfers,
                metric.walking_distance_km,
                metric.source_warning,
            )
            self.metrics[self._key(to_cinema, from_cinema, metric.mode, depart_at)] = reverse

    def get(self, from_cinema: str, to_cinema: str, depart_at: dt.datetime | None = None) -> dict[str, TravelMetric]:
        if from_cinema.strip() == to_cinema.strip():
            return {"same": TravelMetric("same", 0, 0.0, "same-cinema", detail="同影院")}
        found = self.get_existing(from_cinema, to_cinema, depart_at)
        if found:
            return found
        return {
            "transit": TravelMetric(
                "transit",
                self.settings.fallback_transit_minutes,
                None,
                "fallback-estimate",
                detail="未核实路线，缺少真实公交/地铁线路明细，仅使用默认估算。",
                source_warning="未核实路线，需人工确认",
            ),
            "taxi": TravelMetric(
                "taxi",
                self.settings.fallback_taxi_minutes,
                None,
                "fallback-estimate",
                detail="未核实路线，缺少真实打车路线明细，仅使用默认估算。",
                source_warning="未核实路线，需人工确认",
            ),
        }

    def get_existing(self, from_cinema: str, to_cinema: str, depart_at: dt.datetime | None = None) -> dict[str, TravelMetric]:
        found: dict[str, TravelMetric] = {}
        for mode in ("transit", "walking", "bike", "taxi"):
            metric = self.metrics.get(self._key(from_cinema, to_cinema, mode, depart_at))
            if not metric:
                metric = self.metrics.get(self._key(from_cinema, to_cinema, mode))
            if metric:
                found[mode] = metric
        return found


def bucket_datetime(value: dt.datetime, bucket_minutes: int) -> dt.datetime:
    if bucket_minutes <= 1:
        return value.replace(second=0, microsecond=0)
    minute = (value.minute // bucket_minutes) * bucket_minutes
    return value.replace(minute=minute, second=0, microsecond=0)


class AmapClient:
    def __init__(self, api_key: str, cache_path: Path) -> None:
        self.api_key = api_key
        self.cache_path = cache_path
        self.cache = self._load_cache()

    def _load_cache(self) -> dict[str, Any]:
        if self.cache_path.exists():
            try:
                return json.loads(self.cache_path.read_text(encoding="utf-8"))
            except Exception:
                return {}
        return {}

    def save(self) -> None:
        self.cache_path.parent.mkdir(parents=True, exist_ok=True)
        self.cache_path.write_text(json.dumps(self.cache, ensure_ascii=False, indent=2), encoding="utf-8")

    def _get_json(self, url: str, params: dict[str, Any]) -> dict[str, Any]:
        query = urllib.parse.urlencode(params)
        request = urllib.request.Request(url + "?" + query, headers={"User-Agent": "film-festival-planner/1.0"})
        with urllib.request.urlopen(request, timeout=20) as response:
            data = response.read().decode("utf-8")
        return json.loads(data)

    @staticmethod
    def route_cache_key(
        origin: tuple[float, float],
        destination: tuple[float, float],
        mode: str,
        depart_at: dt.datetime | None = None,
    ) -> str:
        origin_text = f"{origin[0]:.6f},{origin[1]:.6f}"
        destination_text = f"{destination[0]:.6f},{destination[1]:.6f}"
        nightflag = "1" if depart_at and depart_at.time() >= dt.time(21, 30) else "0"
        depart_key = depart_at.strftime("%Y-%m-%dT%H:%M") if depart_at else ""
        return f"route:{mode}:strategy0:night{nightflag}:{depart_key}:{origin_text}:{destination_text}"

    def has_route_cache(
        self,
        origin: tuple[float, float],
        destination: tuple[float, float],
        mode: str,
        depart_at: dt.datetime | None = None,
    ) -> bool:
        return self.route_cache_key(origin, destination, mode, depart_at) in self.cache

    def geocode(self, cinema: str, address: str, city: str = "上海") -> tuple[float, float] | None:
        cache_key = f"geocode:{city}:{cinema}:{address}"
        if cache_key in self.cache:
            cached = self.cache[cache_key]
            return tuple(cached) if cached else None
        params = {
            "key": self.api_key,
            "address": f"{city}{address}",
            "city": city,
            "output": "JSON",
        }
        data = self._get_json("https://restapi.amap.com/v3/geocode/geo", params)
        result = None
        if data.get("status") == "1" and data.get("geocodes"):
            location = data["geocodes"][0].get("location")
            if location:
                lon, lat = location.split(",", 1)
                result = (float(lon), float(lat))
        self.cache[cache_key] = list(result) if result else None
        self.save()
        return result

    def route_minutes(
        self,
        origin: tuple[float, float],
        destination: tuple[float, float],
        mode: str,
        city: str = "上海",
        depart_at: dt.datetime | None = None,
    ) -> TravelMetric | None:
        origin_text = f"{origin[0]:.6f},{origin[1]:.6f}"
        destination_text = f"{destination[0]:.6f},{destination[1]:.6f}"
        nightflag = "1" if depart_at and depart_at.time() >= dt.time(21, 30) else "0"
        depart_key = depart_at.strftime("%Y-%m-%dT%H:%M") if depart_at else ""
        cache_key = self.route_cache_key(origin, destination, mode, depart_at)
        if cache_key in self.cache:
            cached = self.cache[cache_key]
            if not cached:
                return None
            return metric_from_cache(mode, cached)

        if mode == "transit":
            url = "https://restapi.amap.com/v3/direction/transit/integrated"
            params = {
                "key": self.api_key,
                "origin": origin_text,
                "destination": destination_text,
                "city": city,
                "cityd": city,
                "output": "JSON",
                "extensions": "all",
                "strategy": 0,
                "nightflag": nightflag,
            }
            if depart_at:
                params["date"] = depart_at.strftime("%Y-%m-%d")
                params["time"] = depart_at.strftime("%H:%M")
        elif mode == "taxi":
            url = "https://restapi.amap.com/v3/direction/driving"
            params = {
                "key": self.api_key,
                "origin": origin_text,
                "destination": destination_text,
                "output": "JSON",
                "strategy": 10,
            }
        elif mode == "walking":
            url = "https://restapi.amap.com/v3/direction/walking"
            params = {
                "key": self.api_key,
                "origin": origin_text,
                "destination": destination_text,
                "output": "JSON",
            }
        elif mode == "bike":
            url = "https://restapi.amap.com/v4/direction/bicycling"
            params = {
                "key": self.api_key,
                "origin": origin_text,
                "destination": destination_text,
                "output": "JSON",
            }
        else:
            return None

        try:
            data = self._get_json(url, params)
        except Exception:
            self.cache[cache_key] = None
            self.save()
            return None

        metric = self._parse_route_response(mode, data)
        self.cache[cache_key] = metric_to_cache(metric) if metric else None
        self.save()
        time.sleep(0.1)
        return metric

    @staticmethod
    def _parse_route_response(mode: str, data: dict[str, Any]) -> TravelMetric | None:
        if data.get("status") not in ("1", 1):
            return None
        route = data.get("route") or data.get("data") or {}
        if mode == "transit":
            transits = route.get("transits") or []
            candidates = [
                item for item in transits if parse_seconds(item.get("duration")) is not None
            ]
            if not candidates:
                return None
            best = min(candidates, key=lambda item: parse_seconds(item.get("duration")) or 10**9)
            duration = parse_seconds(best.get("duration"))
            distance_m = parse_meters(route.get("distance"))
            walking_m = parse_meters(best.get("walking_distance"))
            steps = parse_transit_steps(best)
            transfers = max(0, sum(1 for step in steps if step.mode in {"bus", "subway", "railway"}) - 1)
            return TravelMetric(
                mode,
                max(1, round((duration or 0) / 60)),
                distance_m / 1000 if distance_m else None,
                "amap",
                tuple(steps),
                build_route_detail(steps),
                transfers,
                walking_m / 1000 if walking_m else None,
            )
        if mode in {"taxi", "walking"}:
            paths = route.get("paths") or []
            if paths:
                first = paths[0]
                duration = parse_seconds(first.get("duration"))
                distance_m = parse_meters(first.get("distance"))
                steps = parse_path_steps(first, mode)
                if duration is not None:
                    return TravelMetric(
                        mode,
                        max(1, round(duration / 60)),
                        distance_m / 1000 if distance_m else None,
                        "amap",
                        tuple(steps),
                        build_route_detail(steps),
                    )
        elif mode == "bike":
            paths = route.get("paths") or []
            if paths:
                first = paths[0]
                duration = parse_seconds(first.get("duration"))
                distance_m = parse_meters(first.get("distance"))
                steps = parse_path_steps(first, mode)
                if duration is not None:
                    return TravelMetric(
                        mode,
                        max(1, round(duration / 60)),
                        distance_m / 1000 if distance_m else None,
                        "amap",
                        tuple(steps),
                        build_route_detail(steps),
                    )
        return None


def parse_seconds(value: Any) -> int | None:
    if value is None or str(value).strip() == "":
        return None
    text = str(value).strip()
    if text.replace(".", "", 1).isdigit():
        return int(float(text))
    return None


def parse_meters(value: Any) -> float | None:
    if value is None or str(value).strip() == "":
        return None
    text = str(value).strip()
    if text.replace(".", "", 1).isdigit():
        return float(text)
    return None


def seconds_to_minutes(value: Any) -> int:
    seconds = parse_seconds(value)
    if seconds is None:
        return 0
    return max(1, round(seconds / 60))


def meters_to_km(value: Any) -> float | None:
    meters = parse_meters(value)
    return meters / 1000 if meters is not None else None


def parse_transit_steps(transit: dict[str, Any]) -> list[RouteStep]:
    steps: list[RouteStep] = []
    for segment in transit.get("segments") or []:
        walking = segment.get("walking") or {}
        walk_minutes = seconds_to_minutes(walking.get("duration"))
        walk_distance = meters_to_km(walking.get("distance"))
        if walk_minutes or walk_distance:
            instruction = first_step_instruction(walking.get("steps")) or "步行换乘"
            steps.append(RouteStep("walking", instruction=instruction, minutes=walk_minutes, distance_km=walk_distance))

        bus = segment.get("bus") or {}
        for busline in bus.get("buslines") or []:
            line_name = str(busline.get("name") or "").strip()
            line_type = str(busline.get("type") or "").strip()
            step_mode = "subway" if "地铁" in line_type or "地铁" in line_name else "bus"
            from_stop = stop_name(busline.get("departure_stop"))
            to_stop = stop_name(busline.get("arrival_stop"))
            steps.append(
                RouteStep(
                    step_mode,
                    line_name=line_name,
                    from_stop=from_stop,
                    to_stop=to_stop,
                    minutes=seconds_to_minutes(busline.get("duration")),
                    distance_km=meters_to_km(busline.get("distance")),
                )
            )

        railway = segment.get("railway") or {}
        if railway:
            steps.append(
                RouteStep(
                    "railway",
                    line_name=str(railway.get("name") or railway.get("trip") or "铁路").strip(),
                    from_stop=stop_name(railway.get("departure_stop")),
                    to_stop=stop_name(railway.get("arrival_stop")),
                    minutes=seconds_to_minutes(railway.get("time")),
                    distance_km=meters_to_km(railway.get("distance")),
                )
            )
    return steps


def parse_path_steps(path: dict[str, Any], mode: str) -> list[RouteStep]:
    steps: list[RouteStep] = []
    for step in path.get("steps") or []:
        instruction = str(step.get("instruction") or "").strip()
        if not instruction:
            road = str(step.get("road") or "").strip()
            action = str(step.get("action") or "").strip()
            instruction = " ".join(part for part in (road, action) if part)
        if instruction:
            steps.append(
                RouteStep(
                    mode,
                    instruction=instruction,
                    minutes=seconds_to_minutes(step.get("duration")),
                    distance_km=meters_to_km(step.get("distance")),
                )
            )
    return steps[:8]


def first_step_instruction(steps: Any) -> str:
    if not isinstance(steps, list):
        return ""
    for step in steps:
        instruction = str((step or {}).get("instruction") or "").strip()
        if instruction:
            return instruction
    return ""


def stop_name(value: Any) -> str:
    if isinstance(value, dict):
        return str(value.get("name") or "").strip()
    return ""


def build_route_detail(steps: Iterable[RouteStep]) -> str:
    parts = [format_route_step(step) for step in steps if format_route_step(step)]
    return " → ".join(parts)


def format_route_step(step: RouteStep) -> str:
    time_part = format_minutes(step.minutes) if step.minutes else ""
    distance_part = f"{step.distance_km:.1f}km" if step.distance_km is not None else ""
    suffix = "，".join(part for part in (time_part, distance_part) if part)
    if step.mode in {"bus", "subway", "railway"}:
        stop_part = f"{step.from_stop}→{step.to_stop}" if step.from_stop or step.to_stop else ""
        base = " ".join(part for part in (step.line_name, stop_part) if part)
    else:
        base = f"{mode_label(step.mode)} {step.instruction}".strip()
    return f"{base}（{suffix}）" if suffix else base


def metric_to_cache(metric: TravelMetric) -> dict[str, Any]:
    return {
        "minutes": metric.minutes,
        "distance_km": metric.distance_km,
        "source": metric.source,
        "detail": metric.detail,
        "transfers": metric.transfers,
        "walking_distance_km": metric.walking_distance_km,
        "source_warning": metric.source_warning,
        "steps": [step.__dict__ for step in metric.steps],
    }


def metric_from_cache(mode: str, cached: dict[str, Any]) -> TravelMetric:
    steps = tuple(RouteStep(**step) for step in cached.get("steps", []))
    return TravelMetric(
        mode,
        cached["minutes"],
        cached.get("distance_km"),
        "amap-cache",
        steps,
        cached.get("detail", ""),
        int(cached.get("transfers") or 0),
        cached.get("walking_distance_km"),
        cached.get("source_warning", ""),
    )


def load_schedule(path: Path, settings: Settings) -> tuple[list[FilmSession], WorkbookStats]:
    workbook = openpyxl.load_workbook(path, read_only=False, data_only=True)
    sheet = workbook["Export"] if "Export" in workbook.sheetnames else workbook.worksheets[0]
    headers = [sheet.cell(2, column).value for column in range(1, sheet.max_column + 1)]
    missing_headers = [header for header in REQUIRED_HEADERS if header not in headers]
    if missing_headers:
        raise ValueError(f"Schedule workbook is missing required headers: {missing_headers}")

    index = {header: headers.index(header) + 1 for header in headers if header}
    sessions: list[FilmSession] = []
    warnings: list[str] = []
    raw_cinema_keys: set[tuple[str, str]] = set()
    for row_number in range(3, sheet.max_row + 1):
        if not any(sheet.cell(row_number, column).value for column in range(1, sheet.max_column + 1)):
            continue
        try:
            date_label = str(sheet.cell(row_number, index["日期"]).value).strip()
            show_date = parse_festival_date(date_label, settings.festival_year)
            show_time = parse_time(sheet.cell(row_number, index["放映时间"]).value)
            start = dt.datetime.combine(show_date, show_time)
            duration = parse_duration_minutes(sheet.cell(row_number, index["时长"]).value)
            meet_greet = bool(str(optional_cell(sheet, row_number, index, "见面会") or "").strip())
            raw_cinema = str(sheet.cell(row_number, index["影院"]).value or "")
            raw_address = str(sheet.cell(row_number, index["影院地址"]).value or "")
            raw_cinema_keys.add((raw_cinema, raw_address))
            end = None
            if duration is not None:
                extra = settings.meet_greet_extra_minutes if meet_greet else 0
                end = start + dt.timedelta(minutes=duration + extra)
            session = FilmSession(
                row_number=row_number,
                unit=str(optional_cell(sheet, row_number, index, "单元") or "").strip(),
                title_cn=str(sheet.cell(row_number, index["中文片名"]).value or "").strip(),
                title_en=str(sheet.cell(row_number, index["英文片名"]).value or "").strip(),
                director=str(optional_cell(sheet, row_number, index, "导演") or "").strip(),
                country=str(optional_cell(sheet, row_number, index, "制片国/地区") or "").strip(),
                duration_minutes=duration,
                date_label=date_label,
                start=start,
                end=end,
                cinema=raw_cinema.strip(),
                hall=str(sheet.cell(row_number, index["影厅"]).value or "").strip(),
                address=raw_address.strip(),
                meet_greet=meet_greet,
            )
            sessions.append(session)
            if duration is None:
                warnings.append(f"第 {row_number} 行 {session.title_cn} 时长不可用，已排除精确排程。")
        except Exception as exc:
            warnings.append(f"第 {row_number} 行解析失败：{exc}")

    valid_sessions = [session for session in sessions if session.valid_for_planning]
    dates = sorted({session.start.date() for session in sessions})
    date_range = f"{dates[0].isoformat()} 至 {dates[-1].isoformat()}" if dates else ""
    stats = WorkbookStats(
        total_sessions=len(sessions),
        valid_sessions=len(valid_sessions),
        invalid_sessions=len(sessions) - len(valid_sessions),
        unique_films=len({session.title_cn for session in sessions}),
        unique_cinemas=len(raw_cinema_keys),
        date_range=date_range,
        warnings=warnings,
    )
    return sessions, stats


def optional_cell(sheet: Any, row_number: int, index: dict[str, int], header: str) -> Any:
    column = index.get(header)
    if not column:
        return None
    return sheet.cell(row_number, column).value


def load_wishlist(path: Path) -> list[WishlistItem]:
    rows = load_table_rows(path)
    items: list[WishlistItem] = []
    for row in rows:
        title = first_present(row, ["title", "中文片名", "片名", "film", "电影"])
        if not title:
            continue
        items.append(
            WishlistItem(
                title=str(title).strip(),
                priority=parse_priority(first_present(row, ["priority", "优先级", "重要性"])),
                allow_late=parse_bool(first_present(row, ["allow_late", "允许午夜场", "午夜场"]), False),
                allow_overnight=parse_bool(first_present(row, ["allow_overnight", "允许通宵", "允许通宵场", "通宵场"]), False),
                notes=str(first_present(row, ["notes", "备注"]) or "").strip(),
            )
        )
    if not items:
        raise ValueError(f"Wishlist is empty or lacks a title column: {path}")
    return items


def load_table_rows(path: Path) -> list[dict[str, Any]]:
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        workbook = openpyxl.load_workbook(path, read_only=False, data_only=True)
        sheet = workbook.worksheets[0]
        headers = [str(cell.value or "").strip() for cell in sheet[1]]
        rows = []
        for values in sheet.iter_rows(min_row=2, values_only=True):
            if not any(value not in (None, "") for value in values):
                continue
            rows.append({headers[index]: values[index] for index in range(len(headers)) if headers[index]})
        return rows
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        return list(csv.DictReader(handle))


def first_present(row: dict[str, Any], names: list[str]) -> Any:
    lower_map = {str(key).strip().lower(): key for key in row}
    for name in names:
        key = lower_map.get(name.lower())
        if key is not None:
            return row.get(key)
    return None


def build_candidates(
    sessions: list[FilmSession],
    wishlist: list[WishlistItem],
) -> tuple[list[CandidateSession], list[str], dict[int, list[FilmSession]]]:
    by_title: dict[str, list[FilmSession]] = {}
    all_titles: dict[str, str] = {}
    for session in sessions:
        for title in (session.title_cn, session.title_en):
            normalized = normalize_title(title)
            if normalized:
                by_title.setdefault(normalized, []).append(session)
                all_titles[normalized] = session.title_cn

    warnings: list[str] = []
    matched_by_item: dict[int, list[FilmSession]] = {}
    candidates: list[CandidateSession] = []
    for item_index, item in enumerate(wishlist):
        matched = by_title.get(item.normalized_title, [])
        if not matched:
            suggestions = difflib.get_close_matches(item.normalized_title, list(all_titles), n=3, cutoff=0.72)
            suggestion_text = "；候选：" + "、".join(all_titles[s] for s in suggestions) if suggestions else ""
            warnings.append(f"心愿片单《{item.title}》未匹配到排片{suggestion_text}")
            matched_by_item[item_index] = []
            continue

        valid = [session for session in matched if session.valid_for_planning]
        if not valid:
            warnings.append(f"心愿片单《{item.title}》只匹配到无有效时长的场次，无法排程。")
            matched_by_item[item_index] = []
            continue

        has_non_late = any(not session.is_late_start and not session.is_overnight for session in valid)
        usable: list[FilmSession] = []
        for session in valid:
            late_blocked = session.is_late_start and not item.allow_late and has_non_late
            overnight_blocked = session.is_overnight and not item.allow_overnight and has_non_late
            if late_blocked or overnight_blocked:
                continue
            usable.append(session)

        if not usable:
            usable = valid
            warnings.append(f"《{item.title}》只有午夜/通宵或受限场次，已作为风险备选纳入。")
        matched_by_item[item_index] = usable
        for session in usable:
            candidates.append(CandidateSession(session=session, item_index=item_index, item=item))
    return candidates, warnings, matched_by_item


def load_manual_travel_matrix(path: Path | None, settings: Settings) -> TravelMatrix:
    matrix = TravelMatrix(settings)
    if path is None:
        return matrix
    for row in load_table_rows(path):
        from_cinema = str(first_present(row, ["from", "from_cinema", "出发影院"]) or "").strip()
        to_cinema = str(first_present(row, ["to", "to_cinema", "到达影院"]) or "").strip()
        if not from_cinema or not to_cinema:
            continue
        distance = parse_optional_float(first_present(row, ["distance_km", "距离公里", "距离km"]))
        bidirectional = parse_bool(first_present(row, ["bidirectional", "双向", "是否双向"]), True)
        detail = str(first_present(row, ["detail", "route_detail", "路线明细", "线路明细"]) or "").strip()
        mode = first_present(row, ["mode", "方式", "交通方式"])
        minutes = parse_optional_int(first_present(row, ["minutes", "分钟", "耗时分钟"]))
        if mode and minutes is not None:
            mode_name = str(mode).strip().lower()
            matrix.add(
                from_cinema,
                to_cinema,
                manual_metric(mode_name, minutes, distance, detail),
                bidirectional=bidirectional,
            )
            continue
        for mode_name, column_names in {
            "transit": ["transit_minutes", "public_minutes", "公交分钟", "公共交通分钟"],
            "taxi": ["taxi_minutes", "drive_minutes", "打车分钟", "驾车分钟"],
            "bike": ["bike_minutes", "骑行分钟"],
            "walking": ["walking_minutes", "walk_minutes", "步行分钟"],
        }.items():
            value = parse_optional_int(first_present(row, column_names))
            if value is not None:
                matrix.add(
                    from_cinema,
                    to_cinema,
                    manual_metric(mode_name, value, distance, detail),
                    bidirectional=bidirectional,
                )
    return matrix


def manual_metric(mode: str, minutes: int, distance_km: float | None, detail: str) -> TravelMetric:
    steps = (RouteStep(mode, instruction=detail, minutes=minutes, distance_km=distance_km),) if detail else ()
    warning = "" if detail else "手工交通表未填写路线明细"
    return TravelMetric(mode, minutes, distance_km, "manual", steps, detail, source_warning=warning)


def parse_optional_int(value: Any) -> int | None:
    if value is None or str(value).strip() == "":
        return None
    return int(float(str(value).strip()))


def parse_optional_float(value: Any) -> float | None:
    if value is None or str(value).strip() == "":
        return None
    return float(str(value).strip())


def distance_km(origin: tuple[float, float], destination: tuple[float, float]) -> float:
    lon1, lat1 = origin
    lon2, lat2 = destination
    radius_km = 6371.0
    lat1_r = math.radians(lat1)
    lat2_r = math.radians(lat2)
    delta_lat = math.radians(lat2 - lat1)
    delta_lon = math.radians(lon2 - lon1)
    a = math.sin(delta_lat / 2) ** 2 + math.cos(lat1_r) * math.cos(lat2_r) * math.sin(delta_lon / 2) ** 2
    return radius_km * 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))


def build_route_requests(candidates: list[CandidateSession], settings: Settings) -> list[RouteRequest]:
    requests: dict[tuple[str, str, str], RouteRequest] = {}

    def add_request(
        from_cinema: str,
        to_cinema: str,
        depart_at: dt.datetime,
        target_at: dt.datetime,
        kind: str,
        priority: int,
    ) -> None:
        bucketed = bucket_datetime(depart_at, settings.route_time_bucket_minutes)
        key = from_cinema, to_cinema, bucketed.strftime("%Y-%m-%dT%H:%M")
        request = RouteRequest(from_cinema, to_cinema, bucketed, target_at, kind, priority)
        existing = requests.get(key)
        if existing is None or (request.priority, request.target_at) < (existing.priority, existing.target_at):
            requests[key] = request

    sorted_candidates = sorted(candidates, key=lambda candidate: candidate.session.start)
    for earlier in sorted_candidates:
        for later in sorted_candidates:
            previous = earlier.session
            current = later.session
            if previous.cinema == current.cinema:
                continue
            if previous.end is None or previous.start >= current.start:
                continue
            if previous.start.date() != current.start.date():
                continue
            gap = int((current.start - previous.end).total_seconds() // 60)
            add_request(previous.cinema, current.cinema, previous.end, current.start, "cinema-to-cinema", route_priority(gap, settings))

    if settings.company_address:
        for candidate in sorted_candidates:
            session = candidate.session
            if session.start.weekday() >= 5 or session.end is None:
                continue
            if settings.work_end_time and session.start.time() >= settings.work_end_time:
                add_request(
                    settings.company_label,
                    session.cinema,
                    dt.datetime.combine(session.start.date(), settings.work_end_time),
                    session.start,
                    "work-evening",
                    0,
                )
            if settings.pm_leave_start and session.start.time() >= settings.pm_leave_start:
                add_request(
                    settings.company_label,
                    session.cinema,
                    dt.datetime.combine(session.start.date(), settings.pm_leave_start),
                    session.start,
                    "pm-leave",
                    0,
                )
            if settings.am_leave_end and session.start.time() < settings.am_leave_end:
                add_request(
                    session.cinema,
                    settings.company_label,
                    session.end,
                    dt.datetime.combine(session.start.date(), settings.am_leave_end),
                    "am-leave",
                    0,
                )

    return sorted(requests.values(), key=lambda item: (item.priority, item.target_at, item.depart_at, item.from_cinema, item.to_cinema))


def route_priority(gap_minutes: int, settings: Settings) -> int:
    if gap_minutes <= settings.fallback_transit_minutes + settings.travel_buffer_minutes:
        return 1
    if gap_minutes <= settings.fallback_transit_minutes + settings.travel_buffer_minutes + settings.meal_minutes:
        return 2
    if gap_minutes <= 180:
        return 3
    return 4


def route_mode_plan(route_request: RouteRequest, distance: float | None, settings: Settings) -> list[list[str]]:
    if settings.route_prefetch_mode == "full":
        return [["transit", "taxi", "walking", "bike"]]
    if distance is None:
        return [["transit"], ["taxi"]]
    if distance <= settings.max_walk_km:
        return [["walking", "bike"]]
    if distance <= settings.max_bike_km:
        return [["bike"], ["transit"], ["taxi"]]
    return [["transit"], ["taxi"]]


def route_fits(metric: TravelMetric | None, route_request: RouteRequest, settings: Settings) -> bool:
    if not metric:
        return False
    gap = int((route_request.target_at - route_request.depart_at).total_seconds() // 60)
    return gap >= metric.minutes + settings.travel_buffer_minutes


def add_amap_routes(
    matrix: TravelMatrix,
    client: AmapClient,
    candidates: list[CandidateSession],
    limit: int,
    settings: Settings,
) -> tuple[list[str], RouteFetchStats]:
    stats = RouteFetchStats()
    if settings.route_prefetch_mode == "none":
        return ["ROUTE_PREFETCH_MODE=none，本次未调用路线 API。"], stats
    warnings: list[str] = []
    if limit <= 0:
        warnings.append("route-api-limit 为 0，本次只读取可用路线缓存，不发起新路线请求。")
    cinemas: dict[str, tuple[str, str]] = {}
    for candidate in candidates:
        session = candidate.session
        cinemas[session.cinema] = (session.cinema, session.address)
    if settings.company_address:
        cinemas[settings.company_label] = (settings.company_label, settings.company_address)

    coords: dict[str, tuple[float, float]] = {}
    for cinema, (_, address) in sorted(cinemas.items()):
        coord = client.geocode(cinema, address)
        if coord:
            coords[cinema] = coord
        else:
            warnings.append(f"高德地理编码失败：{cinema} / {address}")

    route_requests = build_route_requests(candidates, settings)
    stats.route_groups = len(route_requests)
    for route_request in route_requests:
        if route_request.from_cinema not in coords or route_request.to_cinema not in coords:
            stats.skipped_requests += 1
            continue
        origin = coords[route_request.from_cinema]
        destination = coords[route_request.to_cinema]
        direct_distance = distance_km(origin, destination)
        stop_group = False
        for mode_group in route_mode_plan(route_request, direct_distance, settings):
            group_metric: TravelMetric | None = None
            for mode in mode_group:
                metric = fetch_route_metric(matrix, client, route_request, origin, destination, mode, limit, stats)
                if metric and (group_metric is None or metric.minutes < group_metric.minutes):
                    group_metric = metric
            if group_metric and route_fits(group_metric, route_request, settings):
                stop_group = True
            if stop_group:
                break
    if stats.skipped_requests:
        warnings.append(f"路线 API 新请求达到上限 {limit} 或缺少坐标，{stats.skipped_requests} 条未缓存路线/方式使用默认估算；缓存命中不计入上限。")
    return warnings, stats


def fetch_route_metric(
    matrix: TravelMatrix,
    client: AmapClient,
    route_request: RouteRequest,
    origin: tuple[float, float],
    destination: tuple[float, float],
    mode: str,
    limit: int,
    stats: RouteFetchStats,
) -> TravelMetric | None:
    existing = matrix.get_existing(route_request.from_cinema, route_request.to_cinema, route_request.depart_at).get(mode)
    if existing:
        if existing.source == "manual":
            stats.manual_preserved += 1
        return existing

    cached = client.has_route_cache(origin, destination, mode, route_request.depart_at)
    if not cached and stats.new_requests >= limit:
        stats.skipped_requests += 1
        return None

    metric = client.route_minutes(origin, destination, mode, depart_at=route_request.depart_at)
    if cached:
        stats.cache_hits += 1
    else:
        stats.new_requests += 1
    if metric:
        matrix.add(route_request.from_cinema, route_request.to_cinema, metric, bidirectional=False, depart_at=route_request.depart_at)
    return metric


def is_session_available(
    session: FilmSession,
    leave_plan: LeavePlan,
    settings: Settings,
    matrix: TravelMatrix | None = None,
    allow_fallback_routes: bool = True,
) -> bool:
    if not session.valid_for_planning or session.end is None:
        return False
    for block_start, block_end in settings.blocked_windows:
        if overlaps(session.start, session.end, block_start, block_end):
            return False

    day = session.start.date()
    is_weekend = session.start.weekday() >= 5
    if leave_plan.weekend_only:
        return is_weekend
    if is_weekend:
        return True
    if leave_plan.include_weekday_evenings and is_work_evening_session_available(session, settings, matrix, allow_fallback_routes):
        return True

    has_am = leave_plan.has(day, "AM")
    has_pm = leave_plan.has(day, "PM")
    if has_am and has_pm and settings.am_leave_end and settings.pm_leave_start and settings.company_address:
        return True

    if not settings.company_address or matrix is None:
        return False

    if has_pm and settings.pm_leave_start and session.start.time() >= settings.pm_leave_start:
        depart_at = dt.datetime.combine(day, settings.pm_leave_start)
        metric = best_commute_metric(matrix.get(settings.company_label, session.cinema, depart_at))
        if not allow_fallback_routes and is_fallback_metric(metric):
            return False
        required = company_commute_minutes(metric, settings) + settings.travel_buffer_minutes
        return depart_at + dt.timedelta(minutes=required) <= session.start

    if has_am and settings.am_leave_end and session.start.time() < settings.am_leave_end:
        metric = best_commute_metric(matrix.get(session.cinema, settings.company_label, session.end))
        if not allow_fallback_routes and is_fallback_metric(metric):
            return False
        required = company_commute_minutes(metric, settings) + settings.travel_buffer_minutes
        deadline = dt.datetime.combine(day, settings.am_leave_end)
        return session.end + dt.timedelta(minutes=required) <= deadline

    return False


def is_work_evening_session_available(
    session: FilmSession,
    settings: Settings,
    matrix: TravelMatrix | None,
    allow_fallback_routes: bool = True,
) -> bool:
    if not settings.work_end_time or not settings.company_address or matrix is None:
        return False
    if session.start.weekday() >= 5 or session.start.time() < settings.work_end_time:
        return False
    depart_at = dt.datetime.combine(session.start.date(), settings.work_end_time)
    metric = best_commute_metric(matrix.get(settings.company_label, session.cinema, depart_at))
    if not allow_fallback_routes and is_fallback_metric(metric):
        return False
    required = company_commute_minutes(metric, settings) + settings.travel_buffer_minutes
    return depart_at + dt.timedelta(minutes=required) <= session.start


def best_commute_metric(metrics: dict[str, TravelMetric]) -> TravelMetric | None:
    for mode in ("transit", "walking", "bike", "taxi"):
        metric = metrics.get(mode)
        if metric:
            return metric
    return None


def company_commute_minutes(metric: TravelMetric | None, settings: Settings) -> int:
    if not metric or metric.source == "fallback-estimate":
        return settings.fallback_company_commute_minutes
    return metric.minutes


def is_fallback_metric(metric: TravelMetric | None) -> bool:
    return bool(metric and metric.source == "fallback-estimate")


def transition_between(
    previous: FilmSession,
    current: FilmSession,
    matrix: TravelMatrix,
    settings: Settings,
    allow_fallback_routes: bool = True,
) -> TravelDecision:
    if previous.end is None:
        return TravelDecision(False, note="上一场缺少结束时间")
    if previous.end > current.start:
        return TravelDecision(False, note="时间重叠")

    # Overnight gaps are treated as a new day unless the previous film still ends too late.
    if previous.end.date() != current.start.date():
        return TravelDecision(
            True,
            mode="next-day",
            minutes=0,
            required_minutes=0,
            gap_minutes=int((current.start - previous.end).total_seconds() // 60),
            note="跨日，未计算影院间通勤",
        )

    gap_minutes = int((current.start - previous.end).total_seconds() // 60)
    if previous.cinema == current.cinema:
        required = settings.same_cinema_transfer_minutes
        feasible = gap_minutes >= required
        meal_note, meal_penalty = meal_gap_assessment(previous.end, current.start, required, settings)
        return TravelDecision(
            feasible,
            mode="same-cinema",
            minutes=0,
            distance_km=0.0,
            source="same-cinema",
            required_minutes=required,
            gap_minutes=gap_minutes,
            note="同影院换场" if feasible else "同影院换场时间不足",
            meal_note=meal_note,
            meal_penalty=meal_penalty,
            detail="同影院换场",
        )

    metrics = matrix.get(previous.cinema, current.cinema, previous.end)
    if not allow_fallback_routes:
        metrics = {mode: metric for mode, metric in metrics.items() if not is_fallback_metric(metric)}
    choices: list[TravelMetric] = []
    if "transit" in metrics:
        choices.append(metrics["transit"])
    for backup_mode in ("walking", "bike", "taxi"):
        metric = metrics.get(backup_mode)
        if not metric:
            continue
        if backup_mode == "walking" and metric.distance_km is not None and metric.distance_km > settings.max_walk_km:
            continue
        if backup_mode == "bike" and metric.distance_km is not None and metric.distance_km > settings.max_bike_km:
            continue
        choices.append(metric)

    best_unfit: TravelMetric | None = None
    for metric in choices:
        required = metric.minutes + settings.travel_buffer_minutes
        if best_unfit is None or metric.minutes < best_unfit.minutes:
            best_unfit = metric
        if gap_minutes >= required:
            meal_note, meal_penalty = meal_gap_assessment(previous.end, current.start, required, settings)
            note = "公共交通可达" if metric.mode == "transit" else f"{mode_label(metric.mode)}作为备选可达"
            return TravelDecision(
                True,
                mode=metric.mode,
                minutes=metric.minutes,
                distance_km=metric.distance_km,
                source=metric.source,
                required_minutes=required,
                gap_minutes=gap_minutes,
                note=note,
                meal_note=meal_note,
                meal_penalty=meal_penalty,
                steps=metric.steps,
                detail=metric.detail,
                source_warning=metric.source_warning,
            )

    if best_unfit is None:
        return TravelDecision(False, gap_minutes=gap_minutes, note="缺少交通数据")
    return TravelDecision(
        False,
        mode=best_unfit.mode,
        minutes=best_unfit.minutes,
        distance_km=best_unfit.distance_km,
        source=best_unfit.source,
        required_minutes=best_unfit.minutes + settings.travel_buffer_minutes,
        gap_minutes=gap_minutes,
        note="场间间隔不足",
        steps=best_unfit.steps,
        detail=best_unfit.detail,
        source_warning=best_unfit.source_warning,
    )


def meal_gap_note(
    gap_start: dt.datetime,
    gap_end: dt.datetime,
    required_transfer_minutes: int,
    settings: Settings,
) -> str:
    return meal_gap_assessment(gap_start, gap_end, required_transfer_minutes, settings)[0]


def meal_gap_assessment(
    gap_start: dt.datetime,
    gap_end: dt.datetime,
    required_transfer_minutes: int,
    settings: Settings,
) -> tuple[str, int]:
    gap_minutes = int((gap_end - gap_start).total_seconds() // 60)
    spare_minutes = gap_minutes - required_transfer_minutes
    notes: list[str] = []
    penalty = 0
    for label, meal_start_time, meal_end_time in MEAL_WINDOWS:
        meal_start = dt.datetime.combine(gap_start.date(), meal_start_time)
        meal_end = dt.datetime.combine(gap_start.date(), meal_end_time)
        if overlaps(gap_start, gap_end, meal_start, meal_end):
            if spare_minutes >= settings.meal_minutes:
                notes.append(f"{label}可正常吃饭（可用{format_minutes(spare_minutes)}）")
            elif spare_minutes >= settings.simple_meal_minutes:
                notes.append(f"{label}只够简餐（可用{format_minutes(spare_minutes)}）")
                penalty += 1
            else:
                notes.append(f"{label}不足，建议自带干粮（可用{format_minutes(max(0, spare_minutes))}）")
                penalty += 3
    return "；".join(notes), penalty


def session_meal_notes(session: FilmSession) -> list[str]:
    if session.end is None:
        return []
    notes = []
    for label, meal_start_time, meal_end_time in MEAL_WINDOWS:
        meal_start = dt.datetime.combine(session.start.date(), meal_start_time)
        meal_end = dt.datetime.combine(session.start.date(), meal_end_time)
        if overlaps(session.start, session.end, meal_start, meal_end):
            notes.append(f"影片覆盖{label}")
    return notes


def mode_label(mode: str) -> str:
    return {
        "transit": "公共交通",
        "taxi": "打车",
        "bike": "骑行",
        "walking": "步行",
        "same-cinema": "同影院",
        "next-day": "跨日",
    }.get(mode, mode)


def optimize_schedule(
    name: str,
    candidates: list[CandidateSession],
    wishlist_count: int,
    leave_plan: LeavePlan,
    availability: Callable[[FilmSession], bool],
    matrix: TravelMatrix,
    settings: Settings,
    beam_size: int,
    allow_fallback_routes: bool = True,
) -> ScheduleResult:
    available = sorted(
        [candidate for candidate in candidates if availability(candidate.session)],
        key=lambda candidate: (candidate.session.start, candidate.session.end or candidate.session.start, candidate.session.cinema),
    )
    states: list[ScheduleState] = [ScheduleState()]
    for current_index, candidate in enumerate(available):
        additions: list[ScheduleState] = []
        current_bit = 1 << candidate.item_index
        for state in states:
            if state.covered_mask & current_bit:
                continue
            transition = None
            extra_travel = 0
            extra_changes = 0
            extra_backup = 0
            extra_meal_warnings = 0
            if state.selected_indices:
                previous = available[state.selected_indices[-1]].session
                transition = transition_between(previous, candidate.session, matrix, settings, allow_fallback_routes)
                if not transition.feasible:
                    continue
                extra_travel = transition.minutes
                if transition.mode not in {"same-cinema", "next-day"} and previous.start.date() == candidate.session.start.date():
                    extra_changes = 1
                if transition.mode in {"taxi", "bike", "walking"}:
                    extra_backup = 1
                extra_meal_warnings = transition.meal_penalty

            additions.append(
                ScheduleState(
                    selected_indices=state.selected_indices + (current_index,),
                    covered_mask=state.covered_mask | current_bit,
                    priority_score=state.priority_score + candidate.score,
                    travel_minutes=state.travel_minutes + extra_travel,
                    cinema_changes=state.cinema_changes + extra_changes,
                    backup_transitions=state.backup_transitions + extra_backup,
                    meal_warnings=state.meal_warnings + extra_meal_warnings,
                    late_or_overnight_count=state.late_or_overnight_count
                    + (1 if candidate.session.is_late_start or candidate.session.is_overnight else 0),
                )
            )
        states.extend(additions)
        states = prune_states(states, beam_size)

    best = max(states, key=state_rank)
    selected = [available[index] for index in best.selected_indices]
    covered = {candidate.item_index for candidate in selected}
    transitions: list[TravelDecision | None] = [None]
    for previous, current in zip(selected, selected[1:]):
        transitions.append(transition_between(previous.session, current.session, matrix, settings, allow_fallback_routes))

    return ScheduleResult(
        name=name,
        leave_plan=leave_plan,
        selected=selected,
        transitions=transitions if selected else [],
        covered_indices=covered,
        missed_indices=set(range(wishlist_count)) - covered,
        priority_score=best.priority_score,
        travel_minutes=best.travel_minutes,
        cinema_changes=best.cinema_changes,
        backup_transitions=best.backup_transitions,
        meal_warnings=best.meal_warnings,
        late_or_overnight_count=best.late_or_overnight_count,
        candidate_count=len(available),
    )


def prune_states(states: list[ScheduleState], beam_size: int) -> list[ScheduleState]:
    best_by_signature: dict[tuple[int, int], ScheduleState] = {}
    for state in states:
        last_index = state.selected_indices[-1] if state.selected_indices else -1
        signature = state.covered_mask, last_index
        existing = best_by_signature.get(signature)
        if existing is None or state_rank(state) > state_rank(existing):
            best_by_signature[signature] = state
    unique_states = list(best_by_signature.values())
    unique_states.sort(key=state_rank, reverse=True)
    kept = unique_states[:beam_size]
    if not any(not state.selected_indices for state in kept):
        kept.append(ScheduleState())
    return kept


def state_rank(state: ScheduleState) -> tuple[int, int, int, int, int, int, int]:
    return (
        state.covered_count(),
        state.priority_score,
        -state.meal_warnings,
        -state.backup_transitions,
        -state.cinema_changes,
        -state.travel_minutes,
        -state.late_or_overnight_count,
    )


def festival_weekday_dates(sessions: Iterable[FilmSession]) -> list[dt.date]:
    return sorted({session.start.date() for session in sessions if session.start.weekday() < 5})


def generate_leave_plans(
    weekday_dates: list[dt.date],
    max_leave_days: float,
    max_combinations: int,
    allow_am: bool,
    allow_pm: bool,
) -> list[LeavePlan]:
    halves = []
    if allow_am:
        halves.append("AM")
    if allow_pm:
        halves.append("PM")
    units = [(day, half) for day in weekday_dates for half in halves]
    max_units = min(len(units), int(max_leave_days * 2))
    plans = [LeavePlan(name="不请假")]
    count = 1
    for unit_count in range(1, max_units + 1):
        for combo in combinations(units, unit_count):
            plans.append(LeavePlan(name=f"请假 {unit_count * 0.5:g} 天", half_units=frozenset(combo)))
            count += 1
            if count >= max_combinations:
                return plans
    return plans


def run_all_scenarios(
    candidates: list[CandidateSession],
    wishlist: list[WishlistItem],
    sessions: list[FilmSession],
    matrix: TravelMatrix,
    settings: Settings,
    beam_size: int,
    max_leave_days: float,
    max_leave_combinations: int,
) -> list[ScheduleResult]:
    results: list[ScheduleResult] = []
    weekend_plan = LeavePlan(name="仅周末", include_weekday_evenings=False, weekend_only=True)
    results.append(
        optimize_schedule(
            "仅周末最优",
            candidates,
            len(wishlist),
            weekend_plan,
            lambda session: is_session_available(session, weekend_plan, settings),
            matrix,
            settings,
            beam_size,
        )
    )

    no_leave_plan = LeavePlan(name="不请假")
    results.append(
        optimize_schedule(
            "不请假：周末+工作日晚场",
            candidates,
            len(wishlist),
            no_leave_plan,
            lambda session: is_session_available(session, no_leave_plan, settings, matrix),
            matrix,
            settings,
            beam_size,
        )
    )

    leave_plans = generate_leave_plans(
        festival_weekday_dates(sessions),
        max_leave_days,
        max_leave_combinations,
        allow_am=bool(settings.am_leave_end and settings.company_address),
        allow_pm=bool(settings.pm_leave_start and settings.company_address),
    )
    best_by_cost: dict[float, ScheduleResult] = {}
    complete_cost: float | None = None
    for leave_plan in leave_plans:
        cost = leave_plan.cost_days
        if complete_cost is not None and cost > complete_cost:
            break
        result = optimize_schedule(
            f"请假方案：{leave_plan.label()}",
            candidates,
            len(wishlist),
            leave_plan,
            lambda session, plan=leave_plan: is_session_available(session, plan, settings, matrix),
            matrix,
            settings,
            beam_size,
        )
        if cost not in best_by_cost or schedule_rank(result) > schedule_rank(best_by_cost[cost]):
            best_by_cost[cost] = result
        if result.covered_count == len(wishlist) and complete_cost is None:
            complete_cost = cost

    if complete_cost is not None:
        leave_result = best_by_cost[complete_cost]
    else:
        leave_result = max(best_by_cost.values(), key=schedule_rank) if best_by_cost else results[-1]
    if leave_result.leave_plan.cost_days > 0 or leave_result.covered_count > results[-1].covered_count:
        results.append(leave_result)
    conservative = best_result_for_route_policy(
        "保守方案：不使用未核实路线",
        candidates,
        wishlist,
        sessions,
        matrix,
        settings,
        beam_size,
        max_leave_days,
        max_leave_combinations,
        allow_fallback_routes=False,
    )
    results.append(conservative)
    return dedupe_results(results)


def best_result_for_route_policy(
    name: str,
    candidates: list[CandidateSession],
    wishlist: list[WishlistItem],
    sessions: list[FilmSession],
    matrix: TravelMatrix,
    settings: Settings,
    beam_size: int,
    max_leave_days: float,
    max_leave_combinations: int,
    allow_fallback_routes: bool,
) -> ScheduleResult:
    results: list[ScheduleResult] = []
    weekend_plan = LeavePlan(name="仅周末", include_weekday_evenings=False, weekend_only=True)
    results.append(
        optimize_schedule(
            name,
            candidates,
            len(wishlist),
            weekend_plan,
            lambda session: is_session_available(session, weekend_plan, settings, matrix, allow_fallback_routes),
            matrix,
            settings,
            beam_size,
            allow_fallback_routes,
        )
    )

    no_leave_plan = LeavePlan(name="不请假")
    results.append(
        optimize_schedule(
            name,
            candidates,
            len(wishlist),
            no_leave_plan,
            lambda session: is_session_available(session, no_leave_plan, settings, matrix, allow_fallback_routes),
            matrix,
            settings,
            beam_size,
            allow_fallback_routes,
        )
    )

    leave_plans = generate_leave_plans(
        festival_weekday_dates(sessions),
        max_leave_days,
        max_leave_combinations,
        allow_am=bool(settings.am_leave_end and settings.company_address),
        allow_pm=bool(settings.pm_leave_start and settings.company_address),
    )
    for leave_plan in leave_plans:
        results.append(
            optimize_schedule(
                name,
                candidates,
                len(wishlist),
                leave_plan,
                lambda session, plan=leave_plan: is_session_available(session, plan, settings, matrix, allow_fallback_routes),
                matrix,
                settings,
                beam_size,
                allow_fallback_routes,
            )
        )

    best = max(results, key=schedule_rank)
    best.name = name
    return best


def schedule_rank(result: ScheduleResult) -> tuple[int, int, int, int, int, int, int]:
    return (
        result.covered_count,
        result.priority_score,
        -int(result.leave_plan.cost_days * 10),
        -result.meal_warnings,
        -result.backup_transitions,
        -result.cinema_changes,
        -result.travel_minutes,
    )


def dedupe_results(results: list[ScheduleResult]) -> list[ScheduleResult]:
    seen: set[tuple[str, tuple[int, ...]]] = set()
    deduped = []
    for result in results:
        key = result.name, tuple(candidate.session.row_number for candidate in result.selected)
        if key not in seen:
            seen.add(key)
            deduped.append(result)
    return deduped


def report_styles() -> str:
    return """
:root{
  --bg:#f6f7f9;
  --panel:#ffffff;
  --panel-soft:#fbfcfd;
  --text:#171717;
  --muted:#667085;
  --border:#d9dee7;
  --border-soft:#eaedf2;
  --accent:#1f6feb;
  --accent-soft:#eaf2ff;
  --warn:#9a3412;
  --warn-soft:#fff7ed;
  --danger:#991b1b;
  --danger-soft:#fef2f2;
  --ok:#166534;
  --ok-soft:#f0fdf4;
}
*{box-sizing:border-box}
html{scroll-behavior:smooth}
body{
  margin:0;
  background:var(--bg);
  color:var(--text);
  font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","Microsoft YaHei",sans-serif;
  line-height:1.55;
}
a{color:inherit}
button{font:inherit}
.report-shell{
  max-width:1280px;
  margin:0 auto;
  padding:28px 24px 48px;
}
.report-shell[id],.panel[id]{scroll-margin-top:18px}
.report-hero{
  display:grid;
  grid-template-columns:minmax(0,1fr) 320px;
  gap:16px;
  align-items:stretch;
  margin-bottom:16px;
}
.hero-main,.hero-side,.panel,.scenario-card,.metric-card,.route-task{
  background:var(--panel);
  border:1px solid var(--border);
  border-radius:8px;
}
.hero-main{padding:22px 24px}
.hero-side{padding:18px}
.eyebrow{
  margin:0 0 6px;
  color:var(--muted);
  font-size:13px;
}
h1{margin:0 0 8px;font-size:28px;line-height:1.2}
h2{margin:0;font-size:18px;line-height:1.35}
h3{margin:0;font-size:15px;line-height:1.35}
.hero-copy{margin:0;color:var(--muted)}
.hero-actions{margin-top:14px}
.hero-stat{
  display:flex;
  justify-content:space-between;
  gap:12px;
  padding:10px 0;
  border-bottom:1px solid var(--border-soft);
}
.hero-stat:last-child{border-bottom:0}
.hero-stat span{color:var(--muted)}
.hero-stat strong{font-size:18px}
.metric-grid{
  display:grid;
  grid-template-columns:repeat(6,minmax(0,1fr));
  gap:12px;
  margin:16px 0;
}
.metric-card{padding:14px 16px}
.metric-label{color:var(--muted);font-size:12px}
.metric-value{display:block;margin-top:4px;font-size:24px;font-weight:700;line-height:1.2}
.metric-hint{margin-top:6px;color:var(--muted);font-size:12px}
.metric-card.is-warn{background:var(--warn-soft);border-color:#fed7aa}
.panel{
  margin:16px 0;
  padding:18px;
}
.panel-header{
  display:flex;
  justify-content:space-between;
  gap:14px;
  align-items:flex-start;
  margin-bottom:14px;
}
.panel-description{margin:4px 0 0;color:var(--muted)}
.assumption-list{
  display:grid;
  grid-template-columns:repeat(2,minmax(0,1fr));
  gap:10px;
  margin:0;
  padding:0;
  list-style:none;
}
.assumption-list li{
  border:1px solid var(--border-soft);
  background:var(--panel-soft);
  border-radius:6px;
  padding:10px 12px;
}
.scenario-grid{
  display:grid;
  grid-template-columns:repeat(4,minmax(0,1fr));
  gap:12px;
}
.scenario-card-link{
  display:block;
  color:inherit;
  text-decoration:none;
  border-radius:8px;
}
.scenario-card{height:100%;padding:14px;transition:border-color .15s ease,box-shadow .15s ease,transform .15s ease}
.scenario-card-link:hover .scenario-card{
  border-color:#9ec5fe;
  box-shadow:0 8px 24px rgba(15,23,42,.08);
  transform:translateY(-1px);
}
.scenario-card-link:focus-visible{
  outline:2px solid var(--accent);
  outline-offset:3px;
}
.scenario-card.is-primary{border-color:#93c5fd;background:#f8fbff}
.scenario-card.is-conservative{border-color:#d7dce5;background:#fbfcfd}
.scenario-head{
  display:flex;
  justify-content:space-between;
  gap:8px;
  align-items:flex-start;
  margin-bottom:12px;
}
.scenario-title{font-weight:700}
.scenario-meta{
  display:grid;
  grid-template-columns:repeat(2,minmax(0,1fr));
  gap:8px;
}
.scenario-meta div{
  border-top:1px solid var(--border-soft);
  padding-top:8px;
}
.scenario-meta span{display:block;color:var(--muted);font-size:12px}
.scenario-meta strong{display:block;margin-top:2px}
.scenario-card-action{
  margin-top:12px;
  color:var(--accent);
  font-size:13px;
  font-weight:700;
}
.panel-actions{
  display:flex;
  flex-wrap:wrap;
  gap:8px;
  justify-content:flex-end;
}
.jump-link{
  display:inline-flex;
  align-items:center;
  min-height:30px;
  border:1px solid var(--border);
  border-radius:6px;
  background:#fff;
  color:#1f2937;
  text-decoration:none;
  padding:4px 10px;
  font-size:13px;
}
.jump-link:hover{border-color:#9aa4b2;background:#f8fafc}
.jump-link:focus-visible{outline:2px solid var(--accent);outline-offset:2px}
.badge{
  display:inline-flex;
  align-items:center;
  min-height:22px;
  border:1px solid var(--border);
  border-radius:999px;
  padding:2px 8px;
  margin:2px 4px 2px 0;
  background:#fff;
  color:#344054;
  font-size:12px;
  white-space:nowrap;
}
.badge--primary{background:var(--accent-soft);border-color:#bfdbfe;color:#1d4ed8}
.badge--warn{background:var(--warn-soft);border-color:#fed7aa;color:var(--warn)}
.badge--danger{background:var(--danger-soft);border-color:#fecaca;color:var(--danger)}
.badge--ok{background:var(--ok-soft);border-color:#bbf7d0;color:var(--ok)}
.badge--soft{background:#f8fafc;color:#475467}
.badge--must{background:#fef2f2;border-color:#fecaca;color:#991b1b}
.badge--want{background:#eff6ff;border-color:#bfdbfe;color:#1d4ed8}
.badge--optional{background:#f8fafc;border-color:#d0d5dd;color:#475467}
.table-wrap{
  width:100%;
  overflow-x:auto;
  border:1px solid var(--border);
  border-radius:8px;
  background:#fff;
}
table{
  width:100%;
  min-width:960px;
  border-collapse:separate;
  border-spacing:0;
}
th,td{
  border-bottom:1px solid var(--border-soft);
  padding:12px 14px;
  vertical-align:top;
  text-align:left;
}
th{
  background:#f8fafc;
  color:#475467;
  font-size:12px;
  font-weight:700;
}
tr:last-child td{border-bottom:0}
tbody tr:hover{background:#fcfcfd}
.order-cell{width:44px;color:var(--muted);font-variant-numeric:tabular-nums}
.time-cell{min-width:106px}
.time-date{font-weight:700}
.time-range{margin-top:3px;color:var(--muted);font-variant-numeric:tabular-nums;white-space:nowrap}
.film-title{font-weight:700}
.film-subtitle{margin-top:3px;color:var(--muted);font-size:12px}
.cinema-name{font-weight:700}
.cinema-hall{margin-top:3px;color:var(--muted);font-size:12px}
.transport-cell{min-width:260px}
.transport-summary{font-weight:600}
.transport-meta{margin-top:5px;color:var(--muted);font-size:12px}
.drawer-trigger{
  margin-top:8px;
  border:1px solid var(--border);
  border-radius:6px;
  background:#fff;
  color:#1f2937;
  padding:5px 10px;
  cursor:pointer;
}
.drawer-trigger:hover{border-color:#9aa4b2;background:#f8fafc}
.risk-list{min-width:180px}
.empty-note{margin:0;color:var(--muted)}
.warn{color:var(--warn)}
.muted{color:var(--muted)}
.route-stat-grid{
  display:grid;
  grid-template-columns:repeat(6,minmax(0,1fr));
  gap:10px;
}
.route-stat{
  border:1px solid var(--border-soft);
  border-radius:6px;
  padding:10px 12px;
  background:var(--panel-soft);
}
.route-stat span{display:block;color:var(--muted);font-size:12px}
.route-stat strong{display:block;margin-top:3px;font-size:18px}
.route-task-list{
  display:grid;
  gap:10px;
  margin-top:10px;
}
.route-task-header{margin-top:16px}
.route-task{padding:12px;background:#fff}
.route-task-top{
  display:flex;
  justify-content:space-between;
  gap:10px;
  align-items:flex-start;
  margin-bottom:10px;
}
.route-task-title{font-weight:700}
.route-task-meta{
  display:grid;
  grid-template-columns:repeat(4,minmax(0,1fr));
  gap:8px;
  margin:0 0 10px;
}
.route-task-meta div{
  border-top:1px solid var(--border-soft);
  padding-top:7px;
}
.route-task-meta dt{color:var(--muted);font-size:12px}
.route-task-meta dd{margin:2px 0 0;font-weight:600}
.copy-block{
  margin:8px 0 0;
  white-space:pre-wrap;
  word-break:break-all;
  border:1px solid var(--border-soft);
  border-radius:6px;
  background:#f8fafc;
  padding:9px 10px;
  color:#344054;
  font-family:"Cascadia Mono","SFMono-Regular",Consolas,monospace;
  font-size:12px;
}
.missed-line{margin:12px 0 0}
.drawer-backdrop[hidden],.drawer-panel[hidden],.drawer-detail-source{display:none}
.drawer-backdrop{
  position:fixed;
  inset:0;
  background:rgba(15,23,42,.32);
  z-index:40;
}
.drawer-panel{
  position:fixed;
  top:0;
  right:0;
  z-index:41;
  width:min(540px,calc(100vw - 24px));
  height:100vh;
  overflow:auto;
  background:#fff;
  border-left:1px solid var(--border);
  box-shadow:-16px 0 40px rgba(15,23,42,.14);
  padding:20px;
}
body.drawer-open{overflow:hidden}
.drawer-header{
  display:flex;
  justify-content:space-between;
  gap:12px;
  align-items:flex-start;
  border-bottom:1px solid var(--border-soft);
  padding-bottom:12px;
  margin-bottom:14px;
}
.drawer-close{
  border:1px solid var(--border);
  border-radius:6px;
  background:#fff;
  cursor:pointer;
  width:34px;
  height:34px;
}
.drawer-stack{display:grid;gap:14px}
.drawer-section{
  border:1px solid var(--border-soft);
  border-radius:8px;
  padding:12px;
  background:var(--panel-soft);
}
.drawer-section p{margin:8px 0 0}
.route-steps{
  margin:10px 0 0;
  padding-left:18px;
}
.route-steps li{margin:8px 0}
.route-step-main{font-weight:700}
.route-step-meta{color:var(--muted);font-size:12px}
.warning-list{
  margin:0;
  padding-left:18px;
}
.warning-list li{margin:6px 0}
@media (max-width:1100px){
  .metric-grid,.scenario-grid,.route-stat-grid{grid-template-columns:repeat(3,minmax(0,1fr))}
  .report-hero{grid-template-columns:1fr}
}
@media (max-width:760px){
  .report-shell{padding:18px 12px 36px}
  .metric-grid,.scenario-grid,.route-stat-grid,.assumption-list,.route-task-meta{grid-template-columns:1fr}
  h1{font-size:24px}
}
@media print{
  body{background:#fff}
  html{scroll-behavior:auto}
  .report-shell{max-width:none;padding:0}
  .drawer-trigger,.drawer-backdrop,.drawer-panel{display:none!important}
  .drawer-detail-source{display:block!important;margin-top:8px}
  .jump-link,.scenario-card-link{color:inherit;text-decoration:none}
  .panel,.metric-card,.scenario-card,.hero-main,.hero-side{break-inside:avoid}
}
"""


def report_script() -> str:
    return """
<script>
(function () {
  const drawer = document.getElementById("transport-drawer");
  const backdrop = document.getElementById("drawer-backdrop");
  const body = document.getElementById("drawer-body");
  const closeButton = document.getElementById("drawer-close");

  window.openTransportDrawer = function (sourceId) {
    const source = document.getElementById(sourceId);
    if (!source || !drawer || !backdrop || !body) return;
    body.innerHTML = source.innerHTML;
    drawer.hidden = false;
    backdrop.hidden = false;
    document.body.classList.add("drawer-open");
    if (closeButton) closeButton.focus();
  };

  window.closeTransportDrawer = function () {
    if (!drawer || !backdrop || !body) return;
    drawer.hidden = true;
    backdrop.hidden = true;
    body.innerHTML = "";
    document.body.classList.remove("drawer-open");
  };

  if (backdrop) backdrop.addEventListener("click", window.closeTransportDrawer);
  if (closeButton) closeButton.addEventListener("click", window.closeTransportDrawer);
  document.addEventListener("keydown", function (event) {
    if (event.key === "Escape") window.closeTransportDrawer();
  });
})();
</script>
"""


def best_primary_result(results: list[ScheduleResult]) -> ScheduleResult | None:
    primary_candidates = [result for result in results if not result.name.startswith("保守方案")]
    if primary_candidates:
        return max(primary_candidates, key=schedule_rank)
    return max(results, key=schedule_rank) if results else None


def priority_label(priority: str) -> str:
    return {"must": "必看", "want": "想看", "optional": "可妥协"}.get(priority, priority)


def badge_tone(label: str) -> str:
    if label in {"必看"}:
        return "must"
    if label in {"想看"}:
        return "want"
    if label in {"可妥协"}:
        return "optional"
    if any(word in label for word in ("未核实", "自带干粮", "吃饭不足", "赶路紧张", "简餐", "午夜", "通宵")):
        return "warn"
    if "超长" in label:
        return "danger"
    if "正常吃饭" in label or "同影院" in label:
        return "ok"
    return "soft"


def badge_html(label: str, tone: str | None = None) -> str:
    tone_class = tone or badge_tone(label)
    return f"<span class='badge badge--{tone_class}'>{html.escape(label)}</span>"


def metric_card(label: str, value: str, hint: str = "", tone: str = "") -> str:
    class_name = "metric-card" + (f" is-{tone}" if tone else "")
    hint_html = f"<div class='metric-hint'>{html.escape(hint)}</div>" if hint else ""
    return (
        f"<article class='{class_name}'>"
        f"<div class='metric-label'>{html.escape(label)}</div>"
        f"<strong class='metric-value'>{html.escape(value)}</strong>"
        f"{hint_html}</article>"
    )


def report_overview_html(
    stats: WorkbookStats,
    wishlist: list[WishlistItem],
    results: list[ScheduleResult],
    matrix: TravelMatrix,
    settings: Settings,
) -> str:
    primary = best_primary_result(results)
    coverage = f"{primary.covered_count}/{len(wishlist)}" if primary else f"0/{len(wishlist)}"
    leave_days = f"{primary.leave_plan.cost_days:g} 天" if primary else "0 天"
    unverified_count = len(unverified_routes_for_result(primary, matrix, settings)) if primary else 0
    meal_warnings = primary.meal_warnings if primary else 0
    travel = format_minutes(primary.travel_minutes) if primary else "0分钟"
    return (
        "<section class='metric-grid'>"
        f"{metric_card('最佳覆盖', coverage, '主推荐方案覆盖的心愿片数量')}"
        f"{metric_card('请假成本', leave_days, primary.leave_plan.label() if primary else '')}"
        f"{metric_card('未核实路线', str(unverified_count), '需要优先人工确认', 'warn' if unverified_count else '')}"
        f"{metric_card('吃饭提醒', str(meal_warnings), '简餐或干粮会在行内标注', 'warn' if meal_warnings else '')}"
        f"{metric_card('同日通勤', travel, '不含跨日重新出发')}"
        f"{metric_card('排片解析', f'{stats.valid_sessions}/{stats.total_sessions}', f'{stats.unique_films} 部影片，{stats.unique_cinemas} 家影院')}"
        "</section>"
    )


def hero_side_html(primary: ScheduleResult | None, wishlist_count: int, unverified_total: int) -> str:
    if primary is None:
        return "<aside class='hero-side'><p class='empty-note'>暂无可展示方案。</p></aside>"
    return (
        "<aside class='hero-side'>"
        "<div class='hero-stat'><span>主推荐</span><strong>"
        f"{html.escape(primary.name)}</strong></div>"
        f"<div class='hero-stat'><span>覆盖</span><strong>{primary.covered_count}/{wishlist_count}</strong></div>"
        f"<div class='hero-stat'><span>请假</span><strong>{primary.leave_plan.cost_days:g} 天</strong></div>"
        f"<div class='hero-stat'><span>全报告未核实</span><strong>{unverified_total}</strong></div>"
        "</aside>"
    )


def assumptions_html(settings: Settings) -> str:
    items = [
        ("工作日下班出发时间", settings.work_end_time.strftime("%H:%M") if settings.work_end_time else "未配置，不允许工作日晚场"),
        (
            "换场与缓冲",
            f"同影院 {settings.same_cinema_transfer_minutes} 分钟；交通缓冲 {settings.travel_buffer_minutes} 分钟",
        ),
        (
            "餐饮",
            f"正餐 {settings.meal_minutes} 分钟；简餐下限 {settings.simple_meal_minutes} 分钟",
        ),
        (
            "请假",
            f"上午到公司 {settings.am_leave_end.strftime('%H:%M') if settings.am_leave_end else '未配置'}；"
            f"下午从公司出发 {settings.pm_leave_start.strftime('%H:%M') if settings.pm_leave_start else '未配置'}",
        ),
        ("公司地址", settings.company_address if settings.company_address else "未配置；请假方案和工作日晚场禁用"),
        (
            "默认估算",
            f"公共交通 {settings.fallback_transit_minutes} 分钟；打车 {settings.fallback_taxi_minutes} 分钟",
        ),
    ]
    rows = "".join(
        f"<li><strong>{html.escape(label)}</strong><br><span class='muted'>{html.escape(value)}</span></li>"
        for label, value in items
    )
    return (
        "<section class='panel'>"
        "<div class='panel-header'><div><h2>规划假设</h2>"
        "<p class='panel-description'>这些参数会影响是否赶得上、是否需要请假，以及餐饮提醒。</p></div></div>"
        f"<ul class='assumption-list'>{rows}</ul>"
        "</section>"
    )


def scenario_kind(result: ScheduleResult, primary: ScheduleResult | None) -> tuple[str, str]:
    if primary is result:
        return "主推荐", "primary"
    if result.name.startswith("保守方案"):
        return "保守", "conservative"
    if result.leave_plan.weekend_only:
        return "仅周末", "soft"
    if result.leave_plan.cost_days == 0:
        return "不请假", "soft"
    return "请假", "soft"


def scenario_detail_id(index: int, result: ScheduleResult) -> str:
    seed = f"{result.name}|{result.leave_plan.label()}|{result.covered_count}|{len(result.selected)}"
    checksum = sum((position + 1) * ord(char) for position, char in enumerate(seed)) % 1000000
    return f"scenario-detail-{index}-{checksum:06d}"


def scenario_cards_html(results: list[ScheduleResult], wishlist: list[WishlistItem]) -> str:
    primary = best_primary_result(results)
    cards = []
    for index, result in enumerate(results, start=1):
        label, tone = scenario_kind(result, primary)
        detail_id = scenario_detail_id(index, result)
        card_class = "scenario-card" + (" is-primary" if tone == "primary" else "") + (" is-conservative" if tone == "conservative" else "")
        cards.append(
            f"<a class='scenario-card-link' href='#{detail_id}' aria-label='查看{html.escape(result.name)}详情'>"
            f"<article class='{card_class}'>"
            "<div class='scenario-head'>"
            f"<div><div class='scenario-title'>{html.escape(result.name)}</div>"
            f"<div class='muted'>{html.escape(result.leave_plan.label())}</div></div>"
            f"{badge_html(label, 'primary' if tone == 'primary' else 'soft')}"
            "</div>"
            "<div class='scenario-meta'>"
            f"<div><span>覆盖</span><strong>{result.covered_count}/{len(wishlist)}</strong></div>"
            f"<div><span>请假</span><strong>{result.leave_plan.cost_days:g} 天</strong></div>"
            f"<div><span>通勤</span><strong>{format_minutes(result.travel_minutes)}</strong></div>"
            f"<div><span>提醒</span><strong>{result.meal_warnings} 个</strong></div>"
            "</div>"
            "<div class='scenario-card-action'>查看详情</div>"
            "</article></a>"
        )
    return (
        "<section class='panel' id='scenario-summary'>"
        "<div class='panel-header'><div><h2>方案汇总</h2>"
        "<p class='panel-description'>主推荐优先覆盖更多心愿片；保守方案会避开未核实路线。</p></div></div>"
        f"<div class='scenario-grid'>{''.join(cards)}</div>"
        "</section>"
    )


def write_html_report(
    path: Path,
    stats: WorkbookStats,
    wishlist: list[WishlistItem],
    results: list[ScheduleResult],
    warnings: list[str],
    settings: Settings,
    matrix: TravelMatrix,
    route_stats: RouteFetchStats | None = None,
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    primary = best_primary_result(results)
    detail_ids = [scenario_detail_id(index, result) for index, result in enumerate(results, start=1)]
    primary_detail_id = scenario_detail_id(results.index(primary) + 1, primary) if primary in results else ""
    unverified_total = len(unique_unverified_routes(results, matrix, settings))
    primary_link = (
        f"<div class='hero-actions'><a class='jump-link' href='#{primary_detail_id}'>跳到主推荐详情</a></div>"
        if primary_detail_id
        else ""
    )
    parts = [
        "<!doctype html><html lang='zh-CN'><head><meta charset='utf-8'>",
        "<meta name='viewport' content='width=device-width, initial-scale=1'>",
        "<title>电影节行程规划报告</title>",
        "<style>",
        report_styles(),
        "</style></head><body>",
        "<main class='report-shell' id='report-top'>",
        "<section class='report-hero'>",
        "<div class='hero-main'>",
        "<p class='eyebrow'>Film Festival Itinerary Report</p>",
        "<h1>电影节行程规划报告</h1>",
        f"<p class='hero-copy'>日期范围 {html.escape(stats.date_range)}。报告保留未核实路线、吃饭提醒和请假边界，方便人工复核。</p>",
        primary_link,
        "</div>",
        hero_side_html(primary, len(wishlist), unverified_total),
        "</section>",
        report_overview_html(stats, wishlist, results, matrix, settings),
        assumptions_html(settings),
        "<section class='panel'>",
        "<div class='panel-header'><div><h2>路线数据</h2>",
        "<p class='panel-description'>缓存命中不计入新请求；未核实路线会在行程和待办里单独标出。</p></div></div>",
        route_stats_html(route_stats, results, matrix, settings),
        "</section>",
        scenario_cards_html(results, wishlist),
    ]

    for index, result in enumerate(results, start=1):
        parts.extend(render_html_schedule(result, wishlist, matrix, settings, index, len(results), detail_ids))
    parts.extend(render_conservative_diff(results, wishlist, matrix, settings))

    all_warning_lines = stats.warnings + warnings
    if all_warning_lines:
        parts.append("<section class='panel'><div class='panel-header'><div><h2>需要人工复核</h2></div></div><ul class='warning-list'>")
        for warning in all_warning_lines:
            parts.append(f"<li class='warn'>{html.escape(warning)}</li>")
        parts.append("</ul></section>")
    parts.append("</main>")
    parts.append(
        "<div class='drawer-backdrop' id='drawer-backdrop' hidden></div>"
        "<aside class='drawer-panel' id='transport-drawer' role='dialog' aria-modal='true' aria-labelledby='drawer-title' hidden>"
        "<div class='drawer-header'><div><p class='eyebrow'>Transport Detail</p><h2 id='drawer-title'>交通详情</h2></div>"
        "<button type='button' class='drawer-close' id='drawer-close' aria-label='关闭'>×</button></div>"
        "<div id='drawer-body'></div></aside>"
    )
    parts.append(report_script())
    parts.append("</body></html>")
    path.write_text("\n".join(parts), encoding="utf-8")


def render_html_schedule(
    result: ScheduleResult,
    wishlist: list[WishlistItem],
    matrix: TravelMatrix,
    settings: Settings,
    result_index: int = 1,
    result_count: int = 1,
    detail_ids: list[str] | None = None,
) -> list[str]:
    current_id = detail_ids[result_index - 1] if detail_ids and result_index - 1 < len(detail_ids) else scenario_detail_id(result_index, result)
    actions = ["<a class='jump-link' href='#scenario-summary'>返回方案汇总</a>"]
    if result_count > 1 and result_index > 1 and detail_ids:
        actions.append(f"<a class='jump-link' href='#{detail_ids[result_index - 2]}'>上一方案</a>")
    if result_count > 1 and result_index < result_count and detail_ids:
        actions.append(f"<a class='jump-link' href='#{detail_ids[result_index]}'>下一方案</a>")
    parts = [
        f"<section class='panel' id='{current_id}'>",
        "<div class='panel-header'><div>",
        f"<h2>{html.escape(result.name)}</h2>",
        f"<p class='panel-description'>请假：{html.escape(result.leave_plan.label())}；覆盖 {result.covered_count}/{len(wishlist)}。</p>",
        "</div>",
        f"<nav class='panel-actions' aria-label='{html.escape(result.name)}导航'>{''.join(actions)}</nav>",
        "</div>",
    ]
    if not result.selected:
        parts.append("<p class='warn'>没有可安排的场次。</p></section>")
        return parts
    parts.append(
        "<div class='table-wrap'><table><thead><tr>"
        "<th>#</th><th>时间</th><th>影片</th><th>影院</th><th>交通</th><th>提醒</th>"
        "</tr></thead><tbody>"
    )
    for index, candidate in enumerate(result.selected):
        session = candidate.session
        transition = result.transitions[index] if index < len(result.transitions) else None
        leave_note = schedule_leave_boundary_text(result, index, matrix, settings)
        risk_badges = row_risk_badges(result, index, transition, leave_note, matrix, settings)
        detail_id = f"transport-detail-{safe_html_id(result.name)}-{index + 1}"
        detail_html = transport_drawer_detail_html(result, index, transition, leave_note, matrix, settings)
        detail_button = ""
        hidden_detail = ""
        if detail_html:
            detail_button = f"<button type='button' class='drawer-trigger' onclick=\"openTransportDrawer('{detail_id}')\">查看交通</button>"
            hidden_detail = f"<div id='{detail_id}' class='drawer-detail-source'>{detail_html}</div>"
        parts.append(
            "<tr>"
            f"<td class='order-cell'>{index + 1}</td>"
            f"<td class='time-cell'><div class='time-date'>{session.start.strftime('%m-%d')}</div>"
            f"<div class='time-range'>{session.start.strftime('%H:%M')}-{(session.end or session.start).strftime('%H:%M')}</div></td>"
            f"<td><div class='film-title'>{html.escape(session.title_cn)}</div>"
            f"<div class='film-subtitle'>{html.escape(session.title_en)}</div>{badge_html(priority_label(candidate.item.priority), candidate.item.priority)}</td>"
            f"<td><div class='cinema-name'>{html.escape(session.cinema)}</div><div class='cinema-hall'>{html.escape(session.hall)}</div></td>"
            f"<td class='transport-cell'><div class='transport-summary'>{html.escape(transport_summary(result, index, transition, matrix, settings))}</div>"
            f"{detail_button}{hidden_detail}</td>"
            f"<td class='risk-list'>{risk_badges or '<span class=\"muted\">-</span>'}</td>"
            "</tr>"
        )
    parts.append("</tbody></table></div>")
    if result.missed_indices:
        missed = "、".join(wishlist[index].title for index in sorted(result.missed_indices))
        parts.append(f"<p class='missed-line warn'>未覆盖：{html.escape(missed)}</p>")
    parts.append(unverified_routes_cards_html(result, matrix, settings))
    parts.append("</section>")
    return parts


def safe_html_id(value: str) -> str:
    slug = re.sub(r"[^0-9A-Za-z_-]+", "-", value)
    slug = slug.strip("-")
    if slug:
        return slug[:80]
    checksum = sum((index + 1) * ord(char) for index, char in enumerate(value))
    return f"item-{checksum}"


def transport_summary(
    result: ScheduleResult,
    index: int,
    transition: TravelDecision | None,
    matrix: TravelMatrix,
    settings: Settings,
) -> str:
    session = result.selected[index].session
    work_summary = work_evening_commute_summary(session, result.leave_plan, matrix, settings)
    if work_summary and (transition is None or transition.mode == "next-day"):
        return work_summary
    leave_summary = leave_boundary_summary(result, index, matrix, settings)
    if leave_summary and (transition is None or transition.mode == "next-day"):
        return leave_summary
    if transition is None:
        return "当天第一场"
    if transition.mode == "next-day":
        return "跨日，未计算影院间通勤"
    parts = [f"{mode_label(transition.mode)} {format_minutes(transition.minutes)}"]
    source = compact_source_label(transition.source)
    if source:
        parts.append(source)
    spare = transition.gap_minutes - transition.required_minutes
    parts.append(f"剩余缓冲 {format_minutes(max(0, spare))}")
    if transition.meal_note:
        parts.append(compact_meal_label(transition.meal_note))
    return " · ".join(parts)


def leave_boundary_summary(
    result: ScheduleResult,
    index: int,
    matrix: TravelMatrix,
    settings: Settings,
) -> str:
    session = result.selected[index].session
    day = session.start.date()
    if (
        result.leave_plan.has(day, "PM")
        and index == first_pm_session_index(result, day, settings)
        and settings.pm_leave_start
    ):
        depart_at = dt.datetime.combine(day, settings.pm_leave_start)
        metric = best_commute_metric(matrix.get(settings.company_label, session.cinema, depart_at))
        minutes = company_commute_minutes(metric, settings)
        arrival = depart_at + dt.timedelta(minutes=minutes + settings.travel_buffer_minutes)
        spare = int((session.start - arrival).total_seconds() // 60)
        return commute_summary_text("下午请假从公司出发", metric, minutes, spare)
    if (
        result.leave_plan.has(day, "AM")
        and index == last_am_session_index(result, day, settings)
        and settings.am_leave_end
        and session.end
    ):
        metric = best_commute_metric(matrix.get(session.cinema, settings.company_label, session.end))
        minutes = company_commute_minutes(metric, settings)
        target_at = dt.datetime.combine(day, settings.am_leave_end)
        arrival = session.end + dt.timedelta(minutes=minutes + settings.travel_buffer_minutes)
        spare = int((target_at - arrival).total_seconds() // 60)
        return commute_summary_text("上午请假结束后回公司", metric, minutes, spare)
    if result.leave_plan.has(day, "AM") and result.leave_plan.has(day, "PM"):
        return "全天请假"
    return ""


def commute_summary_text(prefix: str, metric: TravelMetric | None, minutes: int, spare_minutes: int) -> str:
    mode = mode_label(metric.mode) if metric else "通勤"
    parts = [f"{prefix} · {mode} {format_minutes(minutes)}"]
    if metric and compact_source_label(metric.source):
        parts.append(compact_source_label(metric.source))
    parts.append(f"剩余缓冲 {format_minutes(max(0, spare_minutes))}")
    return " · ".join(parts)


def compact_source_label(source: str) -> str:
    return {
        "fallback-estimate": "未核实",
        "amap": "高德",
        "amap-cache": "高德缓存",
        "manual": "手工",
        "same-cinema": "",
    }.get(source, source)


def compact_meal_label(note: str) -> str:
    if "自带干粮" in note or "不足" in note:
        return "建议自带干粮"
    if "只够简餐" in note:
        return "只够简餐"
    if "可正常吃饭" in note:
        return "可正常吃饭"
    return note


def work_evening_commute_summary(
    session: FilmSession,
    leave_plan: LeavePlan,
    matrix: TravelMatrix,
    settings: Settings,
) -> str:
    if not settings.work_end_time or not settings.company_address:
        return ""
    if leave_plan.weekend_only or leave_plan.has(session.start.date(), "PM"):
        return ""
    if session.start.weekday() >= 5 or session.start.time() < settings.work_end_time:
        return ""
    depart_at = dt.datetime.combine(session.start.date(), settings.work_end_time)
    metric = best_commute_metric(matrix.get(settings.company_label, session.cinema, depart_at))
    minutes = company_commute_minutes(metric, settings)
    arrival = depart_at + dt.timedelta(minutes=minutes + settings.travel_buffer_minutes)
    spare = int((session.start - arrival).total_seconds() // 60)
    mode = mode_label(metric.mode) if metric else "通勤"
    parts = [f"下班出发 · {mode} {format_minutes(minutes)}"]
    if metric and compact_source_label(metric.source):
        parts.append(compact_source_label(metric.source))
    parts.append(f"剩余缓冲 {format_minutes(max(0, spare))}")
    return " · ".join(parts)


def row_risk_badges(
    result: ScheduleResult,
    index: int,
    transition: TravelDecision | None,
    leave_note: str,
    matrix: TravelMatrix,
    settings: Settings,
) -> str:
    session = result.selected[index].session
    labels: list[str] = []
    labels.extend(session_flags(session))
    labels.extend(session_meal_notes(session))
    transition_text = schedule_transition_text(session, transition, result.leave_plan, matrix, settings)
    if "未核实路线" in transition_text or "未核实路线" in leave_note:
        labels.append("未核实路线")
    if transition and transition.gap_minutes and transition.required_minutes:
        spare = transition.gap_minutes - transition.required_minutes
        if 0 <= spare <= 10:
            labels.append("赶路紧张")
    meal_text = transition.meal_note if transition else ""
    if "自带干粮" in meal_text or "不足" in meal_text:
        labels.append("自带干粮")
    elif "只够简餐" in meal_text:
        labels.append("只够简餐")
    if leave_note:
        if "下午请假" in leave_note:
            labels.append("下午请假")
        elif "上午请假" in leave_note:
            labels.append("上午请假")
        elif "全天请假" in leave_note:
            labels.append("全天请假")
    unique = []
    for label in labels:
        if label and label not in unique:
            unique.append(label)
    return "".join(badge_html(label) for label in unique)


def transport_drawer_detail_html(
    result: ScheduleResult,
    index: int,
    transition: TravelDecision | None,
    leave_note: str,
    matrix: TravelMatrix,
    settings: Settings,
) -> str:
    candidate = result.selected[index]
    session = candidate.session
    transition_text = schedule_transition_text(session, transition, result.leave_plan, matrix, settings)
    sections: list[str] = []
    has_route_summary = bool(transition_text and transition_text != "当天第一场")
    if transition and transition.mode == "next-day" and transition_text == transition.note:
        has_route_summary = False
    if has_route_summary:
        sections.append(
            "<section class='drawer-section'><h3>交通摘要</h3>"
            f"<p>{html.escape(transition_text)}</p>"
            f"{route_steps_html(transition.steps if transition else ())}</section>"
        )
    if leave_note:
        sections.append(
            "<section class='drawer-section'><h3>请假边界</h3>"
            f"<p>{html.escape(leave_note)}</p></section>"
        )
    if transition and transition.meal_note:
        sections.append(
            "<section class='drawer-section'><h3>餐饮判断</h3>"
            f"<p>{html.escape(transition.meal_note)}</p></section>"
        )
    row_routes = row_unverified_routes(result, index, transition, matrix, settings)
    if row_routes:
        hints = "".join(
            "<div class='copy-block'>"
            f"{html.escape(manual_fill_hint(route.from_cinema, route.to_cinema, route.mode))}"
            "</div>"
            for route in row_routes
        )
        sections.append(
            "<section class='drawer-section'><h3>手工表补录提示</h3>"
            "<p class='muted'>下面内容可直接照着填到手工交通 Excel。</p>"
            f"{hints}</section>"
        )
    if not sections:
        return ""
    flags = session_flags(session) + session_meal_notes(session)
    if flags:
        sections.append(
            "<section class='drawer-section'><h3>场次提醒</h3>"
            f"<p>{''.join(badge_html(flag) for flag in flags)}</p></section>"
        )
    header = (
        "<div class='drawer-stack'>"
        "<section class='drawer-section'>"
        f"<h3>{html.escape(session.title_cn)}</h3>"
        f"<p class='muted'>{session.start.strftime('%m-%d %H:%M')} - {(session.end or session.start).strftime('%H:%M')} · "
        f"{html.escape(session.cinema)} · {html.escape(session.hall)}</p>"
        "</section>"
    )
    return header + "".join(sections) + "</div>"


def route_steps_html(steps: tuple[RouteStep, ...]) -> str:
    if not steps:
        return ""
    items = []
    for step in steps:
        title = step.line_name or mode_label(step.mode)
        stop = f"{step.from_stop} → {step.to_stop}" if step.from_stop or step.to_stop else step.instruction
        duration = format_minutes(step.minutes) if step.minutes else ""
        distance = f"{step.distance_km:.1f} km" if step.distance_km is not None else ""
        meta = " · ".join(part for part in [stop, duration, distance] if part)
        items.append(
            "<li>"
            f"<div class='route-step-main'>{html.escape(title)}</div>"
            f"<div class='route-step-meta'>{html.escape(meta)}</div>"
            "</li>"
        )
    return f"<ol class='route-steps'>{''.join(items)}</ol>"


def row_unverified_routes(
    result: ScheduleResult,
    index: int,
    transition: TravelDecision | None,
    matrix: TravelMatrix,
    settings: Settings,
) -> list[UnverifiedRoute]:
    session = result.selected[index].session
    routes: list[UnverifiedRoute] = []
    if index > 0 and transition and transition.source == "fallback-estimate":
        previous = result.selected[index - 1].session
        if previous.end is not None:
            routes.append(
                make_unverified_route(
                    "场间换影院",
                    previous.cinema,
                    session.cinema,
                    previous.end,
                    session.start,
                    transition.mode,
                    transition.minutes,
                    settings,
                )
            )
    work_route = work_evening_unverified_route(session, result.leave_plan, matrix, settings)
    if work_route and (transition is None or transition.mode == "next-day"):
        routes.append(work_route)
    leave_route = leave_unverified_route(result, index, matrix, settings)
    if leave_route:
        routes.append(leave_route)
    return dedupe_unverified_routes(routes)


def dedupe_unverified_routes(routes: list[UnverifiedRoute]) -> list[UnverifiedRoute]:
    seen: set[tuple[str, str, str, str, str]] = set()
    unique: list[UnverifiedRoute] = []
    for route in routes:
        key = route.context, route.from_cinema, route.to_cinema, route.depart_at.isoformat(), route.mode
        if key not in seen:
            seen.add(key)
            unique.append(route)
    return unique


def unverified_route_sort_key(route: UnverifiedRoute) -> tuple[int, int, str]:
    priority = {
        "下班后从公司出发": 0,
        "下午请假从公司出发": 1,
        "上午请假结束后回公司": 2,
        "场间换影院": 3,
    }.get(route.context, 4)
    return priority, route.spare_minutes, route.depart_at.isoformat()


def unverified_routes_cards_html(result: ScheduleResult, matrix: TravelMatrix, settings: Settings) -> str:
    routes = sorted(unverified_routes_for_result(result, matrix, settings), key=unverified_route_sort_key)
    if not routes:
        return ""
    cards = []
    for route in routes:
        cards.append(
            "<article class='route-task'>"
            "<div class='route-task-top'>"
            f"<div><div class='route-task-title'>{html.escape(route.from_cinema)} → {html.escape(route.to_cinema)}</div>"
            f"<div class='muted'>{html.escape(route.context)}</div></div>"
            f"{badge_html('未核实路线', 'warn')}"
            "</div>"
            "<dl class='route-task-meta'>"
            f"<div><dt>出发</dt><dd>{html.escape(format_dt(route.depart_at))}</dd></div>"
            f"<div><dt>目标</dt><dd>{html.escape(format_dt(route.target_at))}</dd></div>"
            f"<div><dt>估算</dt><dd>{html.escape(mode_label(route.mode))} {format_minutes(route.minutes)}</dd></div>"
            f"<div><dt>剩余缓冲</dt><dd>{format_minutes(route.spare_minutes)}</dd></div>"
            "</dl>"
            "<div class='copy-block'>"
            f"{html.escape(manual_fill_hint(route.from_cinema, route.to_cinema, route.mode))}"
            "</div>"
            "</article>"
        )
    return (
        "<div class='panel-header route-task-header'><div><h3>未核实路线待办</h3>"
        "<p class='panel-description'>优先补这些路线；补到手工交通表后会覆盖默认估算。</p></div></div>"
        f"<div class='route-task-list'>{''.join(cards)}</div>"
    )


def schedule_leave_boundary_text(
    result: ScheduleResult,
    index: int,
    matrix: TravelMatrix,
    settings: Settings,
) -> str:
    session = result.selected[index].session
    day = session.start.date()
    has_am = result.leave_plan.has(day, "AM")
    has_pm = result.leave_plan.has(day, "PM")
    if not has_am and not has_pm:
        return ""
    if has_am and has_pm:
        return "全天请假"
    if has_pm:
        return leave_boundary_note(session, result.leave_plan, matrix, settings) if index == first_pm_session_index(result, day, settings) else ""
    if has_am:
        return leave_boundary_note(session, result.leave_plan, matrix, settings) if index == last_am_session_index(result, day, settings) else ""
    return ""


def first_pm_session_index(result: ScheduleResult, day: dt.date, settings: Settings) -> int | None:
    for index, candidate in enumerate(result.selected):
        session = candidate.session
        if session.start.date() == day and settings.pm_leave_start and session.start.time() >= settings.pm_leave_start:
            return index
    return None


def last_am_session_index(result: ScheduleResult, day: dt.date, settings: Settings) -> int | None:
    found: int | None = None
    for index, candidate in enumerate(result.selected):
        session = candidate.session
        if session.start.date() == day and settings.am_leave_end and session.start.time() < settings.am_leave_end:
            found = index
    return found


def route_stats_html(
    route_stats: RouteFetchStats | None,
    results: list[ScheduleResult],
    matrix: TravelMatrix,
    settings: Settings,
) -> str:
    unverified_count = len(unique_unverified_routes(results, matrix, settings))
    if not route_stats:
        return (
            "<div class='route-stat-grid'>"
            f"<div class='route-stat'><span>路线 API</span><strong>未启用</strong></div>"
            f"<div class='route-stat'><span>报告未核实路线</span><strong>{unverified_count}</strong></div>"
            "</div>"
        )
    return (
        "<div class='route-stat-grid'>"
        f"<div class='route-stat'><span>候选路线组</span><strong>{route_stats.route_groups}</strong></div>"
        f"<div class='route-stat'><span>真实新请求</span><strong>{route_stats.new_requests}</strong></div>"
        f"<div class='route-stat'><span>缓存命中</span><strong>{route_stats.cache_hits}</strong></div>"
        f"<div class='route-stat'><span>跳过/缺坐标</span><strong>{route_stats.skipped_requests}</strong></div>"
        f"<div class='route-stat'><span>保留手工路线</span><strong>{route_stats.manual_preserved}</strong></div>"
        f"<div class='route-stat'><span>报告未核实路线</span><strong>{unverified_count}</strong></div>"
        "</div>"
    )


def render_conservative_diff(
    results: list[ScheduleResult],
    wishlist: list[WishlistItem],
    matrix: TravelMatrix,
    settings: Settings,
) -> list[str]:
    primary_candidates = [result for result in results if not result.name.startswith("保守方案")]
    conservative = next((result for result in results if result.name.startswith("保守方案")), None)
    if not primary_candidates or conservative is None:
        return []
    primary = max(primary_candidates, key=schedule_rank)
    extra_indices = primary.covered_indices - conservative.covered_indices
    if not extra_indices and primary.covered_count == conservative.covered_count:
        return []
    parts = [
        "<section class='panel'>",
        "<div class='panel-header'><div><h2>保守方案差异</h2>"
        "<p class='panel-description'>这里展示主推荐依赖未核实路线后多覆盖的影片。</p></div></div>",
    ]
    if extra_indices:
        titles = "、".join(wishlist[index].title for index in sorted(extra_indices))
        parts.append(f"<p class='warn'>主推荐比保守方案多覆盖：{html.escape(titles)}</p>")
    trigger_routes = unverified_routes_for_result(primary, matrix, settings)
    if trigger_routes:
        parts.append("<p class='muted'>这些差异通常来自以下未核实路线，建议优先人工确认：</p><ul class='warning-list'>")
        for route in trigger_routes:
            parts.append(
                f"<li>{html.escape(route.from_cinema)} → {html.escape(route.to_cinema)}，"
                f"{html.escape(format_dt(route.depart_at))} 出发，目标 {html.escape(format_dt(route.target_at))}；"
                f"{html.escape(manual_fill_hint(route.from_cinema, route.to_cinema, route.mode))}</li>"
            )
        parts.append("</ul>")
    parts.append("</section>")
    return parts


def unique_unverified_routes(
    results: list[ScheduleResult],
    matrix: TravelMatrix,
    settings: Settings,
) -> list[UnverifiedRoute]:
    seen: set[tuple[str, str, str, str]] = set()
    routes: list[UnverifiedRoute] = []
    for result in results:
        for route in unverified_routes_for_result(result, matrix, settings):
            key = route.from_cinema, route.to_cinema, route.depart_at.isoformat(), route.mode
            if key not in seen:
                seen.add(key)
                routes.append(route)
    return routes


def unverified_routes_for_result(
    result: ScheduleResult,
    matrix: TravelMatrix,
    settings: Settings,
) -> list[UnverifiedRoute]:
    routes: list[UnverifiedRoute] = []
    for index, candidate in enumerate(result.selected):
        session = candidate.session
        transition = result.transitions[index] if index < len(result.transitions) else None
        if index > 0 and transition and transition.source == "fallback-estimate":
            previous = result.selected[index - 1].session
            if previous.end is not None:
                routes.append(
                    make_unverified_route(
                        "场间换影院",
                        previous.cinema,
                        session.cinema,
                        previous.end,
                        session.start,
                        transition.mode,
                        transition.minutes,
                        settings,
                    )
                )

        work_route = work_evening_unverified_route(session, result.leave_plan, matrix, settings)
        if work_route and (transition is None or transition.mode == "next-day"):
            routes.append(work_route)

        leave_route = leave_unverified_route(result, index, matrix, settings)
        if leave_route:
            routes.append(leave_route)

    seen: set[tuple[str, str, str, str, str]] = set()
    unique: list[UnverifiedRoute] = []
    for route in routes:
        key = route.context, route.from_cinema, route.to_cinema, route.depart_at.isoformat(), route.mode
        if key not in seen:
            seen.add(key)
            unique.append(route)
    return unique


def work_evening_unverified_route(
    session: FilmSession,
    leave_plan: LeavePlan,
    matrix: TravelMatrix,
    settings: Settings,
) -> UnverifiedRoute | None:
    if not settings.work_end_time or not settings.company_address:
        return None
    if leave_plan.weekend_only or leave_plan.has(session.start.date(), "PM"):
        return None
    if session.start.weekday() >= 5 or session.start.time() < settings.work_end_time:
        return None
    depart_at = dt.datetime.combine(session.start.date(), settings.work_end_time)
    metric = best_commute_metric(matrix.get(settings.company_label, session.cinema, depart_at))
    if not is_fallback_metric(metric):
        return None
    return make_unverified_route("下班后从公司出发", settings.company_label, session.cinema, depart_at, session.start, metric.mode, company_commute_minutes(metric, settings), settings)


def leave_unverified_route(
    result: ScheduleResult,
    index: int,
    matrix: TravelMatrix,
    settings: Settings,
) -> UnverifiedRoute | None:
    session = result.selected[index].session
    day = session.start.date()
    if result.leave_plan.has(day, "PM") and index == first_pm_session_index(result, day, settings) and settings.pm_leave_start:
        depart_at = dt.datetime.combine(day, settings.pm_leave_start)
        metric = best_commute_metric(matrix.get(settings.company_label, session.cinema, depart_at))
        if is_fallback_metric(metric):
            return make_unverified_route("下午请假从公司出发", settings.company_label, session.cinema, depart_at, session.start, metric.mode, company_commute_minutes(metric, settings), settings)
    if result.leave_plan.has(day, "AM") and index == last_am_session_index(result, day, settings) and settings.am_leave_end and session.end:
        target_at = dt.datetime.combine(day, settings.am_leave_end)
        metric = best_commute_metric(matrix.get(session.cinema, settings.company_label, session.end))
        if is_fallback_metric(metric):
            return make_unverified_route("上午请假结束后回公司", session.cinema, settings.company_label, session.end, target_at, metric.mode, company_commute_minutes(metric, settings), settings)
    return None


def make_unverified_route(
    context: str,
    from_cinema: str,
    to_cinema: str,
    depart_at: dt.datetime,
    target_at: dt.datetime,
    mode: str,
    minutes: int,
    settings: Settings,
) -> UnverifiedRoute:
    gap = int((target_at - depart_at).total_seconds() // 60)
    spare = max(0, gap - minutes - settings.travel_buffer_minutes)
    return UnverifiedRoute(context, from_cinema, to_cinema, depart_at, target_at, mode, minutes, spare)


def manual_fill_hint(from_cinema: str, to_cinema: str, mode: str) -> str:
    column = {
        "transit": "公共交通分钟",
        "taxi": "打车分钟",
        "bike": "骑行分钟",
        "walking": "步行分钟",
    }.get(mode, "公共交通分钟")
    return f"出发影院={from_cinema}，到达影院={to_cinema}，{column}=？，路线明细=？"


def schedule_transition_text(
    session: FilmSession,
    transition: TravelDecision | None,
    leave_plan: LeavePlan,
    matrix: TravelMatrix,
    settings: Settings,
) -> str:
    work_note = work_evening_commute_note(session, leave_plan, matrix, settings)
    if work_note and (transition is None or transition.mode == "next-day"):
        return work_note
    return "当天第一场" if transition is None else describe_transition(transition)


def work_evening_commute_note(
    session: FilmSession,
    leave_plan: LeavePlan,
    matrix: TravelMatrix,
    settings: Settings,
) -> str:
    if not settings.work_end_time or not settings.company_address:
        return ""
    if leave_plan.weekend_only or leave_plan.has(session.start.date(), "PM"):
        return ""
    if session.start.weekday() >= 5 or session.start.time() < settings.work_end_time:
        return ""
    depart_at = dt.datetime.combine(session.start.date(), settings.work_end_time)
    metric = best_commute_metric(matrix.get(settings.company_label, session.cinema, depart_at))
    minutes = company_commute_minutes(metric, settings)
    arrival = depart_at + dt.timedelta(minutes=minutes + settings.travel_buffer_minutes)
    if metric and metric.source == "fallback-estimate":
        note = (
            f"下班后从公司出发，未核实路线，使用默认估算 {format_minutes(minutes)}，"
            f"目标时间 {session.start.strftime('%H:%M')}；{manual_fill_hint(settings.company_label, session.cinema, metric.mode)}"
        )
    else:
        note = describe_leave_commute("下班后从公司出发", metric, session.start.time())
    status = "可赶上" if arrival <= session.start else "赶不上"
    return f"{note}；含缓冲预计到达 {arrival.strftime('%H:%M')}，{status}"


def describe_transition(transition: TravelDecision) -> str:
    if transition.mode == "next-day":
        return transition.note
    distance = f"，约 {transition.distance_km:.1f} km" if transition.distance_km is not None else ""
    meal = f"；{transition.meal_note}" if transition.meal_note else ""
    detail = f"；路线：{transition.detail}" if transition.detail else ""
    warning = f"；注意：{transition.source_warning}" if transition.source_warning else ""
    return (
        f"{mode_label(transition.mode)} {format_minutes(transition.minutes)}{distance}"
        f"；间隔 {format_minutes(transition.gap_minutes)}，需 {format_minutes(transition.required_minutes)}"
        f"；{transition.note}（{source_label(transition.source)}）{detail}{warning}{meal}"
    )


def leave_boundary_note(
    session: FilmSession,
    leave_plan: LeavePlan,
    matrix: TravelMatrix,
    settings: Settings,
) -> str:
    day = session.start.date()
    has_am = leave_plan.has(day, "AM")
    has_pm = leave_plan.has(day, "PM")
    if not has_am and not has_pm:
        return ""
    if has_am and has_pm:
        return "全天请假"
    if not settings.company_address:
        return "请假配置缺少公司地址，已禁用"
    if has_am and settings.am_leave_end and session.end is not None:
        metric = best_commute_metric(matrix.get(session.cinema, settings.company_label, session.end))
        return describe_leave_commute("上午请假：结束后回公司", metric, settings.am_leave_end)
    if has_pm and settings.pm_leave_start:
        depart_at = dt.datetime.combine(day, settings.pm_leave_start)
        metric = best_commute_metric(matrix.get(settings.company_label, session.cinema, depart_at))
        return describe_leave_commute("下午请假：从公司出发", metric, session.start.time())
    return ""


def describe_leave_commute(prefix: str, metric: TravelMetric | None, target_time: dt.time) -> str:
    if not metric:
        return f"{prefix}，缺少通勤数据，目标时间 {target_time.strftime('%H:%M')}"
    if metric.source == "fallback-estimate":
        return (
            f"{prefix}，未核实路线，使用默认估算 {format_minutes(metric.minutes)}，"
            f"目标时间 {target_time.strftime('%H:%M')}；注意：{metric.source_warning}"
        )
    detail = f"；路线：{metric.detail}" if metric.detail else ""
    warning = f"；注意：{metric.source_warning}" if metric.source_warning else ""
    return (
        f"{prefix}，{mode_label(metric.mode)} {format_minutes(metric.minutes)}"
        f"，目标时间 {target_time.strftime('%H:%M')}（{source_label(metric.source)}）{detail}{warning}"
    )


def source_label(source: str) -> str:
    return {
        "fallback-estimate": "未核实路线，使用默认估算",
        "amap": "高德",
        "amap-cache": "高德缓存",
        "manual": "手工交通表",
        "same-cinema": "同影院",
        "next-day": "跨日",
    }.get(source, source)


def session_flags(session: FilmSession) -> list[str]:
    flags = []
    if session.meet_greet:
        flags.append("见面会")
    if session.is_late_start:
        flags.append("午夜场")
    if session.is_overnight:
        flags.append("通宵/跨日")
    if session.is_long:
        flags.append("超长场")
    return flags


def write_xlsx_report(
    path: Path,
    stats: WorkbookStats,
    wishlist: list[WishlistItem],
    results: list[ScheduleResult],
    warnings: list[str],
    matrix: TravelMatrix,
    settings: Settings,
    route_stats: RouteFetchStats | None = None,
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = openpyxl.Workbook()
    summary = workbook.active
    summary.title = "Summary"
    summary.append(["metric", "value"])
    for key, value in [
        ("total_sessions", stats.total_sessions),
        ("valid_sessions", stats.valid_sessions),
        ("invalid_sessions", stats.invalid_sessions),
        ("unique_films", stats.unique_films),
        ("unique_cinemas", stats.unique_cinemas),
        ("date_range", stats.date_range),
        ("route_groups", route_stats.route_groups if route_stats else 0),
        ("route_new_requests", route_stats.new_requests if route_stats else 0),
        ("route_cache_hits", route_stats.cache_hits if route_stats else 0),
        ("route_skipped_requests", route_stats.skipped_requests if route_stats else 0),
        ("unverified_routes", len(unique_unverified_routes(results, matrix, settings))),
    ]:
        summary.append([key, value])
    summary.append([])
    summary.append(["scenario", "leave", "covered", "total", "priority_score", "travel_minutes", "cinema_changes"])
    for result in results:
        summary.append(
            [
                result.name,
                result.leave_plan.label(),
                result.covered_count,
                len(wishlist),
                result.priority_score,
                result.travel_minutes,
                result.cinema_changes,
            ]
        )

    for index, result in enumerate(results, start=1):
        sheet = workbook.create_sheet(safe_sheet_name(f"Plan{index}"))
        sheet.append(
            [
                "order",
                "start",
                "end",
                "title_cn",
                "title_en",
                "priority",
                "cinema",
                "hall",
                "transition",
                "leave_boundary",
                "flags",
            ]
        )
        for order, candidate in enumerate(result.selected, start=1):
            session = candidate.session
            transition = result.transitions[order - 1] if order - 1 < len(result.transitions) else None
            sheet.append(
                [
                    order,
                    format_dt(session.start),
                    format_dt(session.end or session.start),
                    session.title_cn,
                    session.title_en,
                    candidate.item.priority,
                    session.cinema,
                    session.hall,
                    schedule_transition_text(session, transition, result.leave_plan, matrix, settings),
                    schedule_leave_boundary_text(result, order - 1, matrix, settings),
                    "；".join(session_flags(session) + session_meal_notes(session)),
                ]
            )
        sheet.append([])
        sheet.append(["missed"])
        for item_index in sorted(result.missed_indices):
            sheet.append([wishlist[item_index].title])
        unverified = unverified_routes_for_result(result, matrix, settings)
        if unverified:
            sheet.append([])
            sheet.append(["unverified_route", "from", "to", "depart", "target", "mode", "minutes", "spare_minutes", "manual_hint"])
            for route in unverified:
                sheet.append(
                    [
                        route.context,
                        route.from_cinema,
                        route.to_cinema,
                        format_dt(route.depart_at),
                        format_dt(route.target_at),
                        route.mode,
                        route.minutes,
                        route.spare_minutes,
                        manual_fill_hint(route.from_cinema, route.to_cinema, route.mode),
                    ]
                )

    warning_sheet = workbook.create_sheet("Warnings")
    warning_sheet.append(["warning"])
    for warning in stats.warnings + warnings:
        warning_sheet.append([warning])

    workbook.save(path)


def safe_sheet_name(value: str) -> str:
    return re.sub(r"[\[\]*?:/\\]", "_", value)[:31]


def write_unmatched_csv(path: Path, wishlist: list[WishlistItem], results: list[ScheduleResult]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    if not results:
        return
    best = max(results, key=schedule_rank)
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["title", "priority", "reason"])
        for item_index in sorted(best.missed_indices):
            writer.writerow([wishlist[item_index].title, wishlist[item_index].priority, "未进入推荐方案"])


def load_env_file(path: Path) -> dict[str, str]:
    if not path.exists():
        return {}
    values: dict[str, str] = {}
    for raw_line in path.read_text(encoding="utf-8-sig").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip()
        if not key:
            continue
        if len(value) >= 2 and value[0] == value[-1] and value[0] in {"'", '"'}:
            value = value[1:-1]
        values[key] = value
    return values


def env_value(env_file: dict[str, str], key: str, default: str = "") -> str:
    return os.environ.get(key, env_file.get(key, default))


def env_has(env_file: dict[str, str], key: str) -> bool:
    return key in os.environ or key in env_file


def env_int(env_file: dict[str, str], key: str, default: int) -> int:
    value = env_value(env_file, key, "")
    if value == "":
        return default
    return int(value)


def resolve_work_end_time(args: argparse.Namespace, env_file: dict[str, str]) -> tuple[dt.time | None, list[str]]:
    warnings: list[str] = []
    if args.work_end_time:
        return args.work_end_time, warnings
    if args.weekday_evening_start:
        warnings.append("--weekday-evening-start 已兼容为下班出发时间；建议改用 --work-end-time。")
        return args.weekday_evening_start, warnings

    work_end_value = env_value(env_file, "WORK_END_TIME", "").strip()
    if work_end_value:
        return parse_optional_hhmm(work_end_value), warnings

    legacy_value = env_value(env_file, "WEEKDAY_EVENING_START", "").strip()
    if legacy_value:
        warnings.append("WEEKDAY_EVENING_START 已兼容为下班出发时间；建议改用 WORK_END_TIME。")
        return parse_optional_hhmm(legacy_value), warnings

    if env_has(env_file, "WORK_END_TIME") or env_has(env_file, "WEEKDAY_EVENING_START"):
        return None, warnings
    return None, warnings


def main(argv: list[str] | None = None) -> int:
    env_file = load_env_file(Path(".env"))
    parser = argparse.ArgumentParser(description="Generate a film festival itinerary report.")
    parser.add_argument("--schedule-xlsx", required=True, type=Path, help="Official schedule workbook path.")
    parser.add_argument("--wishlist", required=True, type=Path, help="Wishlist CSV/XLSX path.")
    parser.add_argument("--year", required=True, type=int, help="Festival year, because the workbook only has month/day.")
    parser.add_argument("--output-dir", type=Path, default=Path(env_value(env_file, "OUTPUT_DIR", "reports")))
    parser.add_argument("--manual-travel", "--manual-travel-csv", dest="manual_travel", type=Path, default=None)
    parser.add_argument(
        "--work-end-time",
        type=parse_optional_hhmm,
        default=None,
        help="Workday departure time from company, for example 17:30.",
    )
    parser.add_argument(
        "--weekday-evening-start",
        type=parse_optional_hhmm,
        default=None,
        help="Deprecated. Kept as a compatibility alias for --work-end-time.",
    )
    parser.add_argument("--company-address", default=env_value(env_file, "COMPANY_ADDRESS", ""))
    parser.add_argument("--am-leave-end", type=parse_optional_hhmm, default=parse_optional_hhmm(env_value(env_file, "AM_LEAVE_END", "")))
    parser.add_argument("--pm-leave-start", type=parse_optional_hhmm, default=parse_optional_hhmm(env_value(env_file, "PM_LEAVE_START", "")))
    parser.add_argument("--meet-greet-extra-minutes", type=int, default=env_int(env_file, "MEET_GREET_EXTRA_MINUTES", 20))
    parser.add_argument("--meal-minutes", type=int, default=env_int(env_file, "MEAL_MINUTES", 45))
    parser.add_argument("--simple-meal-minutes", type=int, default=env_int(env_file, "SIMPLE_MEAL_MINUTES", 15))
    parser.add_argument("--fallback-transit-minutes", type=int, default=env_int(env_file, "FALLBACK_TRANSIT_MINUTES", 45))
    parser.add_argument("--fallback-taxi-minutes", type=int, default=env_int(env_file, "FALLBACK_TAXI_MINUTES", 30))
    parser.add_argument(
        "--fallback-company-commute-minutes",
        type=int,
        default=env_int(env_file, "FALLBACK_COMPANY_COMMUTE_MINUTES", 45),
    )
    parser.add_argument("--max-leave-days", type=float, default=float(env_value(env_file, "MAX_LEAVE_DAYS", "2.0")))
    parser.add_argument("--max-leave-combinations", type=int, default=env_int(env_file, "MAX_LEAVE_COMBINATIONS", 5000))
    parser.add_argument("--beam-size", type=int, default=env_int(env_file, "BEAM_SIZE", 4000))
    parser.add_argument("--blocked-window", action="append", type=parse_blocked_window, default=[])
    parser.add_argument(
        "--route-prefetch-mode",
        choices=("smart", "full", "none"),
        default=env_value(env_file, "ROUTE_PREFETCH_MODE", "smart"),
        help="Route prefetch strategy.",
    )
    parser.add_argument(
        "--route-time-bucket-minutes",
        type=int,
        default=env_int(env_file, "ROUTE_TIME_BUCKET_MINUTES", 15),
        help="Bucket nearby route departure times to reduce repeated transit requests.",
    )
    parser.add_argument("--amap-key", default=env_value(env_file, "AMAP_API_KEY", ""))
    parser.add_argument(
        "--use-amap",
        action="store_true",
        default=parse_env_bool(env_value(env_file, "USE_AMAP", ""), False),
        help="Call AMap APIs. Requires --amap-key or AMAP_API_KEY.",
    )
    parser.add_argument(
        "--route-api-limit",
        type=int,
        default=env_int(env_file, "ROUTE_API_LIMIT", 0),
        help="Safety cap for route API calls.",
    )
    args = parser.parse_args(argv)
    work_end_time, work_end_warnings = resolve_work_end_time(args, env_file)

    settings = Settings(
        festival_year=args.year,
        work_end_time=work_end_time,
        am_leave_end=args.am_leave_end,
        pm_leave_start=args.pm_leave_start,
        company_address=args.company_address.strip(),
        meet_greet_extra_minutes=args.meet_greet_extra_minutes,
        meal_minutes=args.meal_minutes,
        simple_meal_minutes=args.simple_meal_minutes,
        fallback_transit_minutes=args.fallback_transit_minutes,
        fallback_taxi_minutes=args.fallback_taxi_minutes,
        fallback_company_commute_minutes=args.fallback_company_commute_minutes,
        route_prefetch_mode=args.route_prefetch_mode,
        route_time_bucket_minutes=max(1, args.route_time_bucket_minutes),
        blocked_windows=tuple(args.blocked_window),
    )

    sessions, stats = load_schedule(args.schedule_xlsx, settings)
    wishlist = load_wishlist(args.wishlist)
    candidates, match_warnings, _ = build_candidates(sessions, wishlist)
    matrix = load_manual_travel_matrix(args.manual_travel, settings)

    config_warnings: list[str] = work_end_warnings
    if settings.work_end_time and not settings.company_address:
        config_warnings.append("已配置 WORK_END_TIME/--work-end-time，但未配置 COMPANY_ADDRESS/--company-address，工作日晚场已禁用。")
    if not settings.work_end_time:
        config_warnings.append("未配置 WORK_END_TIME，工作日晚场不会进入搜索。")
    if (settings.am_leave_end or settings.pm_leave_start) and not settings.company_address:
        config_warnings.append("已配置请假时间，但未配置 COMPANY_ADDRESS/--company-address，请假方案已禁用。")
    if not settings.am_leave_end:
        config_warnings.append("未配置 AM_LEAVE_END，上午半天请假不会进入搜索。")
    if not settings.pm_leave_start:
        config_warnings.append("未配置 PM_LEAVE_START，下午半天请假不会进入搜索。")

    api_warnings: list[str] = []
    route_stats: RouteFetchStats | None = None
    if args.use_amap:
        if not args.amap_key:
            api_warnings.append("已请求使用高德 API，但未提供 AMAP_API_KEY/--amap-key，已改用手工表或保守估算。")
        else:
            client = AmapClient(args.amap_key, args.output_dir / "amap_cache.json")
            route_warnings, route_stats = add_amap_routes(matrix, client, candidates, args.route_api_limit, settings)
            api_warnings.extend(route_warnings)

    results = run_all_scenarios(
        candidates,
        wishlist,
        sessions,
        matrix,
        settings,
        beam_size=args.beam_size,
        max_leave_days=args.max_leave_days,
        max_leave_combinations=args.max_leave_combinations,
    )

    warnings = match_warnings + config_warnings + api_warnings
    html_path = args.output_dir / "itinerary_report.html"
    xlsx_path = args.output_dir / "itinerary_report.xlsx"
    missed_path = args.output_dir / "missed_films.csv"
    write_html_report(html_path, stats, wishlist, results, warnings, settings, matrix, route_stats)
    write_xlsx_report(xlsx_path, stats, wishlist, results, warnings, matrix, settings, route_stats)
    write_unmatched_csv(missed_path, wishlist, results)

    print(f"HTML report: {html_path.resolve()}")
    print(f"Excel report: {xlsx_path.resolve()}")
    print(f"Missed films CSV: {missed_path.resolve()}")
    best = max(results, key=schedule_rank)
    print(f"Best scenario: {best.name}, covered {best.covered_count}/{len(wishlist)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
