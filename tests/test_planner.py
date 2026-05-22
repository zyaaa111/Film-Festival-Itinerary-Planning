import argparse
import csv
import datetime as dt
import os
import re
import tempfile
import unittest
from pathlib import Path

import openpyxl

from film_festival_planner import (
    AmapClient,
    Settings,
    add_amap_routes,
    build_candidates,
    env_value,
    is_session_available,
    load_env_file,
    load_manual_travel_matrix,
    load_schedule,
    load_wishlist,
    optimize_schedule,
    resolve_work_end_time,
    RouteFetchStats,
    run_all_scenarios,
    schedule_leave_boundary_text,
    schedule_transition_text,
    TravelMatrix,
    TravelMetric,
    LeavePlan,
    meal_gap_assessment,
    write_html_report,
)


HEADERS = [
    "单元",
    "中文片名",
    "英文片名",
    "导演",
    "制片国/地区",
    "时长",
    "日期",
    "放映时间",
    "影院",
    "影厅",
    "影院地址",
    "见面会",
]


def make_schedule(path: Path, rows: list[list[str]]) -> None:
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Export"
    sheet.append(["测试排片表"])
    sheet.append(HEADERS)
    for row in rows:
        sheet.append(row)
    workbook.save(path)


def make_wishlist(path: Path, titles: list[tuple[str, str, str, str]]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["title", "priority", "allow_late", "allow_overnight"])
        writer.writerows(titles)


def make_wishlist_xlsx(path: Path) -> None:
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "心愿片单"
    sheet.append(["片名", "优先级", "允许午夜场", "允许通宵场", "备注"])
    sheet.append(["片一", "必看", "否", "否", ""])
    sheet.append(["片二", "想看", "是", "是", ""])
    workbook.save(path)


def make_manual_travel_xlsx(path: Path) -> None:
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "手工交通时间"
    sheet.append(["出发影院", "到达影院", "公共交通分钟", "打车分钟", "骑行分钟", "步行分钟", "距离公里", "是否双向", "路线明细"])
    sheet.append(["影院A", "影院B", 25, 12, 18, "", 3.2, "是", "地铁1号线 → 步行到影院"])
    workbook.save(path)


class FakeAmapClient:
    def __init__(self, coords: dict[str, tuple[float, float]], minutes: dict[str, int], cached_modes: set[str] | None = None) -> None:
        self.coords = coords
        self.minutes = minutes
        self.cached_modes = cached_modes or set()
        self.calls: list[str] = []

    def geocode(self, cinema: str, address: str, city: str = "上海") -> tuple[float, float] | None:
        return self.coords.get(cinema)

    def has_route_cache(
        self,
        origin: tuple[float, float],
        destination: tuple[float, float],
        mode: str,
        depart_at: dt.datetime | None = None,
    ) -> bool:
        return mode in self.cached_modes

    def route_minutes(
        self,
        origin: tuple[float, float],
        destination: tuple[float, float],
        mode: str,
        city: str = "上海",
        depart_at: dt.datetime | None = None,
    ) -> TravelMetric | None:
        self.calls.append(mode)
        source = "amap-cache" if mode in self.cached_modes else "amap"
        return TravelMetric(mode, self.minutes[mode], 1.0, source, detail=f"{mode}路线")


class PlannerTests(unittest.TestCase):
    def test_load_schedule_marks_invalid_late_and_long(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            make_schedule(
                schedule_path,
                [
                    ["A", "普通片", "NORMAL", "", "", "100分钟", "6月14日", "10:00", "影院A", "1", "地址A", ""],
                    ["A", "午夜片", "LATE", "", "", "110分钟", "6月14日", "23:10", "影院A", "1", "地址A", ""],
                    ["A", "无时长", "BAD", "", "", "null分钟", "6月15日", "10:00", "影院A", "1", "地址A", ""],
                    ["A", "超长片", "LONG", "", "", "260分钟", "6月15日", "19:00", "影院A", "1", "地址A", ""],
                ],
            )

            sessions, stats = load_schedule(schedule_path, Settings(festival_year=2025))

            self.assertEqual(stats.total_sessions, 4)
            self.assertEqual(stats.valid_sessions, 3)
            self.assertEqual(stats.invalid_sessions, 1)
            self.assertTrue(next(s for s in sessions if s.title_cn == "午夜片").is_late_start)
            self.assertTrue(next(s for s in sessions if s.title_cn == "超长片").is_long)

    def test_optimizer_uses_travel_constraints(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            wishlist_path = Path(tmp) / "wishlist.csv"
            make_schedule(
                schedule_path,
                [
                    ["A", "片一", "ONE", "", "", "90分钟", "6月14日", "10:00", "影院A", "1", "地址A", ""],
                    ["A", "片二", "TWO", "", "", "90分钟", "6月14日", "12:00", "影院B", "1", "地址B", ""],
                    ["A", "片三", "THREE", "", "", "90分钟", "6月14日", "14:30", "影院B", "1", "地址B", ""],
                ],
            )
            make_wishlist(
                wishlist_path,
                [
                    ("片一", "must", "false", "false"),
                    ("片二", "want", "false", "false"),
                    ("片三", "want", "false", "false"),
                ],
            )
            settings = Settings(festival_year=2025, fallback_transit_minutes=90, fallback_taxi_minutes=90)
            sessions, _ = load_schedule(schedule_path, settings)
            wishlist = load_wishlist(wishlist_path)
            candidates, warnings, _ = build_candidates(sessions, wishlist)
            matrix = TravelMatrix(settings)
            matrix.add("影院A", "影院B", TravelMetric("transit", 80, 10, "manual"), bidirectional=True)

            plan = LeavePlan(name="仅周末", weekend_only=True, include_weekday_evenings=False)
            result = optimize_schedule(
                "test",
                candidates,
                len(wishlist),
                plan,
                lambda session: is_session_available(session, plan, settings),
                matrix,
                settings,
                beam_size=100,
            )

            selected_titles = [candidate.session.title_cn for candidate in result.selected]
            self.assertNotIn("片二", selected_titles)
            self.assertIn("片一", selected_titles)
            self.assertIn("片三", selected_titles)
            self.assertFalse(warnings)

    def test_half_day_leave_allows_weekday_morning(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            wishlist_path = Path(tmp) / "wishlist.csv"
            make_schedule(
                schedule_path,
                [
                    ["A", "早场片", "MORNING", "", "", "90分钟", "6月16日", "09:30", "影院A", "1", "地址A", ""],
                ],
            )
            make_wishlist(wishlist_path, [("早场片", "must", "false", "false")])
            settings = Settings(festival_year=2025, am_leave_end=dt.time(13, 0), company_address="公司地址")
            sessions, _ = load_schedule(schedule_path, settings)
            wishlist = load_wishlist(wishlist_path)
            candidates, _, _ = build_candidates(sessions, wishlist)
            matrix = TravelMatrix(settings)
            matrix.add("影院A", settings.company_label, TravelMetric("transit", 30, 5, "manual"), bidirectional=True)

            no_leave = LeavePlan(name="不请假")
            no_leave_result = optimize_schedule(
                "no leave",
                candidates,
                len(wishlist),
                no_leave,
                lambda session: is_session_available(session, no_leave, settings),
                matrix,
                settings,
                beam_size=50,
            )
            self.assertEqual(no_leave_result.covered_count, 0)

            am_leave = LeavePlan(name="AM", half_units=frozenset({(sessions[0].start.date(), "AM")}))
            am_result = optimize_schedule(
                "am leave",
                candidates,
                len(wishlist),
                am_leave,
                lambda session: is_session_available(session, am_leave, settings, matrix),
                matrix,
                settings,
                beam_size=50,
            )
            self.assertEqual(am_result.covered_count, 1)

    def test_half_day_leave_disabled_without_config(self) -> None:
        settings = Settings(festival_year=2025)
        matrix = TravelMatrix(settings)
        day = dt.date(2025, 6, 16)
        plan = LeavePlan(name="AM", half_units=frozenset({(day, "AM")}))
        self.assertFalse(settings.am_leave_end)
        self.assertFalse(settings.pm_leave_start)
        self.assertEqual(plan.cost_days, 0.5)

        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            make_schedule(
                schedule_path,
                [["A", "早场片", "MORNING", "", "", "90分钟", "6月16日", "09:30", "影院A", "1", "地址A", ""]],
            )
            sessions, _ = load_schedule(schedule_path, settings)
            self.assertFalse(is_session_available(sessions[0], plan, settings, matrix))

    def test_pm_leave_requires_company_to_cinema_commute(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            make_schedule(
                schedule_path,
                [
                    ["A", "下午片", "PM", "", "", "90分钟", "6月16日", "13:30", "影院A", "1", "地址A", ""],
                    ["A", "晚一点", "LATER", "", "", "90分钟", "6月16日", "14:30", "影院A", "1", "地址A", ""],
                ],
            )
            settings = Settings(festival_year=2025, pm_leave_start=dt.time(13, 0), company_address="公司地址")
            sessions, _ = load_schedule(schedule_path, settings)
            matrix = TravelMatrix(settings)
            matrix.add(settings.company_label, "影院A", TravelMetric("transit", 20, 5, "manual"), bidirectional=True)
            plan = LeavePlan(name="PM", half_units=frozenset({(sessions[0].start.date(), "PM")}))

            self.assertFalse(is_session_available(sessions[0], plan, settings, matrix))
            self.assertTrue(is_session_available(sessions[1], plan, settings, matrix))

    def test_work_evening_uses_work_end_commute(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            make_schedule(
                schedule_path,
                [
                    ["A", "六点半", "SIX THIRTY", "", "", "90分钟", "6月16日", "18:30", "影院A", "1", "地址A", ""],
                    ["A", "七点", "SEVEN", "", "", "90分钟", "6月16日", "19:00", "影院A", "1", "地址A", ""],
                ],
            )
            sessions, _ = load_schedule(schedule_path, Settings(festival_year=2025))
            plan = LeavePlan(name="不请假")

            early_settings = Settings(festival_year=2025, work_end_time=dt.time(17, 30), company_address="公司地址")
            early_matrix = TravelMatrix(early_settings)
            early_matrix.add(
                early_settings.company_label,
                "影院A",
                TravelMetric("transit", 40, 5, "manual", detail="地铁2号线"),
                depart_at=dt.datetime(2025, 6, 16, 17, 30),
            )
            self.assertTrue(is_session_available(sessions[0], plan, early_settings, early_matrix))

            late_settings = Settings(festival_year=2025, work_end_time=dt.time(18, 0), company_address="公司地址")
            late_matrix = TravelMatrix(late_settings)
            late_matrix.add(
                late_settings.company_label,
                "影院A",
                TravelMetric("transit", 40, 5, "manual", detail="地铁2号线"),
                depart_at=dt.datetime(2025, 6, 16, 18, 0),
            )
            self.assertFalse(is_session_available(sessions[0], plan, late_settings, late_matrix))
            self.assertTrue(is_session_available(sessions[1], plan, late_settings, late_matrix))

    def test_work_evening_disabled_without_work_end_or_company(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            make_schedule(
                schedule_path,
                [["A", "晚场片", "EVENING", "", "", "90分钟", "6月16日", "19:00", "影院A", "1", "地址A", ""]],
            )
            sessions, _ = load_schedule(schedule_path, Settings(festival_year=2025))
            plan = LeavePlan(name="不请假")

            no_work_end = Settings(festival_year=2025, company_address="公司地址")
            self.assertFalse(is_session_available(sessions[0], plan, no_work_end, TravelMatrix(no_work_end)))

            no_company = Settings(festival_year=2025, work_end_time=dt.time(17, 30))
            self.assertFalse(is_session_available(sessions[0], plan, no_company, TravelMatrix(no_company)))

    def test_legacy_weekday_evening_start_resolves_as_work_end_time(self) -> None:
        old_work_end = os.environ.pop("WORK_END_TIME", None)
        old_legacy = os.environ.pop("WEEKDAY_EVENING_START", None)
        try:
            args = argparse.Namespace(work_end_time=None, weekday_evening_start=None)
            value, warnings = resolve_work_end_time(args, {"WEEKDAY_EVENING_START": "18:15"})
            self.assertEqual(value, dt.time(18, 15))
            self.assertIn("WORK_END_TIME", warnings[0])

            args = argparse.Namespace(work_end_time=dt.time(17, 30), weekday_evening_start=dt.time(19, 0))
            value, warnings = resolve_work_end_time(args, {"WORK_END_TIME": "18:00"})
            self.assertEqual(value, dt.time(17, 30))
            self.assertFalse(warnings)
        finally:
            if old_work_end is not None:
                os.environ["WORK_END_TIME"] = old_work_end
            if old_legacy is not None:
                os.environ["WEEKDAY_EVENING_START"] = old_legacy

    def test_work_evening_report_shows_company_departure(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            make_schedule(
                schedule_path,
                [["A", "晚场片", "EVENING", "", "", "90分钟", "6月16日", "18:30", "影院A", "1", "地址A", ""]],
            )
            settings = Settings(festival_year=2025, work_end_time=dt.time(17, 30), company_address="公司地址")
            sessions, _ = load_schedule(schedule_path, settings)
            matrix = TravelMatrix(settings)
            matrix.add(
                settings.company_label,
                "影院A",
                TravelMetric("transit", 40, 5, "manual", detail="地铁2号线"),
                depart_at=dt.datetime(2025, 6, 16, 17, 30),
            )

            text = schedule_transition_text(sessions[0], None, LeavePlan(name="不请假"), matrix, settings)

            self.assertIn("下班后从公司出发", text)
            self.assertIn("地铁2号线", text)
            self.assertIn("18:25", text)

    def test_smart_route_prefetch_uses_distance_based_modes(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            wishlist_path = Path(tmp) / "wishlist.csv"
            make_schedule(
                schedule_path,
                [
                    ["A", "片一", "ONE", "", "", "60分钟", "6月14日", "10:00", "影院A", "1", "地址A", ""],
                    ["A", "片二", "TWO", "", "", "60分钟", "6月14日", "12:00", "影院B", "1", "地址B", ""],
                ],
            )
            make_wishlist(wishlist_path, [("片一", "must", "false", "false"), ("片二", "must", "false", "false")])
            settings = Settings(festival_year=2025, route_prefetch_mode="smart")
            sessions, _ = load_schedule(schedule_path, settings)
            wishlist = load_wishlist(wishlist_path)
            candidates, _, _ = build_candidates(sessions, wishlist)
            matrix = TravelMatrix(settings)
            client = FakeAmapClient(
                {"影院A": (121.0000, 31.0000), "影院B": (121.0085, 31.0000)},
                {"walking": 12, "bike": 5, "transit": 20, "taxi": 6},
            )

            _, stats = add_amap_routes(matrix, client, candidates, 10, settings)  # type: ignore[arg-type]

            self.assertEqual(client.calls, ["walking", "bike"])
            self.assertEqual(stats.new_requests, 2)
            self.assertNotIn("transit", matrix.get_existing("影院A", "影院B"))

    def test_smart_route_prefetch_uses_transit_then_taxi_only_when_tight(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            wishlist_path = Path(tmp) / "wishlist.csv"
            make_schedule(
                schedule_path,
                [
                    ["A", "片一", "ONE", "", "", "60分钟", "6月14日", "10:00", "影院A", "1", "地址A", ""],
                    ["A", "片二", "TWO", "", "", "60分钟", "6月14日", "11:45", "影院B", "1", "地址B", ""],
                ],
            )
            make_wishlist(wishlist_path, [("片一", "must", "false", "false"), ("片二", "must", "false", "false")])
            settings = Settings(festival_year=2025, route_prefetch_mode="smart")
            sessions, _ = load_schedule(schedule_path, settings)
            wishlist = load_wishlist(wishlist_path)
            candidates, _, _ = build_candidates(sessions, wishlist)
            matrix = TravelMatrix(settings)
            client = FakeAmapClient(
                {"影院A": (121.0000, 31.0000), "影院B": (121.0700, 31.0000)},
                {"transit": 60, "taxi": 20, "bike": 80, "walking": 120},
            )

            _, stats = add_amap_routes(matrix, client, candidates, 10, settings)  # type: ignore[arg-type]

            self.assertEqual(client.calls, ["transit", "taxi"])
            self.assertEqual(stats.new_requests, 2)
            self.assertIn("taxi", matrix.get_existing("影院A", "影院B", sessions[0].end))

    def test_route_limit_counts_new_requests_not_cache_hits(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            wishlist_path = Path(tmp) / "wishlist.csv"
            make_schedule(
                schedule_path,
                [
                    ["A", "片一", "ONE", "", "", "60分钟", "6月14日", "10:00", "影院A", "1", "地址A", ""],
                    ["A", "片二", "TWO", "", "", "60分钟", "6月14日", "12:00", "影院B", "1", "地址B", ""],
                ],
            )
            make_wishlist(wishlist_path, [("片一", "must", "false", "false"), ("片二", "must", "false", "false")])
            settings = Settings(festival_year=2025, route_prefetch_mode="smart")
            sessions, _ = load_schedule(schedule_path, settings)
            wishlist = load_wishlist(wishlist_path)
            candidates, _, _ = build_candidates(sessions, wishlist)
            matrix = TravelMatrix(settings)
            client = FakeAmapClient(
                {"影院A": (121.0000, 31.0000), "影院B": (121.0085, 31.0000)},
                {"walking": 12, "bike": 5},
                cached_modes={"walking"},
            )

            _, stats = add_amap_routes(matrix, client, candidates, 1, settings)  # type: ignore[arg-type]

            self.assertEqual(stats.cache_hits, 1)
            self.assertEqual(stats.new_requests, 1)
            self.assertEqual(client.calls, ["walking", "bike"])

    def test_route_limit_zero_still_uses_cached_routes(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            wishlist_path = Path(tmp) / "wishlist.csv"
            make_schedule(
                schedule_path,
                [
                    ["A", "片一", "ONE", "", "", "60分钟", "6月14日", "10:00", "影院A", "1", "地址A", ""],
                    ["A", "片二", "TWO", "", "", "60分钟", "6月14日", "12:00", "影院B", "1", "地址B", ""],
                ],
            )
            make_wishlist(wishlist_path, [("片一", "must", "false", "false"), ("片二", "must", "false", "false")])
            settings = Settings(festival_year=2025, route_prefetch_mode="smart")
            sessions, _ = load_schedule(schedule_path, settings)
            wishlist = load_wishlist(wishlist_path)
            candidates, _, _ = build_candidates(sessions, wishlist)
            matrix = TravelMatrix(settings)
            client = FakeAmapClient(
                {"影院A": (121.0000, 31.0000), "影院B": (121.0085, 31.0000)},
                {"walking": 12, "bike": 5},
                cached_modes={"walking"},
            )

            _, stats = add_amap_routes(matrix, client, candidates, 0, settings)  # type: ignore[arg-type]

            self.assertEqual(stats.cache_hits, 1)
            self.assertEqual(stats.new_requests, 0)
            self.assertEqual(client.calls, ["walking"])
            self.assertIn("walking", matrix.get_existing("影院A", "影院B", sessions[0].end))

    def test_conservative_result_excludes_unverified_transition(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            wishlist_path = Path(tmp) / "wishlist.csv"
            make_schedule(
                schedule_path,
                [
                    ["A", "片一", "ONE", "", "", "60分钟", "6月14日", "10:00", "影院A", "1", "地址A", ""],
                    ["A", "片二", "TWO", "", "", "60分钟", "6月14日", "12:00", "影院B", "1", "地址B", ""],
                ],
            )
            make_wishlist(wishlist_path, [("片一", "must", "false", "false"), ("片二", "must", "false", "false")])
            settings = Settings(festival_year=2025)
            sessions, _ = load_schedule(schedule_path, settings)
            wishlist = load_wishlist(wishlist_path)
            candidates, _, _ = build_candidates(sessions, wishlist)
            matrix = TravelMatrix(settings)

            results = run_all_scenarios(candidates, wishlist, sessions, matrix, settings, beam_size=50, max_leave_days=0, max_leave_combinations=10)
            primary = max([result for result in results if not result.name.startswith("保守方案")], key=lambda result: result.covered_count)
            conservative = next(result for result in results if result.name.startswith("保守方案"))

            self.assertEqual(primary.covered_count, 2)
            self.assertLess(conservative.covered_count, primary.covered_count)

    def test_leave_boundary_note_only_shows_for_boundary_session(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            schedule_path = Path(tmp) / "schedule.xlsx"
            wishlist_path = Path(tmp) / "wishlist.csv"
            make_schedule(
                schedule_path,
                [
                    ["A", "下午片", "PM", "", "", "60分钟", "6月16日", "13:30", "影院A", "1", "地址A", ""],
                    ["A", "晚场片", "EVENING", "", "", "60分钟", "6月16日", "15:30", "影院A", "1", "地址A", ""],
                ],
            )
            make_wishlist(wishlist_path, [("下午片", "must", "false", "false"), ("晚场片", "must", "false", "false")])
            settings = Settings(festival_year=2025, pm_leave_start=dt.time(13, 0), company_address="公司地址")
            sessions, _ = load_schedule(schedule_path, settings)
            wishlist = load_wishlist(wishlist_path)
            candidates, _, _ = build_candidates(sessions, wishlist)
            matrix = TravelMatrix(settings)
            matrix.add(settings.company_label, "影院A", TravelMetric("transit", 10, 2, "manual"), bidirectional=True)
            plan = LeavePlan(name="PM", half_units=frozenset({(sessions[0].start.date(), "PM")}))
            result = optimize_schedule(
                "pm",
                candidates,
                len(wishlist),
                plan,
                lambda session: is_session_available(session, plan, settings, matrix),
                matrix,
                settings,
                beam_size=50,
            )

            self.assertIn("下午请假", schedule_leave_boundary_text(result, 0, matrix, settings))
            self.assertEqual(schedule_leave_boundary_text(result, 1, matrix, settings), "")

    def test_parse_amap_transit_steps_chooses_fastest(self) -> None:
        data = {
            "status": "1",
            "route": {
                "distance": "12000",
                "transits": [
                    {
                        "duration": "3600",
                        "walking_distance": "800",
                        "segments": [
                            {"bus": {"buslines": [{"name": "慢线", "type": "公交线路", "duration": "3600"}]}}
                        ],
                    },
                    {
                        "duration": "1800",
                        "walking_distance": "600",
                        "segments": [
                            {"walking": {"duration": "300", "distance": "400", "steps": [{"instruction": "步行至地铁站"}]}},
                            {
                                "bus": {
                                    "buslines": [
                                        {
                                            "name": "地铁10号线",
                                            "type": "地铁线路",
                                            "departure_stop": {"name": "交通大学"},
                                            "arrival_stop": {"name": "南京东路"},
                                            "duration": "900",
                                            "distance": "7000",
                                        }
                                    ]
                                }
                            },
                            {"walking": {"duration": "240", "distance": "200", "steps": [{"instruction": "步行至影院"}]}},
                        ],
                    },
                ],
            },
        }

        metric = AmapClient._parse_route_response("transit", data)

        self.assertIsNotNone(metric)
        self.assertEqual(metric.minutes, 30)
        self.assertIn("地铁10号线", metric.detail)
        self.assertIn("交通大学→南京东路", metric.detail)
        self.assertEqual(metric.walking_distance_km, 0.6)

    def test_parse_amap_path_steps(self) -> None:
        data = {
            "status": "1",
            "route": {
                "paths": [
                    {
                        "duration": "600",
                        "distance": "1500",
                        "steps": [
                            {"instruction": "沿新华路步行200米", "duration": "120", "distance": "200"},
                            {"instruction": "右转进入番禺路", "duration": "180", "distance": "500"},
                        ],
                    }
                ]
            },
        }

        metric = AmapClient._parse_route_response("walking", data)

        self.assertIsNotNone(metric)
        self.assertEqual(metric.minutes, 10)
        self.assertEqual(metric.distance_km, 1.5)
        self.assertIn("沿新华路", metric.detail)

    def test_meal_gap_assessment_penalties(self) -> None:
        settings = Settings(festival_year=2025, meal_minutes=45, simple_meal_minutes=15)
        day = dt.date(2025, 6, 14)

        note, penalty = meal_gap_assessment(
            dt.datetime.combine(day, dt.time(11, 30)),
            dt.datetime.combine(day, dt.time(13, 0)),
            30,
            settings,
        )
        self.assertIn("可正常吃饭", note)
        self.assertEqual(penalty, 0)

        note, penalty = meal_gap_assessment(
            dt.datetime.combine(day, dt.time(11, 30)),
            dt.datetime.combine(day, dt.time(12, 15)),
            20,
            settings,
        )
        self.assertIn("只够简餐", note)
        self.assertEqual(penalty, 1)

        note, penalty = meal_gap_assessment(
            dt.datetime.combine(day, dt.time(11, 30)),
            dt.datetime.combine(day, dt.time(11, 40)),
            5,
            settings,
        )
        self.assertIn("自带干粮", note)
        self.assertEqual(penalty, 3)

    def test_load_wishlist_supports_chinese_xlsx_template(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            wishlist_path = Path(tmp) / "wishlist.xlsx"
            make_wishlist_xlsx(wishlist_path)

            wishlist = load_wishlist(wishlist_path)

            self.assertEqual([item.title for item in wishlist], ["片一", "片二"])
            self.assertEqual(wishlist[0].priority, "must")
            self.assertFalse(wishlist[0].allow_late)
            self.assertTrue(wishlist[1].allow_overnight)

    def test_manual_travel_supports_chinese_xlsx_template(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            travel_path = Path(tmp) / "manual_travel.xlsx"
            make_manual_travel_xlsx(travel_path)
            matrix = load_manual_travel_matrix(travel_path, Settings(festival_year=2025))

            forward = matrix.get("影院A", "影院B")
            reverse = matrix.get("影院B", "影院A")

            self.assertEqual(forward["transit"].minutes, 25)
            self.assertIn("地铁1号线", forward["transit"].detail)
            self.assertEqual(forward["taxi"].minutes, 12)
            self.assertEqual(forward["bike"].distance_km, 3.2)
            self.assertEqual(reverse["transit"].minutes, 25)

    def test_load_env_file_and_environment_override(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            env_path = Path(tmp) / ".env"
            env_path.write_text(
                "AMAP_API_KEY=from_file\nROUTE_API_LIMIT=50\nQUOTED='quoted value'\n",
                encoding="utf-8",
            )
            values = load_env_file(env_path)

            self.assertEqual(values["AMAP_API_KEY"], "from_file")
            self.assertEqual(values["QUOTED"], "quoted value")

            old_value = os.environ.get("AMAP_API_KEY")
            os.environ["AMAP_API_KEY"] = "from_env"
            try:
                self.assertEqual(env_value(values, "AMAP_API_KEY"), "from_env")
            finally:
                if old_value is None:
                    os.environ.pop("AMAP_API_KEY", None)
                else:
                    os.environ["AMAP_API_KEY"] = old_value

    def test_html_report_uses_dashboard_drawer_and_split_time(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            schedule_path = root / "schedule.xlsx"
            wishlist_path = root / "wishlist.csv"
            report_path = root / "report.html"
            make_schedule(
                schedule_path,
                [
                    ["A", "片一", "ONE", "", "", "60分钟", "6月14日", "10:00", "影院A", "1", "地址A", ""],
                    ["A", "片二", "TWO", "", "", "60分钟", "6月14日", "12:00", "影院B", "1", "地址B", ""],
                ],
            )
            make_wishlist(wishlist_path, [("片一", "must", "false", "false"), ("片二", "want", "false", "false")])
            settings = Settings(festival_year=2025)
            sessions, stats = load_schedule(schedule_path, settings)
            wishlist = load_wishlist(wishlist_path)
            candidates, warnings, _ = build_candidates(sessions, wishlist)
            matrix = TravelMatrix(settings)
            results = run_all_scenarios(
                candidates,
                wishlist,
                sessions,
                matrix,
                settings,
                beam_size=50,
                max_leave_days=0,
                max_leave_combinations=10,
            )

            write_html_report(
                report_path,
                stats,
                wishlist,
                results,
                warnings,
                settings,
                matrix,
                RouteFetchStats(route_groups=1, new_requests=0, cache_hits=0, skipped_requests=1, manual_preserved=0),
            )
            html_text = report_path.read_text(encoding="utf-8")

            self.assertIn("class='metric-card", html_text)
            self.assertIn("class='scenario-grid'", html_text)
            self.assertIn("id='report-top'", html_text)
            self.assertIn("id='scenario-summary'", html_text)
            self.assertIn("scroll-behavior:smooth", html_text)
            self.assertIn("跳到主推荐详情", html_text)
            self.assertIn("id='transport-drawer'", html_text)
            self.assertIn("openTransportDrawer", html_text)
            self.assertIn("class='drawer-detail-source'", html_text)
            self.assertIn("class='time-date'>06-14", html_text)
            self.assertIn("class='time-range'>12:00-13:00", html_text)
            self.assertIn("未核实路线", html_text)
            self.assertIn("未核实路线待办", html_text)
            self.assertIn("手工表补录提示", html_text)
            self.assertNotIn("openTransportDrawer('')", html_text)

            summary_links = re.findall(r"<a class='scenario-card-link' href='#(scenario-detail-[^']+)'", html_text)
            detail_ids = re.findall(r"<section class='panel' id='(scenario-detail-[^']+)'", html_text)
            self.assertGreaterEqual(len(summary_links), 2)
            self.assertEqual(summary_links, detail_ids)
            self.assertIn("href='#scenario-summary'>返回方案汇总", html_text)
            self.assertIn("上一方案", html_text)
            self.assertIn("下一方案", html_text)

    def test_html_report_does_not_create_empty_transport_drawer_button(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            schedule_path = root / "schedule.xlsx"
            wishlist_path = root / "wishlist.csv"
            report_path = root / "report.html"
            make_schedule(
                schedule_path,
                [["A", "片一", "ONE", "", "", "60分钟", "6月14日", "10:00", "影院A", "1", "地址A", ""]],
            )
            make_wishlist(wishlist_path, [("片一", "must", "false", "false")])
            settings = Settings(festival_year=2025)
            sessions, stats = load_schedule(schedule_path, settings)
            wishlist = load_wishlist(wishlist_path)
            candidates, warnings, _ = build_candidates(sessions, wishlist)
            matrix = TravelMatrix(settings)
            results = run_all_scenarios(
                candidates,
                wishlist,
                sessions,
                matrix,
                settings,
                beam_size=50,
                max_leave_days=0,
                max_leave_combinations=10,
            )

            write_html_report(report_path, stats, wishlist, results, warnings, settings, matrix)
            html_text = report_path.read_text(encoding="utf-8")

            self.assertNotIn("查看交通", html_text)
            self.assertNotIn("class='drawer-detail-source'", html_text)


if __name__ == "__main__":
    unittest.main()
