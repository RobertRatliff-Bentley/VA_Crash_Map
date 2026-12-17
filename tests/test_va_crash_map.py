"""Offline regressions: no MSPy imports, network requests or live DGN changes."""
import ast
import copy
import json
import math
import os
import pathlib
import struct
import tempfile
import types
import unittest
from unittest.mock import patch


def load_script():
    path = pathlib.Path(__file__).resolve().parent.parent / "src" / "VA_Crash_Map_MicroStation.py"
    tree = ast.parse(path.read_text(encoding="utf-8"))
    tree.body = [node for node in tree.body if not (
        isinstance(node, ast.ImportFrom) and (node.module or "").startswith("MSPy"))]
    module = types.ModuleType("crash_map_under_test")
    exec(compile(tree, str(path), "exec"), module.__dict__)
    return module


M = load_script()
SQUARE = [[0, 0], [10, 0], [10, 10], [0, 10], [0, 0]]


class HelpersTests(unittest.TestCase):
    def test_years_and_gaps(self):
        self.assertEqual(M.parse_years("all", [2020, 2022]), [2020, 2022])
        self.assertEqual(M.parse_years("2022,2020,2022"), [2020, 2022])
        for value in ("alligator", "2022-2020", "2020-2022-2024", "2020,", ""):
            with self.subTest(value=value), self.assertRaises(ValueError):
                M.parse_years(value)
        with self.assertRaisesRegex(ValueError, "2021"):
            M.parse_years("2020-2022", [2020, 2022])

    def test_options_reject_invalid_sizes_and_flags(self):
        for key, value in (("marker_ft", "nan"), ("marker_ft", 0), ("text_ft", -1),
                           ("text_ft", "inf"), ("table", "False")):
            with self.subTest(key=key, value=value), self.assertRaises(ValueError):
                M.validate_options(dict(county="Washington", road="700", **{key: value}), ".")

    def test_feet_options_and_legacy_meter_conversion(self):
        options = M.validate_options(dict(county="Washington", road="700", marker_ft=10, text_ft=20), ".")
        self.assertEqual(options["marker_ft"], 10)
        self.assertEqual(options["text_ft"], 20)
        legacy = M.validate_options(dict(county="Washington", road="700", marker_m=3.048, text_m=6.096), ".")
        self.assertAlmostEqual(legacy["marker_ft"], 10)
        self.assertAlmostEqual(legacy["text_ft"], 20)
        self.assertNotIn("marker_m", legacy)

    def test_intersection_label_option_is_boolean_and_enabled_by_default(self):
        options = dict(county="Washington", road="700")
        self.assertTrue(M.validate_options(dict(options), ".")["label_intersections"])
        self.assertFalse(M.validate_options(dict(options, label_intersections=False), ".")["label_intersections"])
        with self.assertRaisesRegex(ValueError, "label_intersections must be True or False"):
            M.validate_options(dict(options, label_intersections="False"), ".")

    def test_all_severity_markers_are_solid_circles(self):
        dgn = object.__new__(M.Dgn)
        dgn.circle = unittest.mock.Mock(return_value=123)
        for severity in M.SEV_ORDER:
            rgb = M.SEV_RGB[severity]
            self.assertEqual(dgn.marker(Point(), 10, 7, rgb), 123)
            self.assertEqual(dgn.circle.call_args.args[1:], (10, 7, rgb, 1, True))

    def test_document_keys(self):
        self.assertEqual(M.document_key(123, "current", 1), M.document_key(" 123 ", "history", 2))
        self.assertEqual(M.document_key(123.0, "current", 1), ("DOC", "123"))
        self.assertEqual(M.document_key("00123", "current", 1), ("DOC", "00123"))
        self.assertNotEqual(M.document_key(None, "current", 1), M.document_key(None, "history", 1))
        with self.assertRaises(RuntimeError):
            M.document_key(None, "current", None)

    def test_coordinate_validation(self):
        for x, y in ((None, 1), (1, None), (float("nan"), 1), (181, 1), (1, 91), ("bad", 1)):
            self.assertFalse(M.valid_xy(x, y))
        self.assertTrue(M.valid_xy(-80, 37))

    def test_crossing_segment_with_both_endpoints_outside(self):
        clipped = M.clip_paths_to_rings([[[-5, 5], [15, 5]]], [SQUARE])
        self.assertEqual(clipped, [[[0.0, 5.0], [10.0, 5.0]]])

    def test_hole_splits_segment_and_boundary_is_retained(self):
        hole = [[4, 4], [6, 4], [6, 6], [4, 6], [4, 4]]
        clipped = M.clip_paths_to_rings([[[-5, 5], [15, 5]]], [SQUARE, hole])
        self.assertEqual(clipped, [[[0.0, 5.0], [4.0, 5.0]], [[6.0, 5.0], [10.0, 5.0]]])
        self.assertEqual(M.clip_paths_to_rings([[[-5, 0], [15, 0]]], [SQUARE]),
                         [[[0.0, 0.0], [10.0, 0.0]]])
        self.assertEqual(M.clip_paths_to_rings([[[-5, -2], [15, -2]]], [SQUARE]), [])

    def test_collision_and_mile_marker_helpers(self):
        doms = {"L": {"COLLISION_TYPE": {"2": "2. Angle"}}}
        crash = lambda v, layer="L": {"layer": layer, "attrs": {"COLLISION_TYPE": v}}
        self.assertEqual(M.collision_type_label(crash("10. Deer")), "Deer")
        self.assertEqual(M.collision_type_label(crash(2.0), doms), "Angle")
        self.assertEqual(M.collision_type_label(crash("  ")), "Not reported")
        self.assertEqual(M.collision_type_label({"attrs": {}}), "Not reported")
        self.assertEqual(M.collision_type_counts([crash("1. Rear End"), crash("2"), crash("2. Angle"), crash(None)], doms),
                         [("Angle", 2), ("Not reported", 1), ("Rear End", 1)])
        main = [[[-5, 5, 0.0], [1, 5, 0.6], [9, 5, 1.4], [15, 5, 2.0]]]
        ramp = [[[2, 2, 0.0], [3, 2, 0.1]]]
        name, start, end = M.milepost_endpoints({"MAIN": main, "RAMP": ramp}, [SQUARE])
        self.assertEqual((name, start, end), ("MAIN", (0.6, 1.0, 5.0), (1.4, 9.0, 5.0)))
        name, start, end = M.milepost_endpoints({"MAIN": main}, [SQUARE], (0.8, 1.2))
        self.assertEqual([round(v, 6) for v in start + end], [0.8, 3.0, 5.0, 1.2, 7.0, 5.0])
        self.assertIsNone(M.milepost_endpoints({"MAIN": [[[1, 5], [9, 5]]]}, [SQUARE]))
        if os.path.exists(M.last_inputs_file()):
            os.remove(M.last_inputs_file())
        self.assertEqual(M.load_last_inputs(), {})
        M.save_last_inputs({"county": "Scott", "road": "US-58", "years": "2020"})
        self.assertEqual(M.load_last_inputs(), {"county": "Scott", "road": "US-58"})
        os.remove(M.last_inputs_file())
        self.assertFalse(M.validate_options({"county": "A", "road": "1"}, "out")["label_collision"])
        with self.assertRaises(ValueError):
            M.validate_options({"county": "A", "road": "1", "label_collision": "yes"}, "out")

    def test_milepost_helpers(self):
        path = [[0, 0, 0.0], [10, 0, 1.0], [10, 10, 2.0]]
        clipped = M.clip_paths_to_measures([path], 0.5, 1.5)
        self.assertEqual(len(clipped), 1)
        for got, want in zip(clipped[0], [[5, 0, 0.5], [10, 0, 1.0], [10, 5, 1.5]]):
            self.assertEqual([round(v, 9) for v in got], want)
        reversed_path = [[10, 0, 2.0], [0, 0, 0.0]]
        self.assertEqual([[round(v, 9) for v in p] for p in M.clip_paths_to_measures([reversed_path], 0.5, 1.0)[0]],
                         [[5, 0, 1.0], [2.5, 0, 0.5]])
        self.assertEqual(M.clip_paths_to_measures([[[0, 0], [1, 1]]], 0, 5), [])
        self.assertEqual(M.clip_paths_to_measures([path], 3, 4), [])
        self.assertEqual(M.clip_paths_to_rings(clipped, [SQUARE]), [[[5.0, 0.0], [10.0, 0.0], [10.0, 5.0]]])
        self.assertEqual(M.path_measure_range([[[-5, 5, 0.0], [5, 5, 1.0], [6, 5, 1.2], [15, 5, None]]], [SQUARE]),
                         (1.0, 1.2))
        self.assertIsNone(M.path_measure_range([[[5, 5], [6, 5]]], [SQUARE]))
        self.assertEqual(M.parse_milepost_range("", " ", 1.0, 9.0), (1.0, 9.0))
        self.assertEqual(M.parse_milepost_range("2.5", "4", 1.0, 9.0), (2.5, 4.0))
        self.assertEqual(M.parse_milepost_range("0", "99", 1.0, 9.0), (1.0, 9.0))
        for a, b in (("5", "4"), ("x", ""), ("10", "12"), ("nan", "")):
            with self.assertRaises(ValueError):
                M.parse_milepost_range(a, b, 1.0, 9.0)
        self.assertEqual(M.milepost_where(None), "")
        self.assertEqual(M.milepost_where((2.5, 4.0)), "RNS_MP >= 2.4950 AND RNS_MP <= 4.0050")
        options = M.validate_options({"county": "A", "road": "1", "mp_from": 2, "mp_to": None}, "out")
        self.assertEqual((options["mp_from"], options["mp_to"]), ("2", ""))
        with self.assertRaises(ValueError):
            M.validate_options({"county": "A", "road": "1", "mp_from": "abc"}, "out")

    def test_milepost_label_points_and_sign_layout(self):
        # Reversed digitizing: M decreases along the path, tangent must point toward increasing M.
        path = [[9, 5, 2.0], [1, 5, 0.4], [-5, 5, 0.0]]
        got = M.milepost_label_points([path], [SQUARE], step=0.5)
        self.assertEqual([p["mp"] for p in got], [0.5, 1.0, 1.5, 2.0])
        self.assertAlmostEqual(got[1]["x"], 4.0)
        self.assertTrue(all(p["dx"] > 0 and p["dy"] == 0 for p in got))
        self.assertEqual([p["mp"] for p in M.milepost_label_points([path], [SQUARE], 0.6, 1.6, 0.5)], [1.0, 1.5])
        self.assertEqual([p["mp"] for p in M.milepost_label_points([path], [SQUARE], step=1)], [1.0, 2.0])
        self.assertEqual(M.milepost_label_points([[[1, 1], [2, 2]]], [SQUARE]), [])
        with self.assertRaises(ValueError):
            M.milepost_label_points([path], [SQUARE], step=0)

        sign = M.milepost_sign_layout(0.0, 0.0, 1.0, 0.0, 12.5, 1.0)   # travel east -> panel to the north
        self.assertEqual([s for s, *_ in sign["texts"]], ["MILE", "1", "2", ".5"])
        ys = [y for _, y in sign["outline"]]
        self.assertGreater(min(ys), 0)
        self.assertEqual(sign["outline"][0], sign["outline"][-1])
        self.assertAlmostEqual(sign["leader"][1][1], min(ys))
        self.assertIsNotNone(sign["divider"])
        self.assertTrue(all(min(ys) < y < max(ys) for _, _, y, _ in sign["texts"]))
        whole = M.milepost_sign_layout(0.0, 0.0, 0.0, 1.0, 3.0, 1.0)  # travel north -> panel to the west
        self.assertEqual([s for s, *_ in whole["texts"]], ["MILE", "3"])
        self.assertIsNone(whole["divider"])
        self.assertLess(max(x for x, _ in whole["outline"]), 0)

        options = M.validate_options({"county": "A", "road": "1"}, "out")
        self.assertEqual((options["label_mileposts"], options["milepost_interval"]), (True, 0.5))
        self.assertEqual(M.validate_options({"county": "A", "road": "1", "milepost_interval": "2"},
                                            "out")["milepost_interval"], 2.0)
        for bad in ("x", "0", "-1", "nan"):
            with self.assertRaises(ValueError):
                M.validate_options({"county": "A", "road": "1", "milepost_interval": bad}, "out")

    def test_polygon_topology_and_winding(self):
        hole = [[2, 2], [8, 2], [8, 8], [2, 8], [2, 2]]
        island = [[3, 3], [4, 3], [4, 4], [3, 4], [3, 3]]
        disconnected = [[20, 0], [30, 0], [30, 10], [20, 10], [20, 0]]
        geo = M.county_geojson([hole, list(reversed(SQUARE)), island, disconnected])
        self.assertEqual(geo["type"], "MultiPolygon")
        self.assertEqual(sorted(len(poly) for poly in geo["coordinates"]), [1, 1, 2])
        for poly in geo["coordinates"]:
            self.assertGreater(M.ring_area(poly[0]), 0)
            for inner in poly[1:]:
                self.assertLess(M.ring_area(inner), 0)

    def test_normalize_rings(self):
        self.assertEqual(M.normalize_rings([SQUARE[:-1]]), [SQUARE])
        for rings in ([], [[[0, 0], [1, 1], [2, 2]]], [[[0, 0], [1, 0], [1, math.nan]]]):
            with self.assertRaises(RuntimeError):
                M.normalize_rings(rings)

    def test_severity_domain(self):
        decode, _ = M.build_sev_decoder({"_fields": {"CRASH_SEVERITY": {
            "domain": {"codedValues": [{"code": 1, "name": "Fatal"},
                                      {"code": 2, "name": "A. Severe injury"}]}}}})
        self.assertEqual(decode(1)[0], "K")
        self.assertEqual(decode(2)[0], "A")
        self.assertEqual(decode("unrecognized")[0], "U")

    def test_transform_failure_does_not_return_a_point(self):
        dgn = object.__new__(M.Dgn)
        dgn.src_gcs = {4326: object()}
        dgn.reproj_warn = 0
        dgn.gcs = types.SimpleNamespace(LatLongFromLatLong=lambda *args: 1,
                                       UorsFromLatLong=lambda *args: 0)
        with patch.object(M, "GeoPoint", Point, create=True), patch.object(M, "DPoint3d", Point, create=True):
            with self.assertRaisesRegex(RuntimeError, "GCS transform failed"):
                dgn.to_uor(-80, 37, 4326)
        self.assertEqual(dgn.reproj_warn, 1)

    def test_atomic_json_rejects_nonfinite_values(self):
        with tempfile.TemporaryDirectory() as folder:
            path = pathlib.Path(folder) / "manifest.json"
            M.atomic_json(str(path), {"value": 1})
            with self.assertRaises(ValueError):
                M.atomic_json(str(path), {"value": math.nan})
            self.assertEqual(json.loads(path.read_text()), {"value": 1})
            self.assertFalse(path.with_suffix(".json.pending").exists())

    def test_focused_view_preserves_aspect_and_contains_map(self):
        dgn = object.__new__(M.Dgn)
        dgn.generated_bounds = (0, 0, 100, 300)
        dgn.marker_radius, dgn.annotation_height = 1, 4
        dgn.viewport = types.SimpleNamespace(GetViewNumber=lambda: 2)
        geometry = []
        view = types.SimpleNamespace(GetDelta=lambda: Point(200, 100, 0),
                                     SetGeometry=lambda *args: geometry.extend(args))
        group = types.SimpleNamespace(GetViewInfo=lambda index: view,
                                      SetViewInfo=lambda *args: None, SynchViewDisplay=lambda *args: None)
        dgn.file = types.SimpleNamespace(GetViewGroups=lambda: types.SimpleNamespace(GetActive=lambda: group))
        update = types.SimpleNamespace(SetStartEndMsg=lambda *args: None)
        with patch.object(M, "DPoint3d", Point, create=True), \
                patch.object(M, "RotMatrix", object, create=True), \
                patch.object(M, "ViewInfo", types.SimpleNamespace(GetStandardViewByName=lambda *args: None), create=True), \
                patch.object(M, "StandardView", types.SimpleNamespace(eTop=0), create=True), \
                patch.object(M, "IndexedViewSet", types.SimpleNamespace(FullUpdateInfo=lambda: update), create=True), \
                patch.object(M, "DgnDrawMode", types.SimpleNamespace(eDRAW_MODE_Normal=0), create=True), \
                patch.object(M, "DrawPurpose", types.SimpleNamespace(eUpdate=0), create=True), \
                patch.object(M, "IViewManager", types.SimpleNamespace(GetActiveViewSet=lambda:
                             types.SimpleNamespace(UpdateView=lambda *args: None)), create=True):
            self.assertIn("view 3", dgn.fit_focus())
        origin, delta, _ = geometry
        self.assertAlmostEqual(delta.x / delta.y, 2)
        self.assertLess(origin.x, 0)
        self.assertLess(origin.y, 0)
        self.assertGreater(origin.x + delta.x, 100)
        self.assertGreater(origin.y + delta.y, 300)


class PaginationTests(unittest.TestCase):
    def meta(self, pagination=True):
        return {"objectIdField": "OID", "maxRecordCount": 2,
                "advancedQueryCapabilities": {"supportsPagination": pagination, "supportsOrderBy": pagination}}

    def test_paginated_query_includes_oid_and_checks_count(self):
        def http(url, params):
            if params.get("returnCountOnly"):
                return {"count": 3}
            self.assertIn("OID", params["outFields"])
            ids = [1, 2] if params["resultOffset"] == 0 else [3]
            return {"features": [{"attributes": {"OID": i}} for i in ids]}
        with patch.object(M, "http_json", http):
            self.assertEqual(len(M.query_all("layer", self.meta(), "1=1", "YEAR")), 3)

    def test_repeated_pages_fail(self):
        def http(url, params):
            if params.get("returnCountOnly"):
                return {"count": 4}
            return {"features": [{"attributes": {"OID": i}} for i in [1, 2]], "exceededTransferLimit": True}
        with patch.object(M, "http_json", http), self.assertRaisesRegex(RuntimeError, "Repeated"):
            M.query_all("layer", self.meta(), "1=1", "*")

    def test_object_id_fallback(self):
        def http(url, params):
            if params.get("returnCountOnly"):
                return {"count": 3}
            if params.get("returnIdsOnly"):
                return {"objectIds": [1, 2, 3]}
            return {"features": [{"attributes": {"OID": int(i)}} for i in params["objectIds"].split(",")]}
        with patch.object(M, "http_json", http):
            self.assertEqual(len(M.query_all("layer", self.meta(False), "1=1", "YEAR")), 3)

    def test_changed_count_fails(self):
        counts = iter([1, 2])
        def http(url, params):
            if params.get("returnCountOnly"):
                return {"count": next(counts)}
            return {"features": [{"attributes": {"OID": 1}}]}
        with patch.object(M, "http_json", http), self.assertRaisesRegex(RuntimeError, "Incomplete"):
            M.query_all("layer", self.meta(), "1=1", "*")

    def test_permanent_http_error_is_not_retried(self):
        error = M.urllib.error.HTTPError("https://example.invalid", 400, "Bad query", {}, None)
        with patch.object(M.urllib.request, "urlopen", side_effect=error) as request, \
                patch.object(M.time, "sleep") as sleep:
            with self.assertRaises(RuntimeError):
                M._http_json("https://example.invalid")
            self.assertEqual(request.call_count, 1)
            sleep.assert_not_called()

    def test_wrong_or_missing_projection_fails(self):
        for sr in ({}, {"wkid": 4269}):
            response = {"spatialReference": sr, "features": [{"geometry": {"x": 5, "y": 5}}]}
            with self.assertRaisesRegex(RuntimeError, "Requested EPSG"):
                M.verify_projection(response, 4326, True, "layer")
        M.verify_projection({"spatialReference": {"wkid": 4326},
                             "features": [{"geometry": {"x": 5, "y": 5}}]}, 4326, True, "layer")

    def test_cancellation_prevents_http_retries(self):
        event = M.threading.Event()
        def fail_request(*args, **kwargs):
            event.set()
            raise M.urllib.error.URLError("Transient failure")
        with patch.object(M, "ACTIVE_UI", types.SimpleNamespace(cancel_event=event)), \
                patch.object(M.urllib.request, "urlopen", side_effect=fail_request) as request:
            with self.assertRaises(M.Cancelled):
                M._http_json("https://example.invalid")
            self.assertEqual(request.call_count, 1)


class Point:
    def __init__(self, x=0, y=0, z=0):
        self.x, self.y, self.z = x, y, z


class IntersectionTests(unittest.TestCase):
    def group(self):
        return {"R-VA095SC00700": {
            "names": {"R-VA095SC00700EB", "R-VA095SC00700WB"},
            "common": {"SC-700E (Washington County)"}, "street": set(),
            "paths": [[[-82.22, 36.68], [-82.20, 36.68]]]}}

    def test_aliases_use_route_class_number_and_exact_tokens(self):
        groups = self.group()
        aliases, numbered = M.intersection_aliases(groups, list(groups))
        self.assertEqual(aliases, ["SC-700"])
        self.assertTrue(numbered)
        for description in ("SC-700E/W (Washington Cnty)", "SC-00700E (Washington Cnty)",
                            "Other Rd PR/NP, SC-700W (Washington Cnty)"):
            self.assertTrue(M.intersection_matches(description, aliases, numbered))
        for description in ("SC-7000E/W", "VA-700E", "SC-1700E", "SC-700EBAD", "XSC-700E"):
            self.assertFalse(M.intersection_matches(description, aliases, numbered))

    def test_lrs_identifier_without_common_name(self):
        groups = self.group()
        groups[next(iter(groups))]["common"] = set()
        aliases, numbered = M.intersection_aliases(groups, list(groups))
        self.assertEqual(aliases, ["SC-700"])
        self.assertTrue(numbered)

    def test_named_route_uses_whole_name(self):
        groups = {"road": {"names": {"PRIVATE"}, "common": {"Main St NP (Test County)"},
                           "street": set(), "paths": []}}
        aliases, numbered = M.intersection_aliases(groups, ["road"])
        self.assertFalse(numbered)
        self.assertTrue(M.intersection_matches("Main St NP (Test Cnty)", aliases, numbered))
        self.assertFalse(M.intersection_matches("OldMain St NP (Test Cnty)", aliases, numbered))

    def test_numbered_and_named_routes_can_both_be_selected(self):
        groups = self.group()
        groups["private"] = {"names": {"PRIVATE"}, "common": {"Main St NP (Test County)"},
                             "street": set(), "paths": []}
        aliases, numbered = M.intersection_aliases(groups, list(groups))
        self.assertTrue(M.intersection_matches("Main St NP (Test Cnty)", aliases, numbered))
        self.assertTrue(M.intersection_matches("SC-700E/W", aliases, numbered))
        self.assertFalse(M.intersection_matches("SC-7000E", aliases, numbered))

    def test_route_distance_is_measured_to_segments(self):
        paths = self.group()[next(iter(self.group()))]["paths"]
        self.assertAlmostEqual(M.distance_to_paths_m(-82.21, 36.68, paths), 0)
        self.assertLess(M.distance_to_paths_m(-82.21, 36.6801, paths), 12)
        self.assertGreater(M.distance_to_paths_m(-82.21, 36.681, paths), 100)

    def test_filtering_deduplication_and_source_descriptions(self):
        groups = self.group()
        def feature(identity, description, x=-82.21, y=36.68):
            return {"attributes": {"INTERSECTION_ID": identity, "OID": identity,
                                   M.INTERSECTION_DESCRIPTION: description},
                    "geometry": {"x": x, "y": y}}
        description = "Benhams Rd PR/NP (Washington Cnty), SC-700E/W (Washington Cnty)"
        features = [feature(1, description), feature(1, description),
                    feature(2, "SC-7000E"), feature(3, "SC-700E", y=36.69),
                    feature(4, "SC-700E", x=None), feature(5, None)]
        meta = {"geometryType": "esriGeometryPoint", "objectIdField": "OID",
                "_fields": {"INTERSECTION_ID": {}, M.INTERSECTION_DESCRIPTION: {}}}
        ui = FakeUI({})
        with patch.object(M, "layer_meta", return_value=meta), \
                patch.object(M, "query_all", return_value=features) as query:
            records, source = M.load_intersections(groups, list(groups), [SQUARE], ui)
        self.assertEqual(len(records), 1)
        self.assertEqual(records[0]["description"], description)
        self.assertEqual(records[0]["connecting_routes"], ["Benhams Rd PR/NP (Washington Cnty)"])
        for reason in ("description_mismatch", "off_route", "invalid_geometry", "missing_description", "duplicates"):
            self.assertEqual(source["qc"][reason], 1)
        self.assertEqual(query.call_args.kwargs["out_sr"], 4326)
        self.assertEqual(query.call_args.kwargs["extra"]["geometryType"], "esriGeometryPolygon")

    def test_triangle_is_closed_and_filled(self):
        dgn = object.__new__(M.Dgn)
        dgn.is3d, dgn.modelRef = False, object()
        dgn._finish = unittest.mock.Mock(return_value=10)
        create = unittest.mock.Mock(return_value=0)
        with patch.object(M, "DPoint3dArray", list, create=True), \
                patch.object(M, "DPoint3d", Point, create=True), \
                patch.object(M, "EditElementHandle", object, create=True), \
                patch.object(M, "ShapeHandler", types.SimpleNamespace(CreateShapeElement=create), create=True):
            self.assertEqual(dgn.triangle(Point(), 10, 4, (0, 230, 220)), 10)
        vertices = create.call_args.args[2]
        self.assertEqual(len(vertices), 4)
        self.assertAlmostEqual(vertices[0].x, vertices[-1].x)
        self.assertAlmostEqual(vertices[0].y, vertices[-1].y)
        self.assertTrue(dgn._finish.call_args.kwargs["fill"])

    def test_label_layout_avoids_overlap_and_does_not_truncate(self):
        dgn = object.__new__(M.Dgn)
        dgn.measure = lambda text, height: (len(text) * height * 0.5, height)
        records = [{"key": i, "description": "SC-700E/W (Washington Cnty), Other Road NP"} for i in range(4)]
        points = {i: Point(100, 100 + i) for i in range(4)}
        layouts = M.plan_intersection_labels(records, points, dgn, 5, 10, 1000, {})
        boxes = [layout["bounds"] for layout in layouts.values()]
        for i, box in enumerate(boxes):
            self.assertLess(box[2], 1000)
            for other in boxes[i + 1:]:
                self.assertFalse(box[0] < other[2] and box[2] > other[0] and
                                 box[1] < other[3] and box[3] > other[1])
        for record in records:
            self.assertEqual(" ".join(line for line, _ in layouts[record["key"]]["lines"]),
                             record["description"])

    def test_connecting_routes_split_and_colored(self):
        groups = self.group()
        aliases, numbered = M.intersection_aliases(groups, list(groups))
        note, selected, connecting = M.split_intersection_routes(
            "Dead End; Benhams Rd PR/NP (Washington Cnty), Rich Valley Rd PR/NP (Washington Cnty), "
            "SC-700E/W (Washington Cnty)", aliases, numbered)
        self.assertEqual(note, "Dead End")
        self.assertEqual(selected, ["SC-700E/W (Washington Cnty)"])
        self.assertEqual(connecting, ["Benhams Rd PR/NP (Washington Cnty)",
                                      "Rich Valley Rd PR/NP (Washington Cnty)"])
        dgn = object.__new__(M.Dgn)
        dgn.measure = lambda text, height: (len(text) * height * 0.5, height)
        record = {"description": "x", "note": note, "selected_routes": selected, "connecting_routes": connecting}
        lines = M.intersection_label_lines(record, dgn, 10)
        self.assertEqual([kind for _, kind in lines], ["connecting", "connecting", "route"])
        self.assertEqual(lines[-1][0], "Dead End; SC-700E/W (Washington Cnty)")
        self.assertEqual(M.CONNECTING_RGB, (255, 255, 0))

    def test_route_own_street_name_is_not_a_connecting_route(self):
        self.assertEqual(M.street_key("Rich Valley Rd PR/NP (Washington Cnty)"), M.street_key("Rich Valley RD"))
        note, selected, connecting = M.split_intersection_routes(
            "Benhams Rd PR/NP (Washington Cnty), Rich Valley Rd PR/NP (Washington Cnty), "
            "SC-627E/W (Washington Cnty)", ["SC-700"], {"SC-700"}, {"RICH VALLEY RD", "BENHAMS RD"})
        self.assertEqual(connecting, ["SC-627E/W (Washington Cnty)"])
        self.assertEqual(len(selected), 2)

    def test_edge_junctions_include_descriptions_that_omit_selected_route(self):
        groups = self.group()
        imeta = {"geometryType": "esriGeometryPoint", "objectIdField": "OID",
                 "_fields": {"INTERSECTION_ID": {}, M.INTERSECTION_DESCRIPTION: {}}}
        emeta = {"objectIdField": "OID", "_fields": dict.fromkeys(
            ("RTE_NM", "FROM_INTERSECTION_ID", "TO_INTERSECTION_ID", "STREET_NM"), {})}
        edges = [{"attributes": {"RTE_NM": "R-VA095SC00700EB", "FROM_INTERSECTION_ID": 1,
                                 "TO_INTERSECTION_ID": 2, "STREET_NM": "Rich Valley RD"}}]
        points = [{"attributes": {"INTERSECTION_ID": 1, "OID": 1, M.INTERSECTION_DESCRIPTION:
                                  "Nordyke Rd PR/NP (Washington Cnty), SC-622N/S (Washington Cnty)"},
                   "geometry": {"x": -82.21, "y": 36.68}},
                  {"attributes": {"INTERSECTION_ID": 2, "OID": 2, M.INTERSECTION_DESCRIPTION:
                                  "Rich Valley Rd PR/NP (Washington Cnty), SC-700E/W (Washington Cnty)"},
                   "geometry": {"x": -82.205, "y": 36.68}}]

        def query(url, meta, where, fields, **kw):
            if url == M.URL_ROUTE_EDGES:
                self.assertIn("'R-VA095SC00700EB'", where)
                return edges
            self.assertIn("INTERSECTION_ID IN (1,2)", where)
            return points
        with patch.object(M, "layer_meta", side_effect=lambda url: emeta if url == M.URL_ROUTE_EDGES else imeta), \
                patch.object(M, "query_all", side_effect=query):
            records, source = M.load_intersections(groups, list(groups), [SQUARE], FakeUI({}))
        self.assertEqual(source["method"], "route_edges")
        self.assertEqual(len(records), 2)
        self.assertEqual(records[0]["connecting_routes"],
                         ["Nordyke Rd PR/NP (Washington Cnty)", "SC-622N/S (Washington Cnty)"])
        self.assertEqual(records[1]["connecting_routes"], [])


class CompatibilityTests(unittest.TestCase):
    """MicroStation 2026 / OpenRoads Designer 2025 MSPy signature differences."""

    @staticmethod
    def cdef(r, g, b):
        return types.SimpleNamespace(m_rgb=types.SimpleNamespace(red=r, green=g, blue=b))

    def test_color_info_tuple_and_legacy_forms(self):
        self.assertEqual(M.rgb_from_color_info((0, self.cdef(230, 0, 0), 0, True, "", "")), (230, 0, 0))
        self.assertIsNone(M.rgb_from_color_info((32768, self.cdef(1, 2, 3), 0, True, "", "")))
        self.assertEqual(M.rgb_from_color_info(0, self.cdef(4, 5, 6)), (4, 5, 6))
        self.assertIsNone(M.rgb_from_color_info(None))

    def test_read_rgb_uses_two_argument_signature(self):
        calls = []

        def extract(*args):
            calls.append(len(args))
            if len(args) != 2:
                raise TypeError("incompatible function arguments")
            return (0, self.cdef(10, 20, 30), 0, True, "", "")

        dgn = M.Dgn.__new__(M.Dgn)
        dgn.file = object()
        with patch.object(M, "DgnColorMap", types.SimpleNamespace(ExtractElementColorInfo=extract), create=True), \
                patch.object(M, "IntColorDef", lambda *a: self.cdef(0, 0, 0), create=True):
            self.assertEqual(dgn._read_rgb(123), (10, 20, 30))
        self.assertEqual(calls, [2])

    def test_true_color_falls_back_to_empty_names(self):
        def create(cdef, book, name, f):
            if book is None:
                raise TypeError("str expected")
            return 4242

        cmap = types.SimpleNamespace(CreateElementColor=create,
                                     ExtractElementColorInfo=lambda v, f: (0, self.cdef(9, 8, 7), 0, True, "", ""))
        dgn = M.Dgn.__new__(M.Dgn)
        dgn.file = object()
        dgn.color_cache, dgn.color_report, dgn.drawn_rgb = {}, {}, {}
        with patch.object(M, "DgnColorMap", cmap, create=True), \
                patch.object(M, "IntColorDef", lambda *a: self.cdef(*a), create=True):
            self.assertEqual(dgn.color((9, 8, 7)), 4242)
        self.assertEqual(dgn.color_report[(9, 8, 7)], "true color")

    def test_enum_member_and_host(self):
        enum = types.SimpleNamespace(ewktFlavorESRI=7)
        self.assertEqual(M.enum_member(enum, "eWktFlavorESRI", "ewktFlavorESRI"), 7)
        with self.assertRaises(AttributeError):
            M.enum_member(enum, "missing")
        with patch.object(M.sys, "executable",
                          r"C:\Program Files\Bentley\OpenRoads Designer 2025.00\OpenRoadsDesigner\OpenRoadsDesigner.exe"):
            host = M.host_product()
        self.assertEqual((host["name"], host["version"], host["civil"]), ("OpenRoads Designer", "2025", True))

    def test_wkt_result_any_order(self):
        wkt = 'PROJCS["NAD_1983_StatePlane_Virginia_South_FIPS_4502_Feet"]'
        self.assertEqual(M.parse_wkt_result((0, wkt)), (0, wkt))
        self.assertEqual(M.parse_wkt_result((wkt, 0)), (0, wkt))
        self.assertEqual(M.parse_wkt_result(wkt), (None, wkt))
        self.assertEqual(M.parse_wkt_result((1, ""))[1], None)

        class WString:  # MSPyBentley.WString is not a str subclass
            def __init__(self, s):
                self.s = s

            def __str__(self):
                return self.s

        self.assertEqual(M.parse_wkt_result((0, WString(wkt))), (0, wkt))
        self.assertEqual(M.parse_wkt_result((WString(wkt), 0)), (0, wkt))

    def test_crash_item_values_decode_and_location_totals(self):
        doms = {"L": {"COLLISION_TYPE": {"1": "1. Rear End"}}}
        k = {"key": "1", "layer": "L", "sev": "K", "sev_label": "K. Fatal Injury", "x": -82.1, "y": 36.7,
             "epsg": 4326, "attrs": {"DOCUMENT_NBR": 123, "CRASH_DT": 1609502400000, "CRASH_MILITARY_TM": 1530,
                                     "CRASH_YEAR": "2021", "COLLISION_TYPE": "1", "K_PEOPLE": 1,
                                     "RNS_MP": 2.5, "RTE_NM": "R-VA SR00072", "WEATHER_CONDITION": " "}}
        o = {"key": "2", "layer": "L", "sev": "O", "attrs": {"DOCUMENT_NBR": 124}}
        v = M.crash_item_values([o, k], k, doms)
        self.assertEqual(v["DocumentNumber"], "123")
        self.assertEqual(v["CrashDate"], "2021-01-01")
        self.assertEqual(v["CrashTime"], "15:30")
        self.assertEqual((v["CrashYear"], v["Killed"], v["Milepost"]), (2021, 1, 2.5))
        self.assertEqual(v["CollisionType"], "1. Rear End")
        self.assertEqual((v["Severity"], v["SeverityDescription"]), ("K", "K. Fatal Injury"))
        self.assertEqual((v["Latitude"], v["Longitude"]), (36.7, -82.1))
        self.assertEqual((v["CrashesAtLocation"], v["LocationSeverityCounts"]), (2, "K:1, O:1"))
        self.assertEqual(v["DocumentNumbers"], "124, 123")
        self.assertNotIn("WeatherCondition", v)
        names = {n for n, _, _ in M.CRASH_ITEM_PROPERTIES}
        self.assertTrue(set(v) <= names)
        self.assertTrue(all(n.isidentifier() for n in names))

    def test_item_type_created_and_scheduled_before_add(self):
        events = []

        class Inst:
            def SetValue(self, name, ec):
                events.append(("set", name, ec.v))

            def ScheduleWriteChanges(self, eeh):
                events.append(("schedule",))
                return 0

        class EC:
            def __init__(self, v=None):
                self.v = v

            def SetInteger(self, v):
                self.v = v

            SetDouble = SetInteger

        class ItemType:
            props = set()

            def AddProperty(self, name, copy):
                self.props.add(name)
                return types.SimpleNamespace(SetType=lambda t: None)

            def GetPropertyByName(self, name):
                return name if name in self.props else None

        it = ItemType()

        class Lib:
            store = {}

            def __init__(self, name, f, copy):
                self.it = None

            @classmethod
            def FindByName(cls, name, f):
                return cls.store.get(name)

            def GetItemTypeByName(self, name):
                return self.it

            def AddItemType(self, name, copy):
                self.it = it
                return it

            def Write(self):
                Lib.store[M.CRASH_ITEM_LIBRARY] = self
                return True

        host = types.SimpleNamespace(ApplyCustomItem=lambda t: Inst())
        dgn = M.Dgn.__new__(M.Dgn)
        dgn.file = object()
        dgn.items_attached = dgn.item_failures = 0
        with patch.object(M, "ItemTypeLibrary", Lib, create=True), \
                patch.object(M, "CustomItemHost", lambda eeh, sched: host, create=True), \
                patch.object(M, "ECValue", EC, create=True), \
                patch.object(M, "CustomProperty", types.SimpleNamespace(Type1=types.SimpleNamespace(
                    eString=0, eInteger=1, eDouble=2)), create=True):
            keep = dgn._attach_item("eeh", {"DocumentNumber": "123", "Killed": 1, "Milepost": 2.5,
                                            "NotAProperty": 9})
        self.assertIsNotNone(keep)
        self.assertEqual(it.props, {n for n, _, _ in M.CRASH_ITEM_PROPERTIES})
        self.assertEqual(events, [("set", "DocumentNumber", "123"), ("set", "Killed", 1),
                                  ("set", "Milepost", 2.5), ("schedule",)])
        self.assertEqual(dgn.items_attached, 1)

    def test_civil_model_names(self):
        for name in ("Default-3D", "Design-3D", "Profile - CL", "XS - Sheets"):
            self.assertTrue(M.CIVIL_MODEL_RE.search(name), name)
        for name in ("Default", "Design", "Crash Map 2D"):
            self.assertFalse(M.CIVIL_MODEL_RE.search(name), name)


REAL_UI = M.UI
# Never read or write the user's real last-used county/road while testing.
_LAST_INPUTS_DIR = tempfile.TemporaryDirectory()
M.last_inputs_file = lambda: os.path.join(_LAST_INPUTS_DIR.name, "last_inputs.json")


class FakeUI:
    def __init__(self, options):
        self.options = options
        self.tk = None
        self.committing = False
        self.cancelled = False
        self.messages = []

    def collect(self, info, counties, preset, default_output):
        return M.validate_options(dict(self.options), default_output)

    def set_status(self, *args):
        self.check_cancel()

    def check_cancel(self):
        if self.cancelled:
            raise M.Cancelled("Cancelled")

    def yesno(self, text):
        return True

    def milepost_range(self, text, low, high):
        self.milepost_prompt = text
        return getattr(self, "milepost_choice", None) or (low, high)

    def info(self, text):
        self.messages.append(text)

    def finish(self, text, out_dir):
        self.messages.append(text)
        self.shapefile_dir = REAL_UI.create_shapefiles(self, out_dir)
        self.kml_dir = REAL_UI.create_kml(self, out_dir)

    def append_log(self, text):
        pass

    def close(self):
        pass


class FakeDgn(M.Dgn):
    def __init__(self, path):
        self.path = path
        self.created_ids = []
        self.records = {}
        self.next_id = 1
        self.levels = {}
        self.run_level_ids = set()
        self.rollback_allowed = True
        self.saved_new = False
        self.manifest = self.manifest_path = self.stage_dir = None
        self.gcs = True
        self.color_report = {}
        self.reproj_warn = 0
        self.fill_ok = True
        self.text_rgb = self.aux_rgb = (0, 0, 0)
        self.events = []
        self.fail_save = False
        self.fail_final = False
        self.save_calls = 0
        self.model = types.SimpleNamespace(GetModelInfo=lambda: types.SimpleNamespace(GetUorPerMeter=lambda: 100))
        self.file = types.SimpleNamespace(GetLevelCache=lambda: self, ProcessChanges=self.save)

    def inspect(self):
        return {"file": str(self.path), "model": "Design", "gcs": "LL84", "master_units": "m", "is3d": False}

    def GetLevelByName(self, name):
        return types.SimpleNamespace(IsValid=lambda: name in self.levels, GetLevelId=lambda: self.levels[name])

    def level(self, name):
        created = name not in self.levels
        self.levels.setdefault(name, len(self.levels) + 1)
        return self.levels[name], created

    def to_uor(self, x, y, epsg):
        if epsg != 4326:
            raise AssertionError("Expected WGS84 coordinates")
        return Point(x * 100, y * 100)

    def measure(self, text, height):
        return len(text) * height * 0.55, height

    def add(self, level):
        eid = self.next_id
        self.next_id += 1
        self.records[str(eid)] = level
        self.created_ids.append(eid)
        return eid

    def linestring(self, points, level, *args):
        return [self.add(level)]

    def circle(self, point, radius, level, *args, item=None):
        eid = self.add(level)
        if item is not None:
            self.__dict__.setdefault("items", {})[eid] = item
        return eid

    def triangle(self, point, radius, level, rgb):
        return self.add(level)

    def polygon(self, point, radius, level, rgb, sides=3, start=0):
        self.__dict__.setdefault("polygons", []).append((sides, level))
        return self.add(level)

    def shape(self, points, level, rgb, fill=True, weight=1):
        self.__dict__.setdefault("shapes", []).append((len(points), level, rgb, fill))
        return self.add(level)

    def text(self, text, x, y, h, level, rgb=None):
        self.__dict__.setdefault("texts", []).append((text, level))
        self.add(level)
        return x, y - h, x + len(text) * h * 0.55, y

    def elements_on_levels(self, levels):
        return [key for key, level in self.records.items() if level in levels]

    def ref_id(self, ref):
        return ref

    def delete_refs(self, refs):
        self.events.append(("delete", list(refs)))
        for ref in refs:
            del self.records[ref]
        return len(refs)

    def save(self, reason):
        self.save_calls += 1
        self.events.append(("save", set(self.records)))
        return 1 if self.fail_save or (self.fail_final and self.save_calls % 2 == 0) else 0

    def fit_focus(self):
        return "Offline focused view fit"

    def gcs_projector(self):
        return {"project": lambda lon, lat: (lon * 1000.0 + 11000000.0, lat * 2000.0 + 3000000.0),
                "wkt": FAKE_WKT, "name": "LL84", "epsg": 2284, "units": "Foot",
                "label": "Fake_StatePlane_Virginia_South_Feet (EPSG:2284)"}


FAKE_WKT = 'PROJCS["Fake_StatePlane_Virginia_South_Feet",GEOGCS["GCS_North_American_1983"]]'


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.folder = pathlib.Path(self.temp.name)
        self.dgn_path = self.folder / "design.dgn"
        self.dgn_path.write_bytes(b"offline fake DGN")
        self.options = {"county": "Test", "road": "700", "years": "2020",
                        "output_dir": str(self.folder / "exports"), "table": True, "color": True}
        self.dgn = FakeDgn(self.dgn_path)
        self.ui = FakeUI(self.options)
        M.LOG.clear()
        M.WARNINGS.clear()
        self.patches = [
            patch.object(M, "DPoint3d", Point, create=True),
            patch.object(M, "DgnSaveReason", types.SimpleNamespace(eUserInitiated=0), create=True),
            patch.object(M, "PyCadInputQueue", types.SimpleNamespace(SendKeyin=lambda command: None), create=True),
            patch.object(M, "MessageCenter", types.SimpleNamespace(ShowInfoMessage=lambda *args: None), create=True),
            patch.object(M, "layer_meta", self.meta),
            patch.object(M, "query_all", self.query),
            patch.object(M, "http_json", self.http),
            patch.object(M, "UI", lambda: self.ui),
            patch.object(M, "Dgn", lambda: self.dgn),
        ]
        for p in self.patches:
            p.start()
        # Keep the status helper available after replacing only the constructor.
        M.Dgn._ok = lambda status: status == 0

    def tearDown(self):
        for p in reversed(self.patches):
            p.stop()
        M.ACTIVE_UI = None
        self.temp.cleanup()

    def meta(self, url):
        fields = ["OID", "NAME", "NAMELSAD", "JURISTYPE", "JURIS_CODE", "STCOFIPS",
                  "RTE_NBR", "RTE_NM", "RTE_COMMON_NM", "RTE_JURIS_CD", "RTE_STREET_NM",
                  "RTE_OPPOSITE_DIRECTION_RTE_NM", "RTE_DIRECTION_CD", "RTE_RAMP_CD",
                  "INTERSECTION_ID", M.INTERSECTION_DESCRIPTION, M.CRASH_MILEPOST_FIELD] + M.REQUIRED_CRASH_FIELDS
        return {"_fields": {field: {"type": "esriFieldTypeString"} for field in fields},
                "objectIdField": "OID", "geometryType": "esriGeometryPoint",
                "editingInfo": {"lastEditDate": 1728000000000},
                "extent": {"spatialReference": {"wkid": 4269}}}

    def http(self, url, params):
        return {"features": [{"attributes": {"CRASH_YEAR": 2020}}]}

    def query(self, url, meta, where, fields, out_sr=None, geometry=True, extra=None):
        if url == M.URL_JURIS:
            return [{"attributes": {"NAME": "Test", "NAMELSAD": "Test County", "JURIS_CODE": "001",
                                     "STCOFIPS": "51001"}, "geometry": {"rings": [SQUARE]}}]
        if url == M.URL_ROUTES:
            self.route_wheres = getattr(self, "route_wheres", []) + [where]
            path = getattr(self, "route_path", [[-5, 5], [15, 5]])
            return [{"attributes": {"RTE_NM": "R700", "RTE_COMMON_NM": "Test Road",
                                     "RTE_STREET_NM": "Test Road"},
                     "geometry": {"paths": [copy.deepcopy(path)]}}]
        if url == M.URL_INTERSECTIONS:
            return [{"attributes": {"OID": 1, "INTERSECTION_ID": 123,
                                     M.INTERSECTION_DESCRIPTION: "Test Road NP (Test Cnty), Side Road NP"},
                     "geometry": {"x": 6, "y": 5}}]
        self.wheres = getattr(self, "wheres", []) + [where]
        if "NOT LIKE" in where:
            return []
        current = url == M.CRASH_LAYERS[0][1]
        rows = [
            {"attributes": {"OID": 1, "DOCUMENT_NBR": "123" if current else 123,
                            "CRASH_YEAR": "2020", "CRASH_SEVERITY": "K", "COLLISION_TYPE": "1. Rear End"},
             "geometry": {"x": 5, "y": 5}},
            {"attributes": {"OID": 2, "DOCUMENT_NBR": "124", "CRASH_YEAR": "2020",
                            "CRASH_SEVERITY": "O", "COLLISION_TYPE": "10. Deer"}, "geometry": {"x": 5, "y": 5}},
            {"attributes": {"OID": 3, "DOCUMENT_NBR": "125", "CRASH_YEAR": "2020",
                            "CRASH_SEVERITY": "A"}, "geometry": None}]
        self.assertEqual(out_sr, 4326)
        return copy.deepcopy(rows if current else rows[:1])

    def read_manifest(self):
        paths = [p for run in (self.folder / "exports").glob("run_*") for p in run.glob("manifest_*.json")]
        return paths[-1], json.loads(paths[-1].read_text())

    def test_milepost_range_limits_road_and_crashes(self):
        self.route_path = [[-5, 5, 0.0], [1, 5, 0.6], [5, 5, 1.0], [9, 5, 1.4], [15, 5, 2.0]]
        self.ui.milepost_choice = (0.8, 1.2)
        M.main()
        self.assertIn("MP 0.60 - 1.40", self.ui.milepost_prompt)
        _, manifest = self.read_manifest()
        mp = manifest["mileposts"]
        self.assertTrue(mp["applied"])
        self.assertEqual((mp["from"], mp["to"], mp["label"]), (0.8, 1.2, "MP 0.80 - 1.20"))
        self.assertEqual(mp["lrs_ranges_in_county"], {"R700": [0.6, 1.4]})
        self.assertTrue(all("RNS_MP >= 0.7950 AND RNS_MP <= 1.2050" in w for w in manifest["filters"].values()))
        road = next(next((self.folder / "exports").glob("run_*")).glob("road_*.geojson"))
        xs = [p[0] for f in json.loads(road.read_text())["features"]
              for line in (f["geometry"]["coordinates"] if f["geometry"]["type"] == "MultiLineString"
                           else [f["geometry"]["coordinates"]]) for p in line]
        self.assertAlmostEqual(min(xs), 3.0)
        self.assertAlmostEqual(max(xs), 7.0)
        self.assertEqual(manifest["intersections"]["count"], 1)
        self.assertEqual([(m["label"], round(m["x"], 6)) for m in manifest["mile_markers"]],
                         [("BEGIN MP 0.80", 3.0), ("END MP 1.20", 7.0)])
        self.assertEqual([p[0] for p in self.dgn.polygons], [4, 4])

    def test_collision_table_labels_and_mile_markers(self):
        self.route_path = [[-5, 5, 0.0], [1, 5, 0.6], [9, 5, 1.4], [15, 5, 2.0]]
        self.options["label_collision"] = True
        M.main()
        _, manifest = self.read_manifest()
        self.assertEqual(manifest["collision_types"], {"Deer": 1, "Rear End": 1, "Not reported": 1})
        self.assertTrue(manifest["collision_labels"])
        self.assertEqual([m["label"] for m in manifest["mile_markers"]], ["BEGIN MP 0.60", "END MP 1.40"])
        self.assertTrue(all(m["element_ids"] for m in manifest["mile_markers"]))
        texts = [t for t, _ in self.dgn.texts]
        for expected in ("CRASHES BY COLLISION TYPE", "Collision type", "Rear End", "Deer", "33.3%",
                         "BEGIN MP 0.60", "END MP 1.40", "Rear End / Deer"):
            self.assertIn(expected, texts)
        self.assertIn(M.LEVELS["collision_label"], set(manifest["levels"].values()))
        self.assertIn(M.LEVELS["milepost"], set(manifest["levels"].values()))
        self.assertEqual([(m["milepost"], round(m["x"], 6)) for m in manifest["milepost_labels"]], [(1.0, 5.0)])
        self.assertTrue(manifest["milepost_labels"][0]["element_ids"])
        self.assertEqual(manifest["milepost_interval_mi"], 0.5)
        self.assertEqual([(s[1], s[2], s[3]) for s in self.dgn.shapes],
                         [(self.dgn.levels[M.LEVELS["milepost_label"]], M.MILEPOST_PANEL_RGB, True)])
        self.assertIn("MILE", texts)

    def test_milepost_labels_can_be_turned_off(self):
        self.route_path = [[-5, 5, 0.0], [1, 5, 0.6], [9, 5, 1.4], [15, 5, 2.0]]
        self.options["label_mileposts"] = False
        M.main()
        _, manifest = self.read_manifest()
        self.assertEqual(manifest["milepost_labels"], [])
        self.assertIsNone(manifest["milepost_interval_mi"])
        self.assertEqual(getattr(self.dgn, "shapes", []), [])
        self.assertNotIn(M.LEVELS["milepost_label"], set(manifest["levels"].values()))

    def test_route_picked_from_county_list_is_used_without_confirmation(self):
        def collect(info, counties, preset, default_output):
            listed = self.ui.route_lister("Test")
            self.assertEqual(listed, ["Test Road"])
            return M.validate_options(dict(self.options, road=listed[0]), default_output)

        self.ui.collect = collect
        self.ui.yesno = lambda text: self.fail("a listed route must not ask: " + text)
        M.main()
        self.assertEqual(self.route_wheres[-1], "RTE_NM IN ('R700')")
        self.assertTrue(self.read_manifest()[0].is_file())

    def test_county_route_list_and_search(self):
        def rows(url, meta, where, fields, out_sr=None, geometry=True, extra=None):
            def row(name, common, street, opposite=None):
                return {"attributes": {"RTE_NM": name, "RTE_COMMON_NM": common, "RTE_STREET_NM": street,
                                       "RTE_OPPOSITE_DIRECTION_RTE_NM": opposite}}
            if extra:
                self.assertEqual(extra["geometryType"], "esriGeometryPolygon")
                return [row("R-VA   US00058EB", "US-58E", "Bristol Hwy", "R-VA   US00058WB"),
                        row("R-VA   IS00081NB", "I-81N", "I-81"),
                        row("R-VA   IS00081NBRMP019.00A", "I-81N Ramp", "Ramp")]
            self.assertEqual(where, "RTE_JURIS_CD='095'")
            return [row("R-VA095SC00700NB", "SC-700N (Washington County)", "Rich Valley Rd"),
                    row("R-VA095SC00058NB", "SC-58N (Washington County)", "Old Mill Rd")]

        with patch.object(M, "query_all", rows):
            choices = M.county_route_choices("095", [SQUARE])
        names = list(choices)
        self.assertEqual(names, ["I-81", "US-58  -  Bristol Hwy", "SC-58  -  Old Mill Rd",
                                 "SC-700  -  Rich Valley Rd"])
        self.assertEqual(choices["US-58  -  Bristol Hwy"],
                         {"base": "R-VA   US00058", "label": "US-58",
                          "names": ["R-VA   US00058EB", "R-VA   US00058WB"]})
        for typed in ("58", "us58", "US-58", "us 58"):
            self.assertIn("US-58  -  Bristol Hwy", M.filter_routes(names, typed))
        self.assertEqual(M.filter_routes(names, "58"), ["US-58  -  Bristol Hwy", "SC-58  -  Old Mill Rd"])
        self.assertEqual(M.filter_routes(names, "rich val"), ["SC-700  -  Rich Valley Rd"])
        self.assertEqual(M.filter_routes(names, " "), names)
        self.assertEqual(M.filter_routes(names, "zzz"), [])

    def test_collision_labels_are_off_by_default(self):
        M.main()
        _, manifest = self.read_manifest()
        self.assertFalse(manifest["collision_labels"])
        self.assertEqual(manifest["mile_markers"], [])        # this route has no LRS measures
        self.assertNotIn("Rear End / Deer", [t for t, _ in self.dgn.texts])
        self.assertIn("CRASHES BY COLLISION TYPE", [t for t, _ in self.dgn.texts])
        joined = " ".join(t for t, _ in self.dgn.texts)
        self.assertIn("Please consult with your traffic engineering on these crashes.", joined)
        self.assertGreater(joined.index("Traffic Engineering"), joined.index("CRASHES BY COLLISION TYPE"))
        self.assertIn("VDOT crash data last updated: " + "; ".join("%s 2024-10-04" % name for name, _ in M.CRASH_LAYERS),
                      " ".join(t for t, _ in self.dgn.texts))

    def test_full_milepost_range_is_not_filtered(self):
        self.route_path = [[-5, 5, 0.0], [1, 5, 0.6], [9, 5, 1.4], [15, 5, 2.0]]
        M.main()
        _, manifest = self.read_manifest()
        self.assertFalse(manifest["mileposts"]["applied"])
        self.assertEqual(manifest["mileposts"]["label"], "All mileposts (MP 0.60 - 1.40)")
        self.assertFalse(any("RNS_MP" in w for w in manifest["filters"].values()))

    def check_shapefiles(self):
        run = next((self.folder / "exports").glob("run_*"))
        shp_dir = run / M.SHAPEFILE_DIR
        self.assertEqual(pathlib.Path(self.ui.shapefile_dir), shp_dir)
        for geo in run.glob("*.geojson"):
            features = json.loads(geo.read_text())["features"]
            base = shp_dir / geo.stem
            for ext in (".shp", ".shx", ".dbf", ".prj", ".cpg"):
                self.assertTrue(base.with_suffix(ext).is_file(), base.with_suffix(ext))
            shp = base.with_suffix(".shp").read_bytes()
            self.assertEqual(struct.unpack(">i", shp[:4])[0], 9994)
            self.assertEqual(struct.unpack(">i", shp[24:28])[0] * 2, len(shp))
            self.assertEqual(len(base.with_suffix(".shx").read_bytes()), 100 + 8 * len(features))
            dbf = base.with_suffix(".dbf").read_bytes()
            self.assertEqual(struct.unpack("<I", dbf[4:8])[0], len(features))
            header_len, record_len = struct.unpack("<HH", dbf[8:12])
            self.assertEqual(len(dbf), header_len + record_len * len(features) + 1)
        self.assertTrue((shp_dir / "shapefile_fields.json").is_file())
        self.assertFalse(list(run.glob(".shp-stage-*")))

    def test_complete_exports_counts_and_owned_replacement(self):
        M.main()
        _, manifest = self.read_manifest()
        self.assertEqual(manifest["total"], 3)
        self.assertEqual(manifest["mapped_crashes"], 2)
        self.assertEqual(manifest["marker_locations"], 1)
        self.assertEqual(manifest["duplicates_removed"], 1)
        self.assertEqual(manifest["coordinate_epsg"], 4326)
        self.assertTrue(manifest["save_confirmed"])
        geo = next((self.folder / "exports").glob("run_*")).glob("crashes_*.geojson")
        features = json.loads(next(geo).read_text())["features"]
        self.assertIsNone(features[-1]["geometry"])
        self.check_shapefiles()
        items = list(self.dgn.__dict__.get("items", {}).values())
        self.assertEqual(len(items), manifest["marker_locations"])
        self.assertEqual((items[0]["Severity"], items[0]["CrashesAtLocation"]), ("K", 2))
        self.assertEqual(manifest["item_type"]["item_type"], M.CRASH_ITEM_TYPE)
        self.assertEqual((manifest["app_version"], manifest["created_by"]), (M.APP_VERSION, "Robert Ratliff"))
        self.assertIn(M.APP_TITLE, M.APP_NAME + " v" + M.APP_VERSION)
        self.assertEqual(manifest["build_date"], M.BUILD_DATE)
        M.datetime.date.fromisoformat(M.BUILD_DATE)
        previous = set(manifest["element_ids"])
        self.dgn.records["unrelated"] = self.dgn.levels[M.LEVELS["table"]]
        self.dgn.created_ids = []
        self.dgn.rollback_allowed = True
        self.dgn.saved_new = False
        self.dgn.events = []
        self.options["table"] = False
        M.main()
        self.assertIn("unrelated", self.dgn.records)
        self.assertFalse(previous & set(self.dgn.records))
        self.assertEqual(self.dgn.events[0][0], "save")
        self.assertTrue(previous.issubset(self.dgn.events[0][1]))
        self.assertEqual(self.dgn.events[1][0], "delete")

    def test_initial_save_failure_rolls_back_new_and_preserves_legacy(self):
        self.dgn.level("VA_Crash_Points")
        self.dgn.records["legacy"] = self.dgn.levels["VA_Crash_Points"]
        self.dgn.fail_save = True
        with self.assertRaisesRegex(RuntimeError, "Initial DGN save failed"):
            M.main()
        self.assertEqual(set(self.dgn.records), {"legacy"})
        self.assertFalse(list((self.folder / "exports").glob(".va-crash-stage-*")))
        self.assertFalse(list((self.folder / "exports").glob("run_*")))

    def test_final_save_failure_retains_new_and_recovery_manifest(self):
        self.dgn.fail_final = True
        with self.assertRaisesRegex(RuntimeError, "Final save failed"):
            M.main()
        path, manifest = self.read_manifest()
        self.assertEqual(manifest["status"], "replacement_failed_recovery_required")
        self.assertTrue(set(manifest["element_ids"]).issubset(self.dgn.records))
        self.assertTrue(path.is_file())

    def test_export_failure_happens_before_any_previous_deletion(self):
        self.dgn.level("VA_Crash_Points")
        self.dgn.records["legacy"] = self.dgn.levels["VA_Crash_Points"]
        with patch.object(M, "county_geojson", side_effect=RuntimeError("Export failed")):
            with self.assertRaisesRegex(RuntimeError, "Export failed"):
                M.main()
        self.assertEqual(set(self.dgn.records), {"legacy"})
        self.assertFalse(any(event[0] == "save" for event in self.dgn.events))

    def test_feet_scale_white_table_and_solid_markers_in_light_theme(self):
        self.options.update(marker_ft=10, text_ft=20, theme="Light / print")
        with patch.object(self.dgn, "text", wraps=self.dgn.text) as text, \
                patch.object(self.dgn, "circle", wraps=self.dgn.circle) as circle:
            M.main()
        self.assertAlmostEqual(self.dgn.marker_radius, 304.8)
        self.assertAlmostEqual(self.dgn.annotation_height, 609.6)
        table_level = self.dgn.levels[M.LEVELS["table"]]
        table_calls = [call for call in text.call_args_list if call.args[4] == table_level]
        self.assertTrue(table_calls)
        for call in table_calls:
            rgb = call.args[5] if len(call.args) > 5 else call.kwargs.get("rgb")
            expected = M.DISCLAIMER_RGB if call.args[0] in M.CRASH_DISCLAIMER else (255, 255, 255)
            self.assertEqual(rgb if rgb is not None else self.dgn.text_rgb, expected)
        self.assertTrue(any(call.args[0] in M.CRASH_DISCLAIMER and call.args[0].strip() for call in table_calls))
        filled = [call for call in circle.call_args_list if call.args[-1] is True]
        self.assertTrue(filled)
        _, manifest = self.read_manifest()
        self.assertEqual(manifest["appearance"]["marker_radius_ft"], 10)
        self.assertEqual(manifest["appearance"]["text_height_ft"], 20)

    def test_intersections_have_triangle_labels_export_and_replacement_ownership(self):
        with patch.object(self.dgn, "triangle", wraps=self.dgn.triangle) as triangle, \
                patch.object(self.dgn, "text", wraps=self.dgn.text) as text:
            M.main()
        self.assertEqual(triangle.call_count, 2)
        table_level = self.dgn.levels[M.LEVELS["table"]]
        map_tri, table_tri = triangle.call_args_list
        self.assertEqual(map_tri.args[2], self.dgn.levels[M.LEVELS["intersection"]])
        self.assertEqual(table_tri.args[2], table_level)
        self.assertEqual(table_tri.args[3], map_tri.args[3])
        table_text = [call.args[0] for call in text.call_args_list if call.args[4] == table_level]
        self.assertIn("VDOT intersection", table_text)
        label_level = self.dgn.levels[M.LEVELS["intersection_label"]]
        label_calls = [call for call in text.call_args_list if call.args[4] == label_level]
        self.assertTrue(label_calls)
        self.assertEqual([(call.args[0], call.args[5]) for call in label_calls],
                         [("Side Road NP", (255, 255, 0)), ("Test Road NP (Test Cnty)", (255, 255, 255))])
        manifest_path, manifest = self.read_manifest()
        self.assertEqual(manifest["intersections"]["count"], 1)
        exported = next(manifest_path.parent.glob("intersections_*.geojson"))
        feature = json.loads(exported.read_text())["features"][0]
        self.assertEqual(feature["properties"]["_CONNECTING_ROUTES"], "Side Road NP")
        self.assertEqual(feature["geometry"]["coordinates"], [6, 5])
        self.assertEqual(feature["properties"][M.INTERSECTION_DESCRIPTION],
                         "Test Road NP (Test Cnty), Side Road NP")
        self.assertIn(str(feature["properties"]["_DGN_ELEMENT_ID"]), manifest["element_ids"])
        self.assertTrue(set(map(str, feature["properties"]["_DGN_LABEL_ELEMENT_IDS"])).issubset(
            manifest["element_ids"]))
        left, bottom, right, top = manifest["focus_bounds_uor"]
        self.assertLess(left, right)
        self.assertLess(bottom, top)

    def test_triangle_failure_rolls_back_without_removing_previous_output(self):
        self.dgn.level("VA_Crash_Points")
        self.dgn.records["legacy"] = self.dgn.levels["VA_Crash_Points"]
        with patch.object(self.dgn, "triangle", side_effect=RuntimeError("Triangle failed")):
            with self.assertRaisesRegex(RuntimeError, "Triangle failed"):
                M.main()
        self.assertEqual(set(self.dgn.records), {"legacy"})
        self.assertFalse(any(event[0] == "save" for event in self.dgn.events))

    def test_unchecked_labels_draw_no_intersection_triangles_or_labels(self):
        self.options["label_intersections"] = False
        with patch.object(self.dgn, "triangle", wraps=self.dgn.triangle) as triangle, \
                patch.object(M, "plan_intersection_labels") as layout:
            M.main()
        triangle.assert_not_called()               # neither on the map nor in the summary table
        layout.assert_not_called()
        self.assertNotIn(M.LEVELS["intersection_label"], self.dgn.levels)
        self.assertNotIn(M.LEVELS["intersection"], self.dgn.levels)
        self.assertNotIn("VDOT intersection", [t for t, _ in self.dgn.texts])
        path, manifest = self.read_manifest()
        self.assertFalse(manifest["intersections"]["labels_enabled"])
        exported = json.loads(next(path.parent.glob("intersections_*.geojson")).read_text())
        self.assertEqual(exported["features"][0]["properties"]["_DGN_LABEL_ELEMENT_IDS"], [])
        self.assertEqual(manifest["intersections"]["count"], 1)

    def test_turning_labels_off_replaces_previously_owned_labels(self):
        M.main()
        label_level = self.dgn.levels[M.LEVELS["intersection_label"]]
        prior_labels = {key for key, level in self.dgn.records.items() if level == label_level}
        self.assertTrue(prior_labels)
        self.dgn.records["untracked_label"] = label_level
        self.dgn.created_ids = []
        self.dgn.rollback_allowed = True
        self.dgn.saved_new = False
        self.dgn.events = []
        self.options["label_intersections"] = False
        M.main()
        self.assertFalse(prior_labels.intersection(self.dgn.records))
        self.assertIn("untracked_label", self.dgn.records)
        self.assertEqual({key for key, level in self.dgn.records.items() if level == label_level},
                         {"untracked_label"})

    def shapefile_dir(self):
        return next((self.folder / "exports").glob("run_*")) / M.SHAPEFILE_DIR

    def test_shapefiles_use_dgn_coordinate_system(self):
        import shapefile
        M.main()
        out = self.shapefile_dir()
        for prj in out.glob("*.prj"):
            self.assertEqual(prj.read_text(), FAKE_WKT)
        with shapefile.Reader(str(next(out.glob("crashes_*.shp")))) as crashes:
            self.assertEqual([tuple(p) for p in crashes.shape(0).points], [(11005000.0, 3010000.0)])
        with shapefile.Reader(str(next(out.glob("intersections_*.shp")))) as points:
            self.assertEqual([tuple(p) for p in points.shape(0).points], [(11006000.0, 3010000.0)])
        with shapefile.Reader(str(next(out.glob("county_*.shp")))) as county:
            self.assertLess(M.ring_area(county.shape(0).points), 0)
            self.assertGreater(min(p[0] for p in county.shape(0).points), 10000000)
        info = json.loads((out / "shapefile_fields.json").read_text())
        self.assertEqual(info["epsg"], 2284)
        self.assertIn("Fake_StatePlane", info["coordinate_system"])

    def test_crash_shapefile_colors_match_drawn_markers(self):
        import shapefile
        self.dgn.drawn_rgb = {M.SEV_RGB["K"]: (255, 0, 0)}   # e.g. nearest color-table index
        with patch.object(self.dgn, "circle", wraps=self.dgn.circle) as circle:
            M.main()
        marker_rgb = [call.args[3] for call in circle.call_args_list
                      if call.args[2] == self.dgn.levels[M.LEVELS["crash"]] and call.args[-1] is True]
        self.assertEqual(marker_rgb, [M.SEV_RGB["K"]])
        out = self.shapefile_dir()
        with shapefile.Reader(str(next(out.glob("crashes_*.shp")))) as crashes:
            rows = [r.as_dict() for r in crashes.records()]
        mapped = [r for r in rows if r["MAP_HEX"]]
        self.assertEqual(len(mapped), 2)   # coincident K + O share the drawn K marker color
        for r in mapped:
            self.assertEqual((r["MAP_SEV"], r["MAP_HEX"], r["MAP_R"], r["MAP_G"], r["MAP_B"]),
                             ("K", "#FF0000", 255, 0, 0))
            self.assertEqual(r["MAP_COLOR"], "Red")
        self.assertEqual(sorted(r["SEV_NORM"] for r in mapped), ["K", "O"])
        layer = json.loads(next(out.glob("crashes_*.lyrx")).read_text())
        definition = layer["layerDefinitions"][0]
        self.assertEqual(definition["featureTable"]["dataConnection"]["workspaceFactory"], "Shapefile")
        self.assertEqual(definition["featureTable"]["dataConnection"]["workspaceConnectionString"],
                         "DATABASE=" + str(out))
        renderer = definition["renderer"]
        self.assertEqual(renderer["fields"], ["MAP_SEV"])
        classes = renderer["groups"][0]["classes"]
        self.assertEqual([c["values"][0]["fieldValues"] for c in classes], [["K"]])
        fill = classes[0]["symbol"]["symbol"]["symbolLayers"][0]["markerGraphics"][0]["symbol"]["symbolLayers"][0]
        self.assertEqual(fill["color"]["values"], [255, 0, 0, 100])
        combined = json.loads((out / M.LAYER_FILE_ALL).read_text())
        self.assertEqual([d["name"] for d in combined["layerDefinitions"]],
                         ["VDOT intersections", "Crashes", "Selected route", "County boundary"])
        _, manifest = self.read_manifest()
        self.assertEqual(manifest["symbology"]["crash_colors"]["K"], "#FF0000")
        import xml.etree.ElementTree as ET
        ns = {"k": "http://www.opengis.net/kml/2.2"}
        kml_dir = pathlib.Path(self.ui.kml_dir)
        doc = ET.parse(str(kml_dir / M.KML_FILE_ALL)).getroot()
        self.assertEqual([f.findtext("k:name", namespaces=ns) for f in doc.iter("{%s}Folder" % ns["k"])],
                         ["County boundary", "Selected route", "Crashes", "VDOT intersections"])
        crash_marks = [p for p in doc.iter("{%s}Placemark" % ns["k"]) if p.findtext("k:name", namespaces=ns)
                       .startswith("Crash ")]
        self.assertEqual(len(crash_marks), 2)
        styles = {s.get("id"): s for s in doc.iter("{%s}Style" % ns["k"])}
        for mark in crash_marks:
            style = styles[mark.findtext("k:styleUrl", namespaces=ns).lstrip("#")]
            self.assertEqual(style.findtext("k:IconStyle/k:color", namespaces=ns), "ff0000ff")  # #FF0000
        with M.zipfile.ZipFile(str(kml_dir / M.KML_FILE_KMZ)) as kmz:
            self.assertEqual(kmz.read("doc.kml").decode("utf-8"), (kml_dir / M.KML_FILE_ALL).read_text("utf-8"))

    def test_uncolored_light_theme_shapefile_uses_single_drawn_color(self):
        import shapefile
        self.options.update(color=False, theme="Light / print")
        M.main()
        out = self.shapefile_dir()
        with shapefile.Reader(str(next(out.glob("crashes_*.shp")))) as crashes:
            hexes = {r["MAP_HEX"] for r in crashes.records() if r["MAP_HEX"]}
        self.assertEqual(hexes, {M.rgb_hex(M.single_crash_rgb(True))})
        with shapefile.Reader(str(next(out.glob("intersections_*.shp")))) as points:
            self.assertEqual(points.record(0)["MAP_HEX"], M.rgb_hex(M.intersection_map_rgb(True)))

    def test_gcs_mismatch_can_cancel_shapefiles(self):
        self.ui.yesno = lambda text: "active DGN" not in text
        with patch.object(self.dgn, "inspect", return_value={
                "file": str(self.dgn_path), "model": "Design", "gcs": "VA83-NF | north",
                "master_units": "m", "is3d": False}):
            M.main()
        self.assertIsNone(self.ui.shapefile_dir)
        self.assertFalse(self.shapefile_dir().exists())


class ShapefileExportTests(unittest.TestCase):
    def test_old_runs_rebuild_drawn_colors_from_severity(self):
        features = [{"type": "Feature", "geometry": {"type": "Point", "coordinates": [1, 2]},
                     "properties": {"_SEV_NORM": s}} for s in ("O", "A", "C")]
        features[2]["geometry"]["coordinates"] = [3, 4]
        M.assign_map_colors(features, {"appearance": {"theme": "Light / print"}, "colorized": True})
        self.assertEqual([f["properties"]["_MAP_SEV"] for f in features], ["A", "A", "C"])
        self.assertEqual(features[2]["properties"]["_MAP_HEX"], M.rgb_hex((20, 75, 180)))

    def test_projection_failure_is_not_silently_written(self):
        def project(lon, lat):
            raise RuntimeError("DGN GCS projection failed")
        with tempfile.TemporaryDirectory() as folder:
            (pathlib.Path(folder) / "crashes_t.geojson").write_text(json.dumps({"type": "FeatureCollection",
                "features": [{"type": "Feature", "properties": {},
                              "geometry": {"type": "Point", "coordinates": [1, 2]}}]}))
            with self.assertRaisesRegex(RuntimeError, "projection failed"):
                M.export_shapefiles(folder, {"project": project, "wkt": FAKE_WKT, "label": "x"})
            self.assertEqual(sorted(p.name for p in pathlib.Path(folder).iterdir()), ["crashes_t.geojson"])

    def test_layers_round_trip_through_independent_reader(self):
        try:
            import shapefile
        except ImportError:
            self.skipTest("pyshp not installed")
        with tempfile.TemporaryDirectory() as folder:
            run = pathlib.Path(folder) / "run_test"
            run.mkdir()
            layers = {
                "county_t": [{"type": "Feature", "properties": {"NAME": "Test", "STCOFIPS": "51001"},
                              "geometry": M.county_geojson([SQUARE])}],
                "road_t": [{"type": "Feature", "properties": {"RTE_BASE": "700", "RTE_NM": ["A", "B"]},
                            "geometry": {"type": "MultiLineString",
                                         "coordinates": [[[0, 0], [1, 1]], [[2, 2], [3, 3], [4, 3]]]}}],
                "crashes_t": [{"type": "Feature", "geometry": {"type": "Point", "coordinates": [-82.5, 36.7]},
                               "properties": {"_DGN_ELEMENT_ID": 42, "CRASH_SEVERITY": "K", "LAT": 36.712345,
                                              "Ünïcode name too long": "Rich Valley Rd – é", "FLAG": True,
                                              "DOCUMENT_NBR": "1"}},
                              {"type": "Feature", "geometry": None,
                               "properties": {"_DGN_ELEMENT_ID": None, "CRASH_SEVERITY": "A", "LAT": None,
                                              "DOCUMENT_NBR": "2", "FLAG": False}}],
            }
            for name, features in layers.items():
                (run / (name + ".geojson")).write_text(json.dumps(
                    {"type": "FeatureCollection", "features": features}), encoding="utf-8")
            (run / "manifest_t.json").write_text("{}")
            self.assertEqual(M.latest_run_dir(folder), str(run))
            target, summary = M.export_shapefiles(str(run))
            target, summary = M.export_shapefiles(str(run))  # re-run replaces cleanly
            self.assertEqual(sorted(p.name for p in run.iterdir() if p.name.startswith(".")), [])
            out = pathlib.Path(target)
            with shapefile.Reader(str(out / "county_t")) as county:
                self.assertEqual(county.shapeType, shapefile.POLYGON)
                self.assertLess(M.ring_area(county.shape(0).points), 0)  # exterior is clockwise
            with shapefile.Reader(str(out / "road_t")) as road:
                self.assertEqual(road.shapeType, shapefile.POLYLINE)
                self.assertEqual(list(road.shape(0).parts), [0, 2])
                self.assertEqual(road.record(0)["RTE_NM"], "A; B")
            with shapefile.Reader(str(out / "crashes_t"), encoding="utf-8") as crashes:
                self.assertEqual(crashes.shapeType, shapefile.POINT)
                self.assertEqual([tuple(p) for p in crashes.shape(0).points], [(-82.5, 36.7)])
                self.assertEqual(crashes.shape(1).shapeType, shapefile.NULL)
                names = [f[0] for f in crashes.fields[1:]]
                self.assertEqual(names, ["DGN_ELEMEN", "CRASH_SEVE", "LAT", "N_CODE_NAM", "FLAG", "DOCUMENT_N"])
                first, second = crashes.record(0), crashes.record(1)
                self.assertEqual((first["DGN_ELEMEN"], first["LAT"], first["FLAG"]), (42, 36.712345, True))
                self.assertEqual(first["N_CODE_NAM"], "Rich Valley Rd – é")
                self.assertEqual((second["DGN_ELEMEN"], second["FLAG"], second["DOCUMENT_N"]), (None, False, "2"))
            self.assertIn("WGS_1984", (pathlib.Path(target) / "crashes_t.prj").read_text())
            self.assertEqual(summary["crashes_t"]["null_geometry"], 1)

    def test_field_names_are_unique_and_text_is_truncated_safely(self):
        fields = M.dbf_fields([{"ABCDEFGHIJ1": "x", "ABCDEFGHIJ2": "y", "1st": "é" * 300}])
        self.assertEqual([f[1] for f in fields], ["ABCDEFGHIJ", "ABCDEFGHI1", "F_1ST"])
        self.assertEqual(fields[2][3], 254)
        self.assertEqual(len(M.dbf_cell("é" * 300, "C", 254, 0)), 254)
        self.assertEqual(M.dbf_cell("é" * 300, "C", 254, 0).rstrip().decode("utf-8"), "é" * 127)

    def test_missing_exports_is_a_clear_error(self):
        with tempfile.TemporaryDirectory() as folder:
            self.assertIsNone(M.latest_run_dir(folder))
            with self.assertRaises(ValueError):
                M.export_shapefiles(folder)


class KmlExportTests(unittest.TestCase):
    def test_kml_layers_geometry_styles_and_escaping(self):
        import xml.etree.ElementTree as ET
        ns = "{http://www.opengis.net/kml/2.2}"
        with tempfile.TemporaryDirectory() as folder:
            run = pathlib.Path(folder) / "run_test"
            run.mkdir()
            layers = {
                "county_t": [{"type": "Feature", "properties": {"NAMELSAD": "Test County", "_MAP_HEX": "#808080"},
                              "geometry": M.county_geojson([SQUARE])}],
                "road_t": [{"type": "Feature", "properties": {"RTE_NM": ["SR 700 <A&B>"], "_MAP_HEX": "#28BE96"},
                            "geometry": {"type": "MultiLineString",
                                         "coordinates": [[[0, 0], [1, 1]], [[2, 2], [3, 3]]]}}],
                "crashes_t": [{"type": "Feature", "geometry": {"type": "Point", "coordinates": [-82.5, 36.7]},
                               "properties": {"DOCUMENT_NBR": "1", "_SEV_NORM": "A", "CRASH_DT": 1609459200000,
                                              "_DGN_ELEMENT_ID": 42}},
                              {"type": "Feature", "geometry": None, "properties": {"DOCUMENT_NBR": "2"}}],
                "intersections_t": [{"type": "Feature", "geometry": {"type": "Point", "coordinates": [-82.4, 36.6]},
                                     "properties": {M.INTERSECTION_DESCRIPTION: "SR 700 & SR 701",
                                                    "_MAP_HEX": "#00E6DC"}}],
            }
            for name, features in layers.items():
                (run / (name + ".geojson")).write_text(json.dumps(
                    {"type": "FeatureCollection", "features": features}), encoding="utf-8")
            (run / "manifest_t.json").write_text(json.dumps({"county": {"name": "Test County"},
                                                             "road_input": "700", "years": [2021, 2023],
                                                             "appearance": {"theme": "Dark CAD"},
                                                             "colorized": True}))
            M.export_kml(str(run))
            target, summary = M.export_kml(str(run))   # re-run replaces cleanly
            self.assertEqual(sorted(p.name for p in run.iterdir() if p.name.startswith(".")), [])
            out = pathlib.Path(target)
            self.assertEqual(summary["crashes_t"], {"features": 1, "skipped": 1, "file": "crashes_t.kml"})
            for name in list(layers):
                ET.parse(str(out / (name + ".kml")))
            doc = ET.parse(str(out / M.KML_FILE_ALL)).getroot()
            self.assertIn("Test County - 700 - 2021-2023", doc.find(ns + "Document").findtext(ns + "name"))
            marks = {p.findtext(ns + "name"): p for p in doc.iter(ns + "Placemark")}
            self.assertIn("SR 700 <A&B>", marks)
            crash = marks["Crash 1 (A - %s)" % M.SEV_LABEL["A"]]
            self.assertEqual(crash.findtext(ns + "Point/" + ns + "coordinates"), "-82.50000000,36.70000000,0")
            self.assertEqual(crash.findtext(ns + "TimeStamp/" + ns + "when"), "2021-01-01")
            self.assertIn("2021-01-01", crash.findtext(ns + "description"))
            self.assertNotIn("DGN_ELEMENT_ID", crash.findtext(ns + "description"))
            self.assertEqual(len(marks["Test County"].findall(".//" + ns + "outerBoundaryIs")), 1)
            self.assertEqual(len(marks["SR 700 <A&B>"].findall(".//" + ns + "LineString")), 2)
            styles = {s.get("id"): s for s in doc.iter(ns + "Style")}
            crash_style = styles[crash.findtext(ns + "styleUrl")[1:]]
            self.assertEqual(crash_style.findtext(ns + "IconStyle/" + ns + "color"),
                             M.kml_color(M.rgb_hex(M.SEV_RGB["A"])))
            self.assertEqual(M.kml_color("#112233"), "ff332211")

    def test_missing_exports_is_a_clear_error(self):
        with tempfile.TemporaryDirectory() as folder:
            with self.assertRaises(ValueError):
                M.export_kml(folder)


class ExportFolderAndDefaultsTests(unittest.TestCase):
    BASE = {"county": "Washington", "road": "700"}

    def test_defaults_used_when_missing_or_blank(self):
        for extra in ({}, {"marker_ft": "", "text_ft": "  "}):
            opts = M.validate_options(dict(self.BASE, **extra), r"C:\out")
            self.assertEqual((opts["marker_ft"], opts["text_ft"]), (50.0, 130.0))
        self.assertEqual((M.fmt_ft(M.DEFAULT_MARKER_FT), M.fmt_ft(M.DEFAULT_TEXT_FT)), ("50", "130"))

    def test_chosen_folder_is_normalized_and_used(self):
        opts = M.validate_options(dict(self.BASE, output_dir='"D:/GIS/Crash Out/"'), r"C:\default")
        self.assertEqual(opts["output_dir"], r"D:\GIS\Crash Out")
        self.assertEqual(M.validate_options(dict(self.BASE, output_dir=" "), r"C:\default")["output_dir"],
                         r"C:\default")
        with self.assertRaises(ValueError):
            M.validate_options(dict(self.BASE, output_dir="relative\\dir"), r"C:\default")

    def test_prepare_and_existing_parent(self):
        with tempfile.TemporaryDirectory() as tmp:
            target = pathlib.Path(tmp, "a", "b")
            self.assertEqual(M.existing_parent(str(target)), tmp)
            self.assertEqual(M.prepare_output_dir(str(target)), str(target))
            self.assertTrue(target.is_dir())
            blocker = pathlib.Path(tmp, "file.txt")
            blocker.write_text("x")
            with self.assertRaises(OSError):
                M.prepare_output_dir(str(blocker / "sub"))

    def test_browse_selection_used_even_with_stale_default_tk_root(self):
        try:
            import tkinter
            stale = tkinter.Tk()
        except Exception as e:
            self.skipTest("Tk unavailable: %s" % e)
        stale.withdraw()
        ui = None
        try:
            ui = M.UI()
            if not ui.tk:
                self.skipTest("Tk unavailable")
            with tempfile.TemporaryDirectory() as tmp:
                chosen = pathlib.Path(tmp, "picked").as_posix()
                ui.fd = types.SimpleNamespace(askdirectory=lambda **kw: chosen)

                def buttons(widget):
                    for child in widget.winfo_children():
                        if child.winfo_class() in ("TButton", "Button"):
                            yield child
                        yield from buttons(child)

                def drive():
                    by_text = {b.cget("text"): b for b in buttons(ui.tk)}
                    by_text["Browse..."].invoke()
                    by_text["Reset to defaults"].invoke()
                    combos = [w for w in ui.tk.winfo_children()[0].winfo_children()
                              if w.winfo_class() == "TCombobox"]
                    entries = [w for w in ui.tk.winfo_children()[0].winfo_children()
                               if w.winfo_class() == "TEntry"]
                    self.assertEqual(len(combos), 2)          # county and road; no theme picker
                    county = ui.dropdowns["county"]
                    county.search("ash")
                    seen["matches"] = (list(county.items), county.visible)
                    county.pick(0)
                    seen["picked"] = (combos[0].get(), county.visible)
                    combos[0].delete(0, "end")
                    combos[0].insert(0, "Washington")
                    combos[1].insert(0, "700")
                    create = by_text["Create Map"]
                    create.update_idletasks()
                    seen["order"] = [b.cget("text") for b in sorted(buttons(create.master), key=lambda b: b.winfo_x())]
                    seen["bg"] = create.cget("bg").lower()
                    create.invoke()

                seen = {}
                ui.tk.after(50, drive)
                opts = ui.collect({"file": "x.dgn", "model": "Default", "gcs": "VA"}, ["Scott", "Washington"],
                                  None, str(pathlib.Path(tmp, "default")))
                self.assertEqual(seen["matches"], (["Washington"], True))
                self.assertEqual(seen["picked"], ("Washington", False))
                self.assertEqual(opts["county"], "Washington")
                self.assertEqual(opts["output_dir"], str(pathlib.Path(chosen)))
                self.assertTrue(pathlib.Path(chosen).is_dir())
                self.assertEqual((opts["marker_ft"], opts["text_ft"]), (50.0, 130.0))
                self.assertEqual((opts["label_collision"], opts["label_intersections"]), (True, False))
                self.assertEqual((opts["label_mileposts"], opts["milepost_interval"]), (True, 0.5))
                self.assertEqual(seen["order"][0], "Create Map")
                self.assertEqual(seen["bg"], M.CREATE_BUTTON_BG.lower())
        finally:
            if ui:
                ui.close()
            stale.destroy()


if __name__ == "__main__":
    unittest.main()
