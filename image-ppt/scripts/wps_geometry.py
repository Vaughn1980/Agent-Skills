"""Convert remaining cubic contours to WPS-compatible native line anchors.

Call after normalize_live_geometry.normalize().  This module uses no Office,
network, rasterization, or geometry libraries.  Coordinates and the tolerance
are in source/viewBox units; atom count, paint, fill rules and order are kept.
"""
from __future__ import annotations

import copy
import math


def _pair(value):
    if len(value) != 2:
        raise ValueError("Each a/l/r value must be a coordinate pair")
    result = tuple(float(v) for v in value)
    if not all(math.isfinite(v) for v in result):
        raise ValueError("Non-finite WPS geometry is not supported")
    return result


def _distance_segment(point, start, end):
    dx, dy = end[0] - start[0], end[1] - start[1]
    denominator = dx * dx + dy * dy
    t = max(0., min(1., ((point[0] - start[0]) * dx +
                        (point[1] - start[1]) * dy) / denominator)) if denominator else 0.
    return math.hypot(point[0] - start[0] - t * dx,
                      point[1] - start[1] - t * dy)


def _mid(a, b):
    return ((a[0] + b[0]) / 2., (a[1] + b[1]) / 2.)


def _flatten(nodes, closed, tolerance):
    result = [nodes[0]["a"]]
    maximum_bound = 0.

    def cubic(a, b, c, d, depth=0):
        nonlocal maximum_bound
        # A Bezier lies inside its control-point convex hull.  Distance to
        # the chord segment is convex, so this bounds the entire curve.
        bound = max(_distance_segment(b, a, d), _distance_segment(c, a, d))
        if bound <= tolerance:
            maximum_bound = max(maximum_bound, bound)
            if d != result[-1]:
                result.append(d)
            return
        if depth >= 32:
            raise ValueError("WPS curve subdivision exceeded its depth budget")
        if len(result) > 2_000_000:
            raise ValueError("WPS curve subdivision exceeded its vertex budget")
        ab, bc, cd = _mid(a, b), _mid(b, c), _mid(c, d)
        abc, bcd = _mid(ab, bc), _mid(bc, cd)
        middle = _mid(abc, bcd)
        cubic(a, ab, abc, middle, depth + 1)
        cubic(middle, bcd, cd, d, depth + 1)

    count = len(nodes)
    for index in range(1, count + int(closed)):
        previous, current = nodes[(index - 1) % count], nodes[index % count]
        cubic(previous["a"], previous["r"], current["l"], current["a"])
    if closed and len(result) > 1 and result[-1] == result[0]:
        result.pop()
    return result, maximum_bound


def _cubic_area(nodes):
    """Signed area integral, translated to avoid large-coordinate cancellation."""
    origin = nodes[0]["a"]
    area = 0.
    for index, previous in enumerate(nodes):
        current = nodes[(index + 1) % len(nodes)]
        points = [previous["a"], previous["r"], current["l"], current["a"]]
        points = [(p[0] - origin[0], p[1] - origin[1]) for p in points]
        a, b, c, d = points
        x = [a[0], 3 * (b[0] - a[0]), 3 * (a[0] - 2 * b[0] + c[0]),
             -a[0] + 3 * b[0] - 3 * c[0] + d[0]]
        y = [a[1], 3 * (b[1] - a[1]), 3 * (a[1] - 2 * b[1] + c[1]),
             -a[1] + 3 * b[1] - 3 * c[1] + d[1]]
        area += sum((x[i] * j * y[j] - y[i] * j * x[j]) / (i + j)
                    for i in range(4) for j in range(1, 4)) / 2.
    return area


def _polygon_area(points):
    if len(points) < 3:
        return 0.
    ox, oy = points[0]
    return sum((a[0] - ox) * (b[1] - oy) - (b[0] - ox) * (a[1] - oy)
               for a, b in zip(points, points[1:] + points[:1])) / 2.


def adapt_for_wps(cache: dict, tolerance=0.02) -> tuple[dict, dict]:
    """Return a deep copy plus an audit report; never mutate the input cache.

    Only subpaths containing a non-anchor control handle are replaced.  Linear
    contours, normalized stroke outlines, text and metadata remain identical.
    De Casteljau subdivision preserves traversal direction and closed contours;
    closed nonzero-area contours are refined further if needed to retain their
    signed orientation and avoid collapsing a small hole.
    """
    tolerance = float(tolerance)
    if not math.isfinite(tolerance) or tolerance <= 0:
        raise ValueError("WPS curve tolerance must be finite and positive")
    if not isinstance(cache, dict) or not isinstance(cache.get("atoms"), list):
        raise ValueError("A geometry cache with an atoms list is required")
    output = copy.deepcopy(cache)
    report = {
        "host_application": "wps", "method": "adaptive-cubic-to-line-anchors",
        "tolerance_source_units": tolerance,
        "error_bound": "control-hull distance to each chord segment",
        "input_atoms": len(cache["atoms"]), "output_atoms": len(output["atoms"]),
        "curved_atoms": 0, "curved_subpaths": 0, "curved_segments": 0,
        "unchanged_linear_subpaths": 0, "emitted_line_vertices": 0,
        "max_accepted_chord_error": 0., "approximation_used": False,
        "rasterized": False, "text_preserved": True,
        "fill_rules_preserved": True, "source_mapping_preserved": True,
        "subpaths": [],
    }
    for atom_index, atom in enumerate(output["atoms"]):
        if atom.get("kind") != "path":
            continue
        atom_curved = False
        for subpath_index, subpath in enumerate(atom.get("subpaths", [])):
            raw_nodes = subpath.get("points", [])
            nodes = [{key: _pair(node[key]) for key in ("a", "l", "r")}
                     for node in raw_nodes]
            if not nodes or all(node["a"] == node["l"] == node["r"] for node in nodes):
                report["unchanged_linear_subpaths"] += 1
                continue
            closed = bool(subpath.get("closed"))
            curved_segments = sum(
                previous["r"] != previous["a"] or current["l"] != current["a"]
                for previous, current in
                ((nodes[(i - 1) % len(nodes)], nodes[i % len(nodes)])
                 for i in range(1, len(nodes) + int(closed))))
            source_area = _cubic_area(nodes) if closed else None
            effective_tolerance = tolerance
            for _ in range(33):
                coordinates, maximum_bound = _flatten(nodes, closed, effective_tolerance)
                output_area = _polygon_area(coordinates) if closed else None
                if not closed or source_area == 0 or (len(set(coordinates)) >= 3 and
                                                       source_area * output_area > 0):
                    break
                effective_tolerance /= 2.
            else:
                raise ValueError("WPS curve approximation would collapse or reverse a closed contour")
            subpath["points"] = [{key: list(point) for key in ("a", "l", "r")}
                                 for point in coordinates]
            atom_curved = True
            report["curved_subpaths"] += 1
            report["curved_segments"] += curved_segments
            report["emitted_line_vertices"] += len(coordinates)
            report["max_accepted_chord_error"] = max(report["max_accepted_chord_error"], maximum_bound)
            report["subpaths"].append({
                "atom_index": atom_index, "object_name": atom.get("objectName"),
                "source_id": atom.get("sourceId"), "subpath_index": subpath_index,
                "closed": closed, "input_vertices": len(nodes),
                "output_vertices": len(coordinates), "curved_segments": curved_segments,
                "max_accepted_chord_error": maximum_bound,
                "effective_tolerance_source_units": effective_tolerance,
                "source_signed_area": source_area, "output_signed_area": output_area,
            })
        report["curved_atoms"] += int(atom_curved)
    report["approximation_used"] = report["curved_subpaths"] > 0
    return output, report
