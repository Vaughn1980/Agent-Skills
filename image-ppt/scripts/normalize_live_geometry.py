#!/usr/bin/env python3
"""Normalize schema-3 SVG geometry caches for the native live PowerPoint worker.

No Office or network is used. Unsupported fills are noded/polygonized using the
*original* contour winding. Every stroke becomes a true filled vector outline,
including SVG caps, joins and miter-limit fallback. Ordinary supported fills keep
their cubic curves. The public API is normalize(cache, tolerance=0.02).

Tolerance is in source/viewBox units. Cubic subdivision uses a convex-hull chord
bound, circular buffers use a sagitta bound, and every approximated region is
compared to an independently finer subdivision before it is accepted. It is a
bounded vector approximation, not an exact curve conversion or raster fallback.
"""
from __future__ import annotations

import argparse
import copy
import importlib.util
import json
import math
import os
import sys
import tempfile
from pathlib import Path

from shapely import constrained_delaunay_triangles
from shapely.geometry import GeometryCollection, LineString, Point, Polygon
from shapely.geometry.polygon import orient
from shapely.ops import polygonize, unary_union
from shapely.strtree import STRtree


def _finite(value):
    value = float(value)
    if not math.isfinite(value):
        raise ValueError("Non-finite geometry is not supported")
    return value


def _pair(value):
    if len(value) != 2:
        raise ValueError("Each a/l/r value must be a coordinate pair")
    return (_finite(value[0]), _finite(value[1]))


def _distance_segment(p, a, b):
    dx, dy = b[0]-a[0], b[1]-a[1]
    length = dx*dx+dy*dy
    t = max(0., min(1., ((p[0]-a[0])*dx+(p[1]-a[1])*dy)/length)) if length else 0.
    return math.hypot(p[0]-a[0]-t*dx, p[1]-a[1]-t*dy)


def _mid(a, b):
    return ((a[0]+b[0])/2, (a[1]+b[1])/2)


def _cubic(a, b, c, d, tolerance, output, depth=0):
    error = max(_distance_segment(b, a, d), _distance_segment(c, a, d))
    if error <= tolerance:
        output.append(d)
        return
    if depth >= 32:
        raise ValueError("Cubic subdivision exceeded its depth budget; no approximation was emitted")
    ab, bc, cd = _mid(a, b), _mid(b, c), _mid(c, d)
    abc, bcd = _mid(ab, bc), _mid(bc, cd)
    m = _mid(abc, bcd)
    _cubic(a, ab, abc, m, tolerance, output, depth+1)
    _cubic(m, bcd, cd, d, tolerance, output, depth+1)


def _flatten(subpath, tolerance, fill=False):
    nodes = subpath.get("points", [])
    if not nodes:
        return []
    points = [{k: _pair(p[k]) for k in ("a", "l", "r")} for p in nodes]
    result = [points[0]["a"]]
    count = len(points)
    for i in range(1, count + int(bool(subpath.get("closed")))):
        prev, current = points[(i-1) % count], points[i % count]
        _cubic(prev["a"], prev["r"], current["l"], current["a"], tolerance, result)
    if fill and result[-1] != result[0]:
        # SVG's implicit fill closure is straight; it does not close the stroke.
        result.append(result[0])
    result = [p for i, p in enumerate(result) if i == 0 or p != result[i-1]]
    return result


def _winding(coords, q):
    winding = 0
    x, y = q
    for a, b in zip(coords, coords[1:]):
        cross = (b[0]-a[0])*(y-a[1])-(x-a[0])*(b[1]-a[1])
        if a[1] <= y < b[1] and cross > 0:
            winding += 1
        elif b[1] <= y < a[1] and cross < 0:
            winding -= 1
    return winding


def _fill_region(subpaths, rule, flatness):
    contours = [_flatten(s, flatness, fill=True) for s in subpaths]
    contours = [p for p in contours if len(p) >= 4]
    if not contours:
        return GeometryCollection()
    # Noding removes line duplicates; winding intentionally uses unmodified
    # source contours so same-direction overlap and evenodd multiplicity survive.
    graph = unary_union([LineString(p) for p in contours])
    selected = []
    for face in polygonize(graph):
        q = face.representative_point()
        w = sum(_winding(p, (q.x, q.y)) for p in contours)
        if (w != 0) if rule == "nonzero" else (w % 2 != 0):
            selected.append(face)
    return unary_union(selected) if selected else GeometryCollection()


def _quad_segments(radius, arc_error):
    if radius <= arc_error:
        return 1
    angle = math.acos(max(-1., min(1., 1.-arc_error/radius)))
    result = max(1, math.ceil(math.pi/(4*angle)))
    if result > 65536:
        raise ValueError("Stroke arc subdivision exceeds its safety budget")
    return result


def _miter_additions(coords, radius, limit, closed):
    """SVG miter-limit is a bevel fallback, not GEOS's clipped long miter."""
    if len(coords) < 3:
        return []
    points = coords[:-1] if closed and coords[0] == coords[-1] else coords
    result = []
    indices = range(len(points)) if closed else range(1, len(points)-1)
    for i in indices:
        a, p, b = points[(i-1) % len(points)], points[i], points[(i+1) % len(points)]
        v, w = (p[0]-a[0], p[1]-a[1]), (b[0]-p[0], b[1]-p[1])
        lv, lw = math.hypot(*v), math.hypot(*w)
        if not lv or not lw:
            continue
        u, z = (v[0]/lv, v[1]/lv), (w[0]/lw, w[1]/lw)
        cross = u[0]*z[1]-u[1]*z[0]
        den = 1+u[0]*z[0]+u[1]*z[1]
        if abs(cross) <= 1e-14 or den <= 1e-15:
            continue
        ratio = math.sqrt(2/den)
        if ratio > limit + 1e-12:
            continue
        sign = -1 if cross > 0 else 1
        n0, n1 = (-u[1]*sign, u[0]*sign), (-z[1]*sign, z[0]*sign)
        o0, o1 = (p[0]+n0[0]*radius, p[1]+n0[1]*radius), (p[0]+n1[0]*radius, p[1]+n1[1]*radius)
        m = (p[0]+(n0[0]+n1[0])*radius/den, p[1]+(n0[1]+n1[1])*radius/den)
        # Include the center vertex so the join overlaps the base stroke by an
        # area, instead of relying on floating-point coincident boundary edges.
        result.append(Polygon([p, o0, m, o1]))
    return result


def _stroke_region(subpaths, paint, flatness, arc_error):
    width = _finite(paint.get("strokeWidth", 1))
    if width < 0:
        raise ValueError("Negative stroke width")
    if width == 0:
        return GeometryCollection()
    radius = width/2
    cap = str(paint.get("strokeCap") or "butt")
    join = str(paint.get("strokeJoin") or "miter")
    if cap not in {"butt", "round", "square"} or join not in {"miter", "round", "bevel"}:
        raise ValueError(f"Unsupported SVG stroke cap/join: {cap}/{join}")
    limit = _finite(paint.get("strokeMiterLimit", 4))
    if limit < 1:
        raise ValueError("SVG stroke-miterlimit must be at least 1")
    q = _quad_segments(radius, arc_error)
    parts = []
    for subpath in subpaths:
        coords = _flatten(subpath, flatness, fill=False)
        if len(coords) < 2:
            if coords and cap == "round":
                parts.append(Point(coords[0]).buffer(radius, quad_segs=q))
            elif coords and cap == "square":
                x, y = coords[0]
                parts.append(Polygon([(x-radius,y-radius), (x+radius,y-radius), (x+radius,y+radius), (x-radius,y+radius)]))
            continue
        line = LineString(coords)
        shape = line.buffer(radius, quad_segs=q, cap_style={"butt":"flat", "round":"round", "square":"square"}[cap], join_style="bevel" if join == "miter" else join)
        if join == "miter":
            shape = unary_union([shape, *_miter_additions(coords, radius, limit, bool(subpath.get("closed")))])
        parts.append(shape)
    # A path's stroke is one coverage region, including overlapping subpaths.
    return unary_union(parts) if parts else GeometryCollection()


def _polygons(geometry):
    if geometry.is_empty:
        return []
    if geometry.geom_type == "Polygon":
        return [geometry]
    result = []
    for child in getattr(geometry, "geoms", []):
        result.extend(_polygons(child))
    return result


def _ring_safe(coords, worker_tolerance):
    if len(coords) < 4 or not LineString(coords).is_simple:
        return False
    if abs(Polygon(coords).area) * 2 <= worker_tolerance**2:
        return False
    segments = [LineString([a,b]) for a,b in zip(coords, coords[1:])]
    tree = STRtree(segments)
    count = len(segments)
    for i, segment in enumerate(segments):
        for j in tree.query(segment, predicate="dwithin", distance=worker_tolerance*3):
            j = int(j)
            if j <= i or j == i+1 or (i == 0 and j == count-1):
                continue
            return False
    return True


def _polygon_safe(poly, worker_tolerance):
    rings = [poly.exterior, *poly.interiors]
    if not poly.is_valid or any(not _ring_safe(list(r.coords), worker_tolerance) for r in rings):
        return False
    return all(a.distance(b) > worker_tolerance*3 for i,a in enumerate(rings) for b in rings[i+1:])


def _supported_fill(subpaths, worker_tolerance):
    if not subpaths or not all(s.get("closed") for s in subpaths):
        return False
    coords = [_flatten(s, worker_tolerance, fill=True) for s in subpaths]
    if any(not _ring_safe(p, worker_tolerance) for p in coords):
        return False
    boundaries = [LineString(p) for p in coords]
    return all(a.distance(b) > worker_tolerance*3 for i,a in enumerate(boundaries) for b in boundaries[i+1:])


def _region_error(a, b):
    if a.is_empty and b.is_empty:
        return 0.
    if a.is_empty or b.is_empty:
        return math.inf
    return a.boundary.hausdorff_distance(b.boundary)


def _approximate(make_region, tolerance):
    flatness = arc_error = tolerance/4
    for attempt in range(9):
        result = make_region(flatness, arc_error)
        reference = make_region(flatness/16, arc_error/16)
        error = _region_error(result, reference)
        if error <= tolerance*.75:
            return result, {"curve_flatness_bound": flatness, "arc_sagitta_bound": arc_error,
                            "reference_flatness": flatness/16, "reference_arc_sagitta": arc_error/16,
                            "reference_boundary_hausdorff": error, "refinement_rounds": attempt,
                            "reference_symmetric_difference_area": result.symmetric_difference(reference).area}
        flatness /= 2
        arc_error /= 2
    raise ValueError(f"Cannot meet the requested approximation tolerance {tolerance}")


def _native_pieces(region, worker_tolerance, tolerance):
    pieces, triangulated, simplification_error = [], 0, 0.
    for polygon in _polygons(region):
        if _polygon_safe(polygon, worker_tolerance):
            pieces.append(polygon)
            continue
        # Boolean operations often leave sub-micron collinear join fragments.
        # Remove those with an explicitly budgeted, topology-preserving step.
        simplified = polygon.simplify(tolerance/4, preserve_topology=True)
        error = polygon.boundary.hausdorff_distance(simplified.boundary)
        if error <= tolerance/4:
            polygon = simplified
            simplification_error = max(simplification_error, error)
        if _polygon_safe(polygon, worker_tolerance):
            pieces.append(polygon)
            continue
        # Touching holes/pinches cannot share a native Boolean. Exact constrained
        # triangles partition the region without painting over a hole or overlaps.
        triangles = _polygons(constrained_delaunay_triangles(polygon))
        if not triangles or any(not _polygon_safe(p, worker_tolerance) for p in triangles):
            raise ValueError("Normalized region contains features below the native worker's numerical tolerance")
        delta = unary_union(triangles).symmetric_difference(polygon).area
        if delta > max(1e-12, polygon.area*1e-11):
            raise ValueError("Constrained triangulation changed filled coverage")
        pieces.extend(triangles)
        triangulated += 1
    return pieces, triangulated, simplification_error


def _subpath(coords):
    pts = list(coords)[:-1]
    return {"closed": True, "points": [{"a": [x,y], "l": [x,y], "r": [x,y], "t": "corner"} for x,y in pts]}


def _polygon_paths(polygon):
    polygon = orient(polygon, sign=1)
    return [_subpath(polygon.exterior.coords), *[_subpath(r.coords) for r in polygon.interiors]]


def _batches(cache, atoms):
    if not atoms:
        return []
    # Reuse the package's canonical batching contract without changing it.
    spec = importlib.util.spec_from_file_location("_image_ppt_batch_contract", Path(__file__).with_name("prepare_geometry_cache.py"))
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    result = module.build_batches(atoms, str(cache.get("job_id", "live_normalized")),
                                  int(cache.get("min_batch_size", 20)), int(cache.get("max_batch_size", 50)),
                                  int(cache.get("complex_point_threshold", 320)), int(cache.get("max_batch_points", 2200)))
    module.validate_batch_contract(result, atoms, int(cache.get("min_batch_size", 20)), int(cache.get("max_batch_size", 50)), int(cache.get("complex_point_threshold", 320)))
    return result


def normalize(cache: dict, tolerance: float = 0.02) -> tuple[dict, dict]:
    """Return a new cache and auditable report; never mutate the input dict."""
    tolerance = _finite(tolerance)
    if tolerance <= 0:
        raise ValueError("tolerance must be positive")
    if int(cache.get("schema_version", 0)) != 3:
        raise ValueError("Expected geometry cache schema_version=3")
    view = [_finite(v) for v in cache["view_box"]]
    if len(view) != 4 or min(view[2:]) <= 0:
        raise ValueError("Invalid view_box")
    worker_tolerance = max(.00001, max(view[2:])*.000001)
    source = cache.get("atoms", [])
    if any("sourceSubpathIndex" in a for a in source):
        raise ValueError("REBUILD_CACHE_REQUIRED: legacy split contours cannot be reconstructed safely")
    drawing_order = [int(i) for b in cache.get("batches", []) for i in b["atom_indices"]] or list(range(len(source)))
    if sorted(drawing_order) != list(range(len(source))):
        raise ValueError("Cache batches must reference every atom exactly once")
    output, mappings, used_names = [], [], set()

    def append_atom(atom, record, role, paint_index=None, piece_index=None):
        atom = copy.deepcopy(atom)
        name = str(atom.get("objectName") or "IMAGE_PPT_LIVE")
        stem, k = name, 1
        while name in used_names:
            name = f"{stem}_{k}"
            k += 1
        used_names.add(name)
        atom["objectName"] = name
        atom["index"] = len(output)
        output.append(atom)
        record["outputs"].append({"atom_index": atom["index"], "objectName": name, "role": role, "paint_part_index": paint_index, "piece_index": piece_index})

    for source_index in drawing_order:
        atom = source[source_index]
        record = {"source_atom_index": source_index, "sourceId": atom.get("sourceId"), "source_objectName": atom.get("objectName"), "outputs": [], "operations": []}
        mappings.append(record)
        if atom.get("kind") == "text":
            append_atom(atom, record, "unchanged_text")
            continue
        if atom.get("kind") != "path":
            raise ValueError(f"Unsupported atom kind: {atom.get('kind')}")
        subpaths = atom.get("subpaths", [])
        if not subpaths:
            raise ValueError("Path atom has no subpaths")
        fill_supported = None
        paints = atom.get("paintParts", [])
        if len(paints) == 1 and not paints[0].get("stroked") and paints[0].get("filled"):
            fill_supported = _supported_fill(subpaths, worker_tolerance)
            if fill_supported:
                append_atom(atom, record, "unchanged_fill")
                continue
        for pi, paint in enumerate(paints):
            if paint.get("filled"):
                rule = str(paint.get("fillRule") or "nonzero")
                if rule not in {"nonzero", "evenodd"}:
                    raise ValueError(f"Unsupported fill rule: {rule}")
                if fill_supported is None:
                    fill_supported = _supported_fill(subpaths, worker_tolerance)
                if fill_supported:
                    filled = copy.deepcopy(atom)
                    filled["objectName"] = str(atom.get("objectName", "PATH"))+f"__LN_P{pi:03d}_FILL"
                    filled["paintParts"] = [dict(copy.deepcopy(paint), stroked=False, strokeColor=None)]
                    append_atom(filled, record, "preserved_curve_fill", pi)
                else:
                    region, metrics = _approximate(lambda e, arc: _fill_region(subpaths, rule, e), tolerance)
                    try:
                        pieces, tessellated, simplify_error = _native_pieces(region, worker_tolerance, tolerance)
                    except ValueError as error:
                        raise ValueError(f"Source atom {source_index} ({atom.get('sourceId')}) fill {pi}: {error}") from error
                    metrics["native_simplification_boundary_hausdorff"] = simplify_error
                    metrics["combined_reference_boundary_error_bound"] = metrics["reference_boundary_hausdorff"] + simplify_error
                    record["operations"].append({"role": "fill", "paint_part_index": pi, "source_fill_rule": rule, "source_implicit_closure": any(not s.get("closed") for s in subpaths), "area": region.area, "triangulated_polygons": tessellated, "approximation": metrics})
                    for piece_index, polygon in enumerate(pieces):
                        filled = copy.deepcopy(atom)
                        filled["objectName"] = str(atom.get("objectName", "PATH"))+f"__LN_P{pi:03d}_FILL_{piece_index:04d}"
                        filled["subpaths"] = _polygon_paths(polygon)
                        filled["paintParts"] = [dict(copy.deepcopy(paint), filled=True, stroked=False, strokeColor=None, fillRule="nonzero")]
                        filled["complexity"] = sum(len(s["points"]) for s in filled["subpaths"])
                        append_atom(filled, record, "normalized_fill", pi, piece_index)
            if paint.get("stroked"):
                region, metrics = _approximate(lambda e, arc: _stroke_region(subpaths, paint, e, arc), tolerance)
                try:
                    pieces, tessellated, simplify_error = _native_pieces(region, worker_tolerance, tolerance)
                except ValueError as error:
                    raise ValueError(f"Source atom {source_index} ({atom.get('sourceId')}) stroke {pi}: {error}") from error
                metrics["native_simplification_boundary_hausdorff"] = simplify_error
                metrics["combined_reference_boundary_error_bound"] = metrics["reference_boundary_hausdorff"] + simplify_error
                record["operations"].append({"role": "stroke_outline", "paint_part_index": pi, "source_cap": paint.get("strokeCap", "butt"), "source_join": paint.get("strokeJoin", "miter"), "source_miter_limit": paint.get("strokeMiterLimit", 4), "source_width": paint.get("strokeWidth", 1), "source_non_scaling_stroke": bool(paint.get("nonScalingStroke")), "source_closed": [bool(s.get("closed")) for s in subpaths], "area": region.area, "triangulated_polygons": tessellated, "approximation": metrics})
                for piece_index, polygon in enumerate(pieces):
                    outlined = copy.deepcopy(atom)
                    outlined["objectName"] = str(atom.get("objectName", "PATH"))+f"__LN_P{pi:03d}_STROKE_{piece_index:04d}"
                    outlined["subpaths"] = _polygon_paths(polygon)
                    outlined["paintParts"] = [dict(copy.deepcopy(paint), filled=True, stroked=False, fillColor=copy.deepcopy(paint["strokeColor"]), strokeColor=None, fillRule="nonzero")]
                    outlined["complexity"] = sum(len(s["points"]) for s in outlined["subpaths"])
                    append_atom(outlined, record, "stroke_outline", pi, piece_index)

    normalized = copy.deepcopy(cache)
    normalized.update(atoms=output, total_atoms=len(output), batches=_batches(cache, output))
    report = {"ok": True, "tool": "normalize_live_geometry", "report_version": 1, "tolerance_svg_units": tolerance,
              "worker_tolerance_svg_units": worker_tolerance, "source_atom_count": len(source), "output_atom_count": len(output),
              "atom_count_change": len(output)-len(source), "approximated_region_count": sum(len(m["operations"]) for m in mappings),
              "rasterized": False, "hole_strategy": "opposite-winding vector inner contours; constrained partition only where worker numerical topology requires it",
              "stroke_strategy": "all SVG strokes expanded; miter-limit uses SVG bevel fallback", "paint_order": "source batch order, then each paint part fill before stroke",
              "error_method": "adaptive cubic control-hull flatness and circular sagitta bounds; region boundary measured against 16x finer reference",
              "mappings": mappings}
    normalized["live_normalization"] = {k: report[k] for k in ("tool", "report_version", "tolerance_svg_units", "source_atom_count", "output_atom_count", "rasterized")}
    return normalized, report


def _write_json(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix="."+path.stem+"-", suffix=".json", dir=path.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as stream:
            json.dump(value, stream, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
            stream.write("\n")
        os.replace(temporary, path)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input-cache", "--geometry-cache", dest="input_cache", type=Path, required=True)
    parser.add_argument("--output-cache", type=Path, required=True)
    parser.add_argument("--report", type=Path, required=True)
    parser.add_argument("--tolerance", type=float, default=.02)
    args = parser.parse_args()
    if len({p.resolve() for p in (args.input_cache, args.output_cache, args.report)}) != 3:
        parser.error("Input cache, output cache and report must be different files")
    result, report = normalize(json.loads(args.input_cache.read_text(encoding="utf-8")), args.tolerance)
    _write_json(args.output_cache, result)
    _write_json(args.report, report)
    print(json.dumps({"ok": True, "output_cache": str(args.output_cache.resolve()), "report": str(args.report.resolve()), "source_atoms": report["source_atom_count"], "output_atoms": report["output_atom_count"], "tolerance": args.tolerance}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as error:
        print(json.dumps({"ok": False, "error": str(error)}, ensure_ascii=False), file=sys.stderr)
        raise SystemExit(1)
