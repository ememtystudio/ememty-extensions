/**
 * Ememty Studio - Illustrator CEP extension host (Phase 2: Phase 1 tools + Auto Kern + Corner Sync + Pencil Sketch + Font Sync)
 * Construction core: Ememty Logo Construction Pro v7 (reference presets,
 * old layers auto-hide, selection guard). Phase 1 tools: lockup balance,
 * app icon, scale test, grid maker, studio looks.
 * Every panel call returns a JSON string: {ok:true,message} / {ok:false,error}
 *
 * MODULAR MAP (add features without breaking old ones):
 *   - Construction presets + builder .... emConstructionPreset / construction
 *   - Shared helpers (paint, layers) .... emRecolour, recolourDuplicate, guards
 *   - Phase 1 tools ..................... lockup, appIcon, scaleTest, gridMaker, studioLook
 *   - Phase 2 tools ..................... autoKern, cornerSync, pencilSketch, fontSync*, bentoGrid
 *   - Public API ........................ EmemtyStudio object at end of file
 * Release rule: bump EMEMTY_VERSION in index.html + manifest.xml +
 * CHANGELOG.txt together. Keep host ES3-safe (no let/const/arrow/JSON).
 */

/* Reference presets - exact values from script v7 applyStylePreset */
function emConstructionPreset(style, brandName) {
    var opt = {
        useGrid: false, useGeometric: false, useKeyline: false,
        gridMode: 2, columns: 10, rows: 3, minorDivisions: 1, majorEvery: 1,
        circleTolPct: 0.5, minRadius: 2, maxCircles: 8,
        centreMarks: true, radiusLabels: false, goldenGuide: false,
        alignmentLines: true, dashedCircles: false,
        showBounds: true, centreLines: false, clearSpace: true, clearSpacePct: 6.25,
        dimensions: false, extendEdges: true, minEdge: 36, lineTol: 0.5,
        angleTol: 1, angleLabels: false, diagonals: false,
        anchorMarkers: false, handles: false, minSizeShow: false, minSizeMm: 24,
        xDimensions: true, cornerSquares: 2, clusterBoxes: true,
        colourHex: "#111111", faintHex: "#B5B5B5", stroke: 0.5, opacity: 100,
        markerSize: 4, markerShape: 1, labels: false, labelSize: 9,
        units: 0, extent: 1, padding: 60, logoMode: 1, background: 1,
        hatchSpacing: 4, applyDupStroke: false, dupStroke: 1,
        presentationText: false, presentationHex: "#111111", hatchHex: "#8A8A8A",
        brandName: String(brandName || "").toUpperCase(),
        designerName: "ARAFAT HUSSEN"
    };
    if (style === "grid") {           // reference 1: R hatched sheet
        opt.useGrid = true; opt.useGeometric = true; opt.useKeyline = true;
        opt.rows = 3; opt.alignmentLines = false; opt.centreMarks = false;
        opt.dashedCircles = true; opt.maxCircles = 3;
        opt.showBounds = false; opt.clearSpace = false; opt.xDimensions = false;
        opt.minEdge = 40; opt.anchorMarkers = true;
        opt.colourHex = "#111111"; opt.faintHex = "#9A9A9A";
        opt.markerSize = 7; opt.markerShape = 1;
        opt.logoMode = 4; opt.hatchSpacing = 3;
        opt.applyDupStroke = true; opt.dupStroke = 0.75;
        opt.background = 3; opt.presentationText = false;
    } else if (style === "geometric") {  // reference 2: AIRS sheet
        opt.useGeometric = true; opt.useKeyline = true;
        opt.alignmentLines = true; opt.centreMarks = true;
        opt.showBounds = false; opt.clearSpace = false; opt.xDimensions = false;
        opt.minEdge = 36; opt.maxCircles = 8;
        opt.colourHex = "#8A8A8A"; opt.faintHex = "#C4C4C4"; opt.stroke = 0.4;
        opt.logoMode = 1; opt.background = 1; opt.presentationText = true;
        // #D4D4D4 on the cream sheet read as empty white outline in the
        // 2026-12-20 Lumera Skin test; mid grey stays clearly filled.
        opt.logoGreyHex = "#A6A6A6";
    } else if (style === "keyline") {    // reference 3: Altria reserve area
        opt.useKeyline = true;
        opt.showBounds = true; opt.clearSpace = true; opt.clearSpacePct = 6.25;
        opt.xDimensions = true; opt.cornerSquares = 2; opt.clusterBoxes = true;
        opt.extendEdges = false;
        opt.colourHex = "#1B2BD8"; opt.faintHex = "#8B96F2"; opt.stroke = 0.6;
        opt.labels = true; opt.labelSize = 8;
        opt.extent = 0; opt.padding = 80;
        opt.logoMode = 1; opt.background = 3; opt.presentationText = false;
    } else {
        return null;
    }
    return opt;
}

function emRunConstruction(opt) {

    /* ============================================================
       Small utilities (ExtendScript / ES3 safe)
       ============================================================ */

    function clamp(v, lo, hi) { return v < lo ? lo : (v > hi ? hi : v); }
    function isNum(v) { return typeof v === "number" && isFinite(v); }
    function trimStr(s) { return String(s).replace(/^\s+|\s+$/g, ""); }
    function fmt(v, digits) {
        if (!isNum(v)) return "0";
        var p = Math.pow(10, digits), r = Math.round(v * p) / p;
        var s = r.toFixed(digits);
        if (digits > 0) s = s.replace(/0+$/, "").replace(/\.$/, "");
        return s;
    }
    function dist(a, b) {
        var dx = a.x - b.x, dy = a.y - b.y;
        return Math.sqrt(dx * dx + dy * dy);
    }
    function pt(arr) { return { x: arr[0], y: arr[1] }; }

    /* ============================================================
       Document / selection checks
       ============================================================ */

    if (!app.documents || app.documents.length === 0) {
        return { ok: false, error: "Open a document first." };
    }
    var doc = app.activeDocument;
    if (!doc.selection || doc.selection.length === 0) {
        return { ok: false, error: "Select your logo first.\nIf it contains live text, convert the text to outlines (Type > Create Outlines) so its real curves can be measured." };
    }

    // Hide every old construction layer the moment the script starts,
    // and never measure old construction lines as if they were the logo.
    // Selecting everything (logo + old construction) made each new
    // build messier than the last.
    function isConstructionLayerName(name) {
        return name.indexOf("Logo Construction - Ememty Studio") === 0 ||
               name.indexOf("_Logo Construction Preview") === 0;
    }
    var li2;
    for (li2 = 0; li2 < doc.layers.length; li2++) {
        if (isConstructionLayerName(doc.layers[li2].name)) {
            try { doc.layers[li2].visible = false; } catch (e) {}
        }
    }
    try { app.redraw(); } catch (e) {}

    var selectedItems = [];
    var i;
    for (i = 0; i < doc.selection.length; i++) {
        var selItem = doc.selection[i];
        var selLayerName = "";
        try { selLayerName = selItem.layer ? selItem.layer.name : ""; } catch (e) {}
        if (isConstructionLayerName(selLayerName)) continue;
        selectedItems.push(selItem);
    }
    if (selectedItems.length === 0) {
        return { ok: false, error: "Only old construction lines were selected.\nSelect the original logo only, then run the script again." };
    }

    function collectPaths(item, out, stats) {
        var t = item.typename, k;
        if (t === "PathItem") {
            if (item.guides) { stats.guides++; return; }
            if (item.clipping) { stats.clipping++; return; }
            out.push(item);
        } else if (t === "CompoundPathItem") {
            for (k = 0; k < item.pathItems.length; k++) collectPaths(item.pathItems[k], out, stats);
        } else if (t === "GroupItem") {
            for (k = 0; k < item.pageItems.length; k++) collectPaths(item.pageItems[k], out, stats);
        } else {
            stats.unsupported++;
            stats.unsupportedTypes[t] = true;
        }
    }

    var pathItems = [];
    var collectStats = { guides: 0, clipping: 0, unsupported: 0, unsupportedTypes: {} };
    for (i = 0; i < selectedItems.length; i++) collectPaths(selectedItems[i], pathItems, collectStats);

    if (pathItems.length === 0) {
        return { ok: false, error: "No vector paths were found in the selection.\nConvert live text to outlines and select the logo shapes, then run the script again." };
    }

    /* ============================================================
       Read the real geometry once
       ============================================================ */

    function bezierPoint(p0, p1, p2, p3, t) {
        var u = 1 - t;
        return {
            x: u * u * u * p0.x + 3 * u * u * t * p1.x + 3 * u * t * t * p2.x + t * t * t * p3.x,
            y: u * u * u * p0.y + 3 * u * u * t * p1.y + 3 * u * t * t * p2.y + t * t * t * p3.y
        };
    }

    // t values where the Bezier reaches an x or y extreme (true curve bounds)
    function bezierExtremaT(p0, p1, p2, p3) {
        var ts = [], axes = ["x", "y"], a, k;
        for (a = 0; a < 2; a++) {
            var key = axes[a];
            var A = -p0[key] + 3 * p1[key] - 3 * p2[key] + p3[key];
            var B = 2 * (p0[key] - 2 * p1[key] + p2[key]);
            var C = -p0[key] + p1[key];
            var roots = [];
            if (Math.abs(A) < 1e-12) {
                if (Math.abs(B) > 1e-12) roots.push(-C / B);
            } else {
                var disc = B * B - 4 * A * C;
                if (disc >= 0) {
                    var sq = Math.sqrt(disc);
                    roots.push((-B + sq) / (2 * A));
                    roots.push((-B - sq) / (2 * A));
                }
            }
            for (k = 0; k < roots.length; k++) {
                if (roots[k] > 0.000001 && roots[k] < 0.999999) ts.push(roots[k]);
            }
        }
        return ts;
    }

    var segments = [];   // every segment of every selected path
    var anchors = [];    // every anchor point
    var pathInfos = [];  // per-path bounds + sampled polygon (hatch, clusters)
    var bounds = { left: Infinity, right: -Infinity, top: -Infinity, bottom: Infinity };

    function growBounds(p) {
        if (p.x < bounds.left) bounds.left = p.x;
        if (p.x > bounds.right) bounds.right = p.x;
        if (p.y > bounds.top) bounds.top = p.y;
        if (p.y < bounds.bottom) bounds.bottom = p.y;
    }

    // A near-white filled path sitting inside another shape is a counter
    // (the hole in an "o" drawn as a white shape, not a compound path).
    // Day 1 experiment (Tutor logo): treating it as ordinary artwork made
    // the grey duplicate + hatch fill the counter solid.
    function isNearWhiteFill(item) {
        try {
            if (!item.filled) return false;
            var c = item.fillColor;
            if (!c) return false;
            if (c.typename === "RGBColor") return c.red > 235 && c.green > 235 && c.blue > 235;
            if (c.typename === "CMYKColor") return c.cyan < 8 && c.magenta < 8 && c.yellow < 8 && c.black < 8;
            if (c.typename === "GrayColor") return c.gray < 8;
        } catch (e) {}
        return false;
    }

    function pointInPolygon(p, polygon) {
        var inside = false, k;
        for (k = 0; k < polygon.length; k++) {
            var a = polygon[k], b = polygon[(k + 1) % polygon.length];
            if ((a.y > p.y) !== (b.y > p.y)) {
                var xInt = a.x + (p.y - a.y) * (b.x - a.x) / (b.y - a.y);
                if (p.x < xInt) inside = !inside;
            }
        }
        return inside;
    }

    function sheetBackgroundHex(opt) {
        // 1 white, 2 black, 3 warm paper, 4 dark studio, 5 blueprint blue.
        // Day 7: Blueprint used 2, so it rendered white-on-BLACK, not blue.
        return ["#FFFFFF", "#FFFFFF", "#000000", "#F4F1EC", "#1A1A1A", "#14467C"][opt.background] || "#FFFFFF";
    }

    var pi, si;
    for (pi = 0; pi < pathItems.length; pi++) {
        var item = pathItems[pi];
        var pts = item.pathPoints;
        if (!pts || pts.length === 0) continue;
        var n = pts.length;
        var segCount = item.closed ? n : n - 1;
        for (si = 0; si < n; si++) {
            var ap = pt(pts[si].anchor);
            anchors.push(ap);
            growBounds(ap);
        }
        var localBounds = { left: Infinity, right: -Infinity, top: -Infinity, bottom: Infinity };
        var polygon = [];
        for (si = 0; si < segCount; si++) {
            var cur = pts[si], nxt = pts[(si + 1) % n];
            var seg = {
                p0: pt(cur.anchor),
                p1: pt(cur.rightDirection),
                p2: pt(nxt.leftDirection),
                p3: pt(nxt.anchor),
                pathIndex: pi
            };
            seg.chord = dist(seg.p0, seg.p3);
            segments.push(seg);
            var ts = bezierExtremaT(seg.p0, seg.p1, seg.p2, seg.p3);
            var ti;
            for (ti = 0; ti < ts.length; ti++) {
                var ep = bezierPoint(seg.p0, seg.p1, seg.p2, seg.p3, ts[ti]);
                growBounds(ep);
                if (ep.x < localBounds.left) localBounds.left = ep.x;
                if (ep.x > localBounds.right) localBounds.right = ep.x;
                if (ep.y > localBounds.top) localBounds.top = ep.y;
                if (ep.y < localBounds.bottom) localBounds.bottom = ep.y;
            }
            var sampleSteps = 10, sIdx;
            for (sIdx = 0; sIdx < sampleSteps; sIdx++) {
                polygon.push(bezierPoint(seg.p0, seg.p1, seg.p2, seg.p3, sIdx / sampleSteps));
            }
            if (seg.p0.x < localBounds.left) localBounds.left = seg.p0.x;
            if (seg.p0.x > localBounds.right) localBounds.right = seg.p0.x;
            if (seg.p0.y > localBounds.top) localBounds.top = seg.p0.y;
            if (seg.p0.y < localBounds.bottom) localBounds.bottom = seg.p0.y;
        }
        if (isFinite(localBounds.left)) {
            pathInfos.push({ bounds: localBounds, polygon: polygon, closed: !!item.closed,
                             nearWhite: isNearWhiteFill(item), knockout: false });
        }
    }

    // Mark counters: near-white, closed, centre inside a non-white shape.
    (function markKnockouts() {
        var a, b;
        for (a = 0; a < pathInfos.length; a++) {
            var info = pathInfos[a];
            if (!info.nearWhite || !info.closed) continue;
            var cx = (info.bounds.left + info.bounds.right) / 2;
            var cy = (info.bounds.top + info.bounds.bottom) / 2;
            for (b = 0; b < pathInfos.length; b++) {
                if (b === a || pathInfos[b].nearWhite || !pathInfos[b].closed) continue;
                var ob = pathInfos[b].bounds;
                if (info.bounds.left >= ob.left - 0.5 && info.bounds.right <= ob.right + 0.5 &&
                    info.bounds.bottom >= ob.bottom - 0.5 && info.bounds.top <= ob.top + 0.5 &&
                    pointInPolygon({ x: cx, y: cy }, pathInfos[b].polygon)) {
                    info.knockout = true;
                    break;
                }
            }
        }
    })();

    var logoW = bounds.right - bounds.left;
    var logoH = bounds.top - bounds.bottom;
    if (!(logoW > 0) || !(logoH > 0)) {
        return { ok: false, error: "The selected artwork has no measurable width and height." };
    }
    var logoCX = (bounds.left + bounds.right) / 2;
    var logoCY = (bounds.bottom + bounds.top) / 2;
    var logoDiag = Math.sqrt(logoW * logoW + logoH * logoH);

    /* ============================================================
       Geometry analysis
       ============================================================ */

    function distancePointToLine(p, a, b) {
        var dx = b.x - a.x, dy = b.y - a.y;
        var len = Math.sqrt(dx * dx + dy * dy);
        if (len < 1e-12) return dist(p, a);
        return Math.abs(dy * p.x - dx * p.y + b.x * a.y - b.y * a.x) / len;
    }

    // A segment is straight only when both handles sit on the chord line.
    function isStraight(seg, tolPt) {
        if (seg.chord < 0.01) return false;
        return distancePointToLine(seg.p1, seg.p0, seg.p3) <= tolPt &&
               distancePointToLine(seg.p2, seg.p0, seg.p3) <= tolPt;
    }

    // Algebraic (Kasa) circle fit + measured residuals.
    function fitCircle(samples) {
        var n = samples.length, sx = 0, sy = 0, k;
        for (k = 0; k < n; k++) { sx += samples[k].x; sy += samples[k].y; }
        var mx = sx / n, my = sy / n;
        var Suu = 0, Suv = 0, Svv = 0, Suuu = 0, Suvv = 0, Svvv = 0, Svuu = 0;
        for (k = 0; k < n; k++) {
            var u = samples[k].x - mx, v = samples[k].y - my;
            Suu += u * u; Suv += u * v; Svv += v * v;
            Suuu += u * u * u; Suvv += u * v * v;
            Svvv += v * v * v; Svuu += v * u * u;
        }
        var det = 2 * (Suu * Svv - Suv * Suv);
        if (Math.abs(det) < 1e-12) return null;
        var uc = (Svv * (Suuu + Suvv) - Suv * (Svvv + Svuu)) / det;
        var vc = (Suu * (Svvv + Svuu) - Suv * (Suuu + Suvv)) / det;
        var cx = mx + uc, cy = my + vc;
        var rSum = 0;
        for (k = 0; k < n; k++) rSum += Math.sqrt((samples[k].x - cx) * (samples[k].x - cx) + (samples[k].y - cy) * (samples[k].y - cy));
        var radius = rSum / n;
        var maxErr = 0, sqSum = 0;
        for (k = 0; k < n; k++) {
            var d = Math.sqrt((samples[k].x - cx) * (samples[k].x - cx) + (samples[k].y - cy) * (samples[k].y - cy));
            var e = Math.abs(d - radius);
            if (e > maxErr) maxErr = e;
            sqSum += e * e;
        }
        return {
            cx: cx, cy: cy, radius: radius,
            maxError: maxErr,
            rmsError: Math.sqrt(sqSum / n)
        };
    }

    function arcAngleDeg(seg, circle) {
        var a1 = Math.atan2(seg.p0.y - circle.cy, seg.p0.x - circle.cx);
        var a2 = Math.atan2(seg.p3.y - circle.cy, seg.p3.x - circle.cx);
        var d = Math.abs(a2 - a1);
        if (d > Math.PI) d = 2 * Math.PI - d;
        return d * 180 / Math.PI;
    }

    function detectCircles(opt) {
        var accepted = [], rejected = 0, s, k;
        for (s = 0; s < segments.length; s++) {
            var seg = segments[s];
            if (seg.chord < Math.max(2, logoH * 0.07)) continue;
            if (isStraight(seg, 0.01)) continue;
            var samples = [];
            var SAMPLES = 24;
            for (k = 0; k <= SAMPLES; k++) samples.push(bezierPoint(seg.p0, seg.p1, seg.p2, seg.p3, k / SAMPLES));
            var fit = fitCircle(samples);
            if (!fit || !isNum(fit.radius)) { rejected++; continue; }
            var allowed = Math.max(0.05, fit.radius * opt.circleTolPct / 100);
            if (fit.radius < Math.max(opt.minRadius, logoH * 0.085) ||
                fit.radius > logoH * 0.72) { rejected++; continue; }
            if (fit.cx < bounds.left - logoH * 0.1 || fit.cx > bounds.right + logoH * 0.1 ||
                fit.cy < bounds.bottom - logoH * 0.1 || fit.cy > bounds.top + logoH * 0.1) {
                rejected++; continue;
            }
            if (fit.maxError > allowed) { rejected++; continue; }
            fit.arc = arcAngleDeg(seg, fit);
            if (fit.arc < 25) { rejected++; continue; }
            fit.sources = 1;
            fit.points = [];
            for (k = 0; k <= 12; k++) fit.points.push(samples[k * 2]);
            accepted.push(fit);
        }
        // Merge duplicates: same centre + same radius = same construction circle.
        accepted.sort(function (a, b) { return a.maxError - b.maxError; });
        var merged = [];
        for (s = 0; s < accepted.length; s++) {
            var c = accepted[s], found = null;
            for (k = 0; k < merged.length; k++) {
                var m = merged[k];
                var centreGap = Math.sqrt((c.cx - m.cx) * (c.cx - m.cx) + (c.cy - m.cy) * (c.cy - m.cy));
                var tol = Math.max(0.05, Math.min(c.radius, m.radius) * opt.circleTolPct / 100);
                var sameCircle = centreGap <= tol && Math.abs(c.radius - m.radius) <= tol;
                var concentricTwin = centreGap < Math.min(c.radius, m.radius) * 0.30 &&
                    Math.max(c.radius, m.radius) / Math.min(c.radius, m.radius) < 1.22;
                if (sameCircle || concentricTwin) { found = m; break; }
            }
            if (found) {
                found.sources++; found.arc += c.arc;
                for (var pk = 0; pk < c.points.length; pk++) found.points.push(c.points[pk]);
            }
            else merged.push(c);
        }
        // Refit each merged circle from ALL its curve points together.
        // One segment alone gave offset circles (Tutor v3 test).
        for (s = 0; s < merged.length; s++) {
            if (merged[s].points && merged[s].points.length >= 8) {
                var refit = fitCircle(merged[s].points);
                if (refit && isNum(refit.radius)) {
                    var refitAllowed = Math.max(0.05, refit.radius * opt.circleTolPct / 100);
                    if (refit.maxError <= refitAllowed * 1.5) {
                        merged[s].cx = refit.cx;
                        merged[s].cy = refit.cy;
                        merged[s].radius = refit.radius;
                        merged[s].maxError = refit.maxError;
                    }
                }
            }
        }
        // Keep only circles that matter: supported by several curves,
        // or one long clear arc. This kills the tiny / accidental circles.
        var important = [];
        for (s = 0; s < merged.length; s++) {
            if (merged[s].sources >= 2 || merged[s].arc >= 70) important.push(merged[s]);
        }
        merged = important;
        merged.sort(function (a, b) {
            if (b.sources !== a.sources) return b.sources - a.sources;
            return b.radius - a.radius;
        });
        var totalFound = merged.length;
        if (merged.length > opt.maxCircles) merged.length = opt.maxCircles;
        return { circles: merged, rejectedSegments: rejected, totalFound: totalFound };
    }

    // Unique straight-edge directions (for extension lines + angle labels)
    function collectEdges(opt) {
        var edges = [], s, k;
        for (s = 0; s < segments.length; s++) {
            var seg = segments[s];
            if (seg.chord < opt.minEdge) continue;
            if (!isStraight(seg, 0.01)) continue;
            var ang = Math.atan2(seg.p3.y - seg.p0.y, seg.p3.x - seg.p0.x);
            while (ang < 0) ang += Math.PI;
            while (ang >= Math.PI) ang -= Math.PI;
            var nx = -Math.sin(ang), ny = Math.cos(ang);
            var offset = nx * seg.p0.x + ny * seg.p0.y;
            var found = null;
            for (k = 0; k < edges.length; k++) {
                var e = edges[k];
                var dAng = Math.abs(e.angle - ang);
                if (dAng > Math.PI / 2) dAng = Math.PI - dAng;
                if (dAng * 180 / Math.PI <= opt.angleTol && Math.abs(e.offset - offset) <= opt.lineTol) {
                    found = e; break;
                }
            }
            if (found) {
                found.sources++;
                if (seg.chord > found.longest) { found.longest = seg.chord; found.mid = { x: (seg.p0.x + seg.p3.x) / 2, y: (seg.p0.y + seg.p3.y) / 2 }; }
            } else {
                edges.push({
                    angle: ang, offset: offset, sources: 1, longest: seg.chord,
                    mid: { x: (seg.p0.x + seg.p3.x) / 2, y: (seg.p0.y + seg.p3.y) / 2 },
                    through: { x: seg.p0.x, y: seg.p0.y }
                });
            }
        }
        return edges;
    }

    /* ============================================================
       Drawing helpers - everything stays editable
       ============================================================ */

    function hexToRgb(hex) {
        var h = trimStr(hex).replace(/^#/, "");
        if (/^[0-9a-fA-F]{3}$/.test(h)) h = h.charAt(0) + h.charAt(0) + h.charAt(1) + h.charAt(1) + h.charAt(2) + h.charAt(2);
        if (!/^[0-9a-fA-F]{6}$/.test(h)) return null;
        return {
            r: parseInt(h.substring(0, 2), 16),
            g: parseInt(h.substring(2, 4), 16),
            b: parseInt(h.substring(4, 6), 16)
        };
    }

    function makeColour(hex) {
        var rgb = hexToRgb(hex) || { r: 0, g: 0, b: 0 };
        try {
            if (doc.documentColorSpace === DocumentColorSpace.CMYK) {
                var r = rgb.r / 255, g = rgb.g / 255, b = rgb.b / 255;
                var k = 1 - Math.max(r, g, b);
                var c = new CMYKColor();
                if (k >= 0.9999) { c.cyan = 0; c.magenta = 0; c.yellow = 0; c.black = 100; }
                else {
                    c.cyan = (1 - r - k) / (1 - k) * 100;
                    c.magenta = (1 - g - k) / (1 - k) * 100;
                    c.yellow = (1 - b - k) / (1 - k) * 100;
                    c.black = k * 100;
                }
                return c;
            }
        } catch (e) { /* fall through to RGB */ }
        var col = new RGBColor();
        col.red = rgb.r; col.green = rgb.g; col.blue = rgb.b;
        return col;
    }

    function styleStroke(item, opt, colour, widthScale, dashed) {
        item.stroked = true;
        item.filled = false;
        item.strokeColor = colour;
        item.strokeWidth = Math.max(0.05, opt.stroke * (widthScale || 1));
        try { item.opacity = opt.opacity; } catch (e) {}
        try {
            if (dashed) item.strokeDashes = [opt.stroke * 6, opt.stroke * 4];
            else item.strokeDashes = [];
        } catch (e2) {}
        try { item.strokeCap = StrokeCap.BUTTENDCAP; } catch (e3) {}
        return item;
    }

    function addLine(group, a, b, opt, colour, widthScale, dashed, name) {
        var p = group.pathItems.add();
        p.setEntirePath([[a.x, a.y], [b.x, b.y]]);
        styleStroke(p, opt, colour, widthScale, dashed);
        if (name) p.name = name;
        return p;
    }

    function addRect(group, left, top, width, height, opt, colour, widthScale, dashed, name) {
        var p = group.pathItems.rectangle(top, left, width, height);
        styleStroke(p, opt, colour, widthScale, dashed);
        if (name) p.name = name;
        return p;
    }

    function addCirclePath(group, cx, cy, radius, opt, colour, widthScale, dashed, name) {
        var p = group.pathItems.ellipse(cy + radius, cx - radius, radius * 2, radius * 2);
        styleStroke(p, opt, colour, widthScale, dashed);
        if (name) p.name = name;
        return p;
    }

    function addMarker(group, centre, size, shape, opt, colour, name) {
        var half = size / 2, p;
        if (shape === 1) {           // square
            p = group.pathItems.rectangle(centre.y + half, centre.x - half, size, size);
        } else if (shape === 2) {    // diamond
            p = group.pathItems.add();
            p.setEntirePath([
                [centre.x, centre.y + half], [centre.x + half, centre.y],
                [centre.x, centre.y - half], [centre.x - half, centre.y]
            ]);
            p.closed = true;
        } else {                     // circle
            p = group.pathItems.ellipse(centre.y + half, centre.x - half, size, size);
        }
        p.stroked = false;
        p.filled = true;
        p.fillColor = colour;
        try { p.opacity = opt.opacity; } catch (e) {}
        if (name) p.name = name;
        return p;
    }

    function addLabel(group, text, x, y, opt, colour, name) {
        var tf = group.textFrames.add();
        tf.contents = text;
        try {
            var attrs = tf.textRange.characterAttributes;
            attrs.size = opt.labelSize;
            attrs.fillColor = colour;
            try { attrs.textFont = app.textFonts.getByName("ArialMT"); } catch (e) {}
        } catch (e2) {}
        try { tf.opacity = opt.opacity; } catch (e3) {}
        tf.position = [x, y];
        if (name) tf.name = name;
        return tf;
    }

    function unitValue(ptValue, opt) {
        return opt.units === 1 ? ptValue * 25.4 / 72 : ptValue; // mm or pt
    }
    function unitName(opt) { return opt.units === 1 ? "mm" : "pt"; }
    function measureText(ptValue, opt) {
        return fmt(unitValue(ptValue, opt), 2) + " " + unitName(opt);
    }

    // Clip an infinite line (point + angle) to a rectangle. Returns [a, b] or null.
    function clipLineToRect(through, angle, rect) {
        var dx = Math.cos(angle), dy = Math.sin(angle);
        var ts = [], eps = 0.001, k;
        if (Math.abs(dx) > 1e-9) { ts.push((rect.left - through.x) / dx); ts.push((rect.right - through.x) / dx); }
        if (Math.abs(dy) > 1e-9) { ts.push((rect.top - through.y) / dy); ts.push((rect.bottom - through.y) / dy); }
        var pts = [];
        for (k = 0; k < ts.length; k++) {
            var x = through.x + dx * ts[k], y = through.y + dy * ts[k];
            if (x >= rect.left - eps && x <= rect.right + eps && y >= rect.bottom - eps && y <= rect.top + eps) {
                pts.push({ x: clamp(x, rect.left, rect.right), y: clamp(y, rect.bottom, rect.top) });
            }
        }
        if (pts.length < 2) return null;
        var best = null, bestD = -1, a, b;
        for (a = 0; a < pts.length; a++) {
            for (b = a + 1; b < pts.length; b++) {
                var d = dist(pts[a], pts[b]);
                if (d > bestD) { bestD = d; best = [pts[a], pts[b]]; }
            }
        }
        return bestD > 0.01 ? best : null;
    }

    function getOrCreateLayer(name) {
        var k;
        for (k = 0; k < doc.layers.length; k++) {
            if (doc.layers[k].name === name) return doc.layers[k];
        }
        var layer = doc.layers.add();
        layer.name = name;
        return layer;
    }

    // Old construction layers stay visible under a new build and make
    // everything look messy (Tutor test). Hide them, never delete.
    function hideOldConstructionLayers() {
        var k;
        for (k = 0; k < doc.layers.length; k++) {
            var lay = doc.layers[k];
            if (lay.name.indexOf("Logo Construction - Ememty Studio") === 0) {
                try { lay.visible = false; } catch (e) {}
                if (lay.name.indexOf("(old, hidden)") < 0) {
                    try { lay.name = lay.name + " (old, hidden)"; } catch (e2) {}
                }
            }
        }
    }

    function freshOutputLayer() {
        hideOldConstructionLayers();
        var layer = doc.layers.add();
        // Studio Looks name their layer ("... (Blueprint)") so repeat runs
        // and the Layers panel show which look is live; prefix unchanged,
        // so old-sheet hiding still matches.
        layer.name = "Logo Construction - Ememty Studio" +
            (opt.layerLabel ? " (" + opt.layerLabel + ")" : "");
        return layer;
    }

    function clearLayer(layer) {
        try { layer.locked = false; layer.visible = true; } catch (e) {}
        var k;
        for (k = layer.pageItems.length - 1; k >= 0; k--) {
            try { layer.pageItems[k].remove(); } catch (e2) {}
        }
    }

    function recolourDuplicate(item, mode, opt) {
        var k;
        if (item.typename === "PathItem") {
            if (item.guides || item.clipping) return;
            if (mode === 1) {           // grey fill; counters keep the sheet colour
                try {
                    var fillHex = opt.logoGreyHex || "#BDBDBD";
                    if (isNearWhiteFill(item)) {
                        var gb = item.geometricBounds; // [left, top, right, bottom]
                        var centre = { x: (gb[0] + gb[2]) / 2, y: (gb[1] + gb[3]) / 2 };
                        for (var pi2 = 0; pi2 < pathInfos.length; pi2++) {
                            if (pathInfos[pi2].knockout &&
                                Math.abs((pathInfos[pi2].bounds.left + pathInfos[pi2].bounds.right) / 2 - centre.x) < 0.5 &&
                                Math.abs((pathInfos[pi2].bounds.top + pathInfos[pi2].bounds.bottom) / 2 - centre.y) < 0.5) {
                                fillHex = sheetBackgroundHex(opt);
                                break;
                            }
                        }
                    }
                    // Separate tries, stroke off first: one failing
                    // property (gradient/pattern appearance, locked
                    // paint) must not abort the rest and leave a
                    // magenta/pink stroked outline with no fill, as in
                    // the 2026-12-20 Lumera Skin Geometric test.
                    var grey = makeColour(fillHex);
                    try { item.stroked = false; } catch (eS) {}
                    try { item.opacity = 100; } catch (eO) {}
                    try { item.blendingMode = BlendModes.NORMAL; } catch (eB) {}
                    try { item.fillColor = grey; } catch (eF) {}
                    try { item.filled = true; } catch (eF2) {}
                    try { item.fillColor = grey; } catch (eF3) {}
                    try { item.stroked = false; } catch (eS2) {}
                } catch (e) {}
            } else if (mode === 2) {    // outline only
                try { item.filled = false; } catch (e2) {}
                try {
                    item.strokeColor = makeColour(opt.colourHex);
                    item.strokeWidth = Math.max(0.1, opt.stroke);
                    item.stroked = true;
                } catch (e2b) {}
            }
        } else if (item.typename === "CompoundPathItem") {
            // Compound paint can live on the compound itself / its
            // first subpath; setting subpaths alone left outlined
            // letters unfilled. Set compound, every subpath, then
            // the first subpath again last.
            try {
                if (mode === 1) {
                    item.filled = true;
                    item.fillColor = makeColour(opt.logoGreyHex || "#A6A6A6");
                    item.stroked = false;
                } else if (mode === 2) {
                    item.filled = false; item.stroked = true;
                    item.strokeColor = makeColour(opt.colourHex);
                }
            } catch (eC) {}
            for (k = 0; k < item.pathItems.length; k++) recolourDuplicate(item.pathItems[k], mode, opt);
            if (item.pathItems.length > 0) recolourDuplicate(item.pathItems[0], mode, opt);
        } else if (item.typename === "GroupItem") {
            for (k = 0; k < item.pageItems.length; k++) recolourDuplicate(item.pageItems[k], mode, opt);
        } else if (item.typename === "TextFrame" && mode !== 0) {
            try { item.textRange.characterAttributes.fillColor = makeColour(mode === 1 ? (opt.logoGreyHex || "#BDBDBD") : opt.colourHex); } catch (e3) {}
        }
    }


    // Diagonal hatch lines clipped to a sampled polygon (reference image 1
    // style). Optional holes (counter polygons) are subtracted so hatch
    // never crosses a letter counter.
    function addHatch(group, polygon, spacing, angleDeg, opt, colour, name, holes) {
        if (!polygon || polygon.length < 3) return 0;
        var ang = angleDeg * Math.PI / 180;
        var dx = Math.cos(ang), dy = Math.sin(ang);
        var nx = -dy, ny = dx;
        var minOff = Infinity, maxOff = -Infinity, k;
        for (k = 0; k < polygon.length; k++) {
            var off = nx * polygon[k].x + ny * polygon[k].y;
            if (off < minOff) minOff = off;
            if (off > maxOff) maxOff = off;
        }
        function intervals(poly, o, base) {
            var ts = [], j;
            for (j = 0; j < poly.length; j++) {
                var a = poly[j], b = poly[(j + 1) % poly.length];
                var da = nx * a.x + ny * a.y - o;
                var db = nx * b.x + ny * b.y - o;
                if ((da <= 0 && db > 0) || (db <= 0 && da > 0)) {
                    var t = da / (da - db);
                    var ix = a.x + (b.x - a.x) * t;
                    var iy = a.y + (b.y - a.y) * t;
                    ts.push(dx * (ix - base.x) + dy * (iy - base.y));
                }
            }
            ts.sort(function (x, y) { return x - y; });
            var out = [];
            for (j = 0; j + 1 < ts.length; j += 2) out.push([ts[j], ts[j + 1]]);
            return out;
        }
        var drawn = 0;
        var start = Math.ceil(minOff / spacing) * spacing;
        for (var o = start; o <= maxOff; o += spacing) {
            var base = { x: nx * o, y: ny * o };
            var segs = intervals(polygon, o, base);
            if (holes) {
                for (var hi = 0; hi < holes.length; hi++) {
                    var holeSegs = intervals(holes[hi], o, base);
                    for (var hs = 0; hs < holeSegs.length; hs++) {
                        var next = [];
                        for (var si2 = 0; si2 < segs.length; si2++) {
                            var s0 = segs[si2][0], s1 = segs[si2][1];
                            var h0 = holeSegs[hs][0], h1 = holeSegs[hs][1];
                            if (h1 <= s0 || h0 >= s1) { next.push([s0, s1]); continue; }
                            if (h0 > s0) next.push([s0, h0]);
                            if (h1 < s1) next.push([h1, s1]);
                        }
                        segs = next;
                    }
                }
            }
            for (k = 0; k < segs.length; k++) {
                if (segs[k][1] - segs[k][0] < 0.05) continue;
                addLine(group,
                    { x: base.x + dx * segs[k][0], y: base.y + dy * segs[k][0] },
                    { x: base.x + dx * segs[k][1], y: base.y + dy * segs[k][1] },
                    opt, colour, 0.55, false, name || "Hatch line");
                drawn++;
            }
        }
        return drawn;
    }

    function addHatchSquare(group, left, top, size, opt, colour, filled) {
        var sq = group.pathItems.rectangle(top, left, size, size);
        if (filled) {
            sq.stroked = false; sq.filled = true; sq.fillColor = colour;
            try { sq.opacity = opt.opacity; } catch (e) {}
        } else {
            styleStroke(sq, opt, colour, 0.8, false);
            var poly = [
                { x: left, y: top }, { x: left + size, y: top },
                { x: left + size, y: top - size }, { x: left, y: top - size }
            ];
            addHatch(group, poly, Math.max(1.2, size / 7), -45, opt, colour, "Clear-space corner hatch");
        }
        sq.name = "Clear-space corner x";
        return sq;
    }

    // Thin alignment lines through every unique anchor / extreme coordinate
    // (reference image 2 style).
    function addAlignmentLines(group, rect, opt, colour) {
        var xs = [], ys = [], k;
        function pushUnique(list, v) {
            for (var i = 0; i < list.length; i++) {
                if (Math.abs(list[i] - v) <= Math.max(opt.lineTol, logoH * 0.015)) return;
            }
            list.push(v);
        }
        // Shape edges only - every anchor made a spider web (v2 test).
        pushUnique(xs, logoCX);
        pushUnique(ys, logoCY);
        for (k = 0; k < pathInfos.length; k++) {
            pushUnique(xs, pathInfos[k].bounds.left);
            pushUnique(xs, pathInfos[k].bounds.right);
            pushUnique(ys, pathInfos[k].bounds.top);
            pushUnique(ys, pathInfos[k].bounds.bottom);
        }
        xs.sort(function (a, b) { return a - b; });
        ys.sort(function (a, b) { return a - b; });
        opt._alignXs = xs; opt._alignYs = ys;
        var count = 0;
        for (k = 0; k < xs.length; k++) {
            addLine(group, { x: xs[k], y: rect.bottom }, { x: xs[k], y: rect.top },
                    opt, colour, 0.85, false, "Alignment V x=" + fmt(xs[k], 2) + "pt");
            count++;
        }
        for (k = 0; k < ys.length; k++) {
            addLine(group, { x: rect.left, y: ys[k] }, { x: rect.right, y: ys[k] },
                    opt, colour, 0.85, false, "Alignment H y=" + fmt(ys[k], 2) + "pt");
            count++;
        }
        return count;
    }

    // Split icon / wordmark clusters at the largest horizontal gap
    // (reference images 3 and 4). Returns null when there is no clear split.
    function findClusterSplit() {
        if (pathInfos.length < 2) return null;
        var sorted = pathInfos.slice().sort(function (a, b) { return a.bounds.left - b.bounds.left; });
        var bestGap = 0, bestAt = -1, runningRight = sorted[0].bounds.right, k;
        for (k = 1; k < sorted.length; k++) {
            var gap = sorted[k].bounds.left - runningRight;
            if (gap > bestGap) { bestGap = gap; bestAt = k; }
            if (sorted[k].bounds.right > runningRight) runningRight = sorted[k].bounds.right;
        }
        if (bestAt < 1 || bestGap < Math.max(logoW * 0.03, logoH * 0.11)) return null;
        function clusterBounds(list) {
            var b = { left: Infinity, right: -Infinity, top: -Infinity, bottom: Infinity };
            for (var i = 0; i < list.length; i++) {
                var pb = list[i].bounds;
                if (pb.left < b.left) b.left = pb.left;
                if (pb.right > b.right) b.right = pb.right;
                if (pb.top > b.top) b.top = pb.top;
                if (pb.bottom < b.bottom) b.bottom = pb.bottom;
            }
            return b;
        }
        return {
            left: clusterBounds(sorted.slice(0, bestAt)),
            right: clusterBounds(sorted.slice(bestAt)),
            gap: bestGap
        };
    }

    function xLabel(valuePt, xUnit) {
        var v = valuePt / xUnit;
        var rounded = Math.round(v);
        if (Math.abs(v - rounded) < 0.04) return rounded + "x";
        return fmt(v, 2) + "x";
    }

    /* ============================================================
       The three construction systems
       ============================================================ */

    function buildConstruction(targetLayer, opt) {
        var colour = makeColour(opt.colourHex);
        var faint = makeColour(opt.faintHex);
        var report = {
            gridLines: 0, circles: 0, circlesFound: 0, circleRejected: 0,
            maxCircleError: 0, edges: 0, markers: 0, labels: 0
        };

        var rect;
        if (opt.extent === 1) {
            var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
            rect = { left: ab[0], top: ab[1], right: ab[2], bottom: ab[3] };
        } else {
            var pad = opt.padding;
            // Studio Looks: sheet padding scales with logo height so the
            // card keeps its proportions on small and large logos alike.
            if (opt.padLogoHFrac) pad = clamp(logoH * opt.padLogoHFrac, 48, 180);
            rect = {
                left: bounds.left - pad, right: bounds.right + pad,
                top: bounds.top + pad, bottom: bounds.bottom - pad
            };
        }

        var root = targetLayer.groupItems.add();
        root.name = "Logo Construction (editable)";

        if (opt.background > 0) {
            var bgHex = sheetBackgroundHex(opt);
            // Studio Looks sheets end exactly at the sheet rect: the old
            // bleed (12pt sides, ~20pt top/bottom) spilled a dark/blue
            // sheet past the artboard and into neighbouring artwork.
            var bg = opt.sheetExact ?
                root.pathItems.rectangle(rect.top, rect.left,
                                         rect.right - rect.left, rect.top - rect.bottom) :
                root.pathItems.rectangle(rect.top + opt.labelSize * 2.2, rect.left - 12,
                                         (rect.right - rect.left) + 24,
                                         (rect.top - rect.bottom) + opt.labelSize * 4.4);
            bg.stroked = false;
            bg.filled = true;
            bg.fillColor = makeColour(bgHex);
            bg.name = "Construction sheet background " + bgHex + " (editable, delete if not needed)";
        }

        // Optional duplicate of the logo, underneath the construction.
        // The original selection is never touched.
        if (opt.logoMode !== 3) {
            var logoGroup = root.groupItems.add();
            logoGroup.name = opt.logoMode === 0 ? "Logo (duplicate, original colours)" :
                             opt.logoMode === 1 ? "Logo (duplicate, grey)" :
                             opt.logoMode === 4 ? "Logo (duplicate, grey + hatch)" : "Logo (duplicate, outline)";
            var li;
            for (li = 0; li < selectedItems.length; li++) {
                try {
                    var dup = selectedItems[li].duplicate(logoGroup, ElementPlacement.PLACEATEND);
                    if (opt.logoMode === 4) recolourDuplicate(dup, 1, opt);
                    else if (opt.logoMode !== 0) recolourDuplicate(dup, opt.logoMode, opt);
                    if (opt.applyDupStroke) {
                        (function applyStroke(item) {
                            var k;
                            if (item.typename === "PathItem" && !item.guides && !item.clipping) {
                                try {
                                    item.stroked = true;
                                    item.strokeColor = makeColour(opt.colourHex);
                                    item.strokeWidth = Math.max(0.05, opt.dupStroke);
                                } catch (e) {}
                            } else if (item.typename === "CompoundPathItem") {
                                for (k = 0; k < item.pathItems.length; k++) applyStroke(item.pathItems[k]);
                            } else if (item.typename === "GroupItem") {
                                for (k = 0; k < item.pageItems.length; k++) applyStroke(item.pageItems[k]);
                            }
                        })(dup);
                    }
                } catch (e) { /* an item that cannot duplicate is skipped, original stays safe */ }
            }
            if (opt.logoMode === 4) {
                var hatchGroup = logoGroup.groupItems.add();
                hatchGroup.name = "Hatch fill (editable lines)";
                var hatchColour = makeColour(opt.hatchHex || "#8A8A8A");
                // Spacing scales with the logo: a fixed 3pt turned into a
                // near-solid texture (452 line objects) on a 720pt wordmark.
                var hatchSpacing = clamp(logoH * 0.018, 2.5, 8);
                report.hatchSpacing = hatchSpacing;
                report.hatchLines = 0;
                for (li = 0; li < pathInfos.length; li++) {
                    if (!pathInfos[li].closed || pathInfos[li].knockout) continue;
                    var holes = [];
                    for (var hj = 0; hj < pathInfos.length; hj++) {
                        if (!pathInfos[hj].knockout) continue;
                        var hb = pathInfos[hj].bounds, pb = pathInfos[li].bounds;
                        if (hb.left >= pb.left - 0.5 && hb.right <= pb.right + 0.5 &&
                            hb.bottom >= pb.bottom - 0.5 && hb.top <= pb.top + 0.5) {
                            holes.push(pathInfos[hj].polygon);
                        }
                    }
                    report.hatchLines += addHatch(hatchGroup, pathInfos[li].polygon,
                                 hatchSpacing, -45, opt, hatchColour, "Logo hatch", holes);
                }
            }
        }

        /* ---------- 1. Grid construction ---------- */
        if (opt.useGrid) {
            var gridGroup = root.groupItems.add();
            gridGroup.name = "1 - Grid Construction";
            var cols = Math.max(1, Math.round(opt.columns));
            var rows = Math.max(1, Math.round(opt.rows));
            var unitX, unitY, gridLeft = bounds.left, gridTop = bounds.top;
            if (opt.gridMode === 2) {
                unitY = logoH / rows;
                unitX = unitY;
                cols = Math.max(1, Math.ceil(logoW / unitX - 0.000001));
                // Centre the square grid on the logo: left-aligned, the
                // rounded-up column left an empty ~1-unit strip at the
                // right edge only (85.8pt on the Tutor wordmark).
                gridLeft = bounds.left - (cols * unitX - logoW) / 2;
            } else if (opt.gridMode === 1) {
                // True square unit, taken from the logo width. Rows follow the unit,
                // so squares stay square even if they pass the logo's bottom edge.
                unitX = logoW / cols;
                unitY = unitX;
                rows = Math.max(1, Math.ceil(logoH / unitY - 0.000001));
                gridTop = bounds.top + (rows * unitY - logoH) / 2;
            } else {
                unitX = logoW / cols;
                unitY = logoH / rows;
            }
            var minor = Math.max(1, Math.round(opt.minorDivisions));
            var majorEvery = Math.max(1, Math.round(opt.majorEvery));
            var c, r, m;

            function gridLineV(x, major, label) {
                addLine(gridGroup, { x: x, y: rect.bottom }, { x: x, y: rect.top },
                        opt, major ? colour : faint, major ? 1 : 0.6, false, label);
                report.gridLines++;
            }
            function gridLineH(y, major, label) {
                addLine(gridGroup, { x: rect.left, y: y }, { x: rect.right, y: y },
                        opt, major ? colour : faint, major ? 1 : 0.6, false, label);
                report.gridLines++;
            }

            for (c = 0; c <= cols; c++) {
                var x = gridLeft + c * unitX;
                if (minor > 1 && c < cols) {
                    for (m = 1; m < minor; m++) gridLineV(x + unitX * m / minor, false, "Grid minor V");
                }
                gridLineV(x, c % majorEvery === 0 || c === cols, "Grid V " + c + "  x=" + fmt(x, 3) + "pt");
            }
            for (r = 0; r <= rows; r++) {
                var y = gridTop - r * unitY;
                if (minor > 1 && r < rows) {
                    for (m = 1; m < minor; m++) gridLineH(y - unitY * m / minor, false, "Grid minor H");
                }
                gridLineH(y, r % majorEvery === 0 || r === rows, "Grid H " + r + "  y=" + fmt(y, 3) + "pt");
            }
            if (opt.labels) {
                addLabel(gridGroup,
                    "Grid " + cols + " x " + rows + "   unit " + measureText(unitX, opt) +
                    (Math.abs(unitX - unitY) > 0.001 ? " x " + measureText(unitY, opt) : " square"),
                    rect.left, rect.top + opt.labelSize * 0.6, opt, colour, "Label - grid unit");
                report.labels++;
            }
            report.gridUnitX = unitX;
            report.gridUnitY = unitY;
        }

        /* ---------- 2. Geometric / circle construction ---------- */
        if (opt.useGeometric) {
            var geoGroup = root.groupItems.add();
            geoGroup.name = "2 - Geometric Construction (circles)";
            var found = detectCircles(opt);
            report.circles = found.circles.length;
            report.circlesFound = found.totalFound;
            report.circleRejected = found.rejectedSegments;
            var ci;
            for (ci = 0; ci < found.circles.length; ci++) {
                var circle = found.circles[ci];
                if (circle.maxError > report.maxCircleError) report.maxCircleError = circle.maxError;
                addCirclePath(geoGroup, circle.cx, circle.cy, circle.radius, opt, colour, 1, !!opt.dashedCircles,
                    "Circle R=" + fmt(circle.radius, 3) + "pt  centre " + fmt(circle.cx, 2) + "," + fmt(circle.cy, 2) +
                    "  fit error " + fmt(circle.maxError, 3) + "pt  from " + circle.sources + " curve(s)");
                if (opt.centreMarks) {
                    var arm = Math.max(3, opt.markerSize * 1.4);
                    addLine(geoGroup, { x: circle.cx - arm, y: circle.cy }, { x: circle.cx + arm, y: circle.cy },
                            opt, colour, 0.8, false, "Centre mark H");
                    addLine(geoGroup, { x: circle.cx, y: circle.cy - arm }, { x: circle.cx, y: circle.cy + arm },
                            opt, colour, 0.8, false, "Centre mark V");
                    addMarker(geoGroup, { x: circle.cx, y: circle.cy }, Math.max(1.5, opt.markerSize * 0.45),
                              0, opt, colour, "Centre point");
                }
                if (opt.labels && opt.radiusLabels && circle.radius >= logoH * 0.14 &&
                    (report.radiusLabelsShown || 0) < 6) {
                    report.radiusLabelsShown = (report.radiusLabelsShown || 0) + 1;
                    var lx = circle.cx + circle.radius * 0.7071;
                    var ly = circle.cy + circle.radius * 0.7071;
                    addLine(geoGroup, { x: circle.cx, y: circle.cy }, { x: lx, y: ly },
                            opt, faint, 0.7, true, "Radius line R=" + fmt(circle.radius, 3) + "pt");
                    addLabel(geoGroup, "R " + measureText(circle.radius, opt),
                             lx + 2, ly + 2, opt, colour, "Label - radius");
                    report.labels++;
                }
            }
            if (opt.alignmentLines) {
                var alignGroup = geoGroup.groupItems.add();
                alignGroup.name = "Alignment lines";
                report.alignmentLines = addAlignmentLines(alignGroup, rect, opt, faint);
            }
            if (opt.goldenGuide) {
                var phiGroup = geoGroup.groupItems.add();
                phiGroup.name = "Golden-ratio reference (guide only)";
                var phi = 1.6180339887, gi;
                var diameters = [logoH, logoH / phi, logoH / (phi * phi)];
                for (gi = 0; gi < diameters.length; gi++) {
                    addCirclePath(phiGroup, logoCX, logoCY, diameters[gi] / 2, opt, faint, 0.8, true,
                        "Phi reference circle diameter " + fmt(diameters[gi], 3) + "pt (guide only)");
                }
                if (opt.labels) {
                    addLabel(phiGroup, "phi guide (reference only)",
                             logoCX + logoH / 2 + 4, logoCY, opt, colour, "Label - phi guide");
                    report.labels++;
                }
            }
        }

        /* ---------- 3. Keyline / proportional construction ---------- */
        if (opt.useKeyline) {
            var keyGroup = root.groupItems.add();
            keyGroup.name = "3 - Keyline Construction";

            if (opt.showBounds) {
                addRect(keyGroup, bounds.left, bounds.top, logoW, logoH, opt, colour, 1.2, false,
                        "Logo bounds " + fmt(logoW, 3) + " x " + fmt(logoH, 3) + "pt");
            }
            if (opt.centreLines) {
                addLine(keyGroup, { x: logoCX, y: rect.bottom }, { x: logoCX, y: rect.top },
                        opt, colour, 0.8, true, "Centre line V  x=" + fmt(logoCX, 3) + "pt");
                addLine(keyGroup, { x: rect.left, y: logoCY }, { x: rect.right, y: logoCY },
                        opt, colour, 0.8, true, "Centre line H  y=" + fmt(logoCY, 3) + "pt");
            }
            if (opt.diagonals) {
                addLine(keyGroup, { x: bounds.left, y: bounds.top }, { x: bounds.right, y: bounds.bottom },
                        opt, faint, 0.7, true, "Diagonal TL-BR");
                addLine(keyGroup, { x: bounds.left, y: bounds.bottom }, { x: bounds.right, y: bounds.top },
                        opt, faint, 0.7, true, "Diagonal BL-TR");
            }
            if (opt.clearSpace) {
                var xUnit = Math.min(logoW, logoH) * opt.clearSpacePct / 100;
                addRect(keyGroup, bounds.left - xUnit, bounds.top + xUnit,
                        logoW + xUnit * 2, logoH + xUnit * 2, opt, colour, 1, true,
                        "Clear space x=" + fmt(xUnit, 3) + "pt (" + fmt(opt.clearSpacePct, 1) + "% of short side)");
                if (opt.cornerSquares > 0) {
                    var filledCorners = opt.cornerSquares === 1;
                    addHatchSquare(keyGroup, bounds.left - xUnit, bounds.top + xUnit, xUnit, opt, colour, filledCorners);
                    addHatchSquare(keyGroup, bounds.right, bounds.top + xUnit, xUnit, opt, colour, filledCorners);
                    addHatchSquare(keyGroup, bounds.left - xUnit, bounds.bottom, xUnit, opt, colour, filledCorners);
                    addHatchSquare(keyGroup, bounds.right, bounds.bottom, xUnit, opt, colour, filledCorners);
                }
                if (opt.labels) {
                    // Day 2 Tutor test: with x-dimension bars on, the four
                    // mid-side "x" labels repeated what the top/right x bars
                    // already say (x shown 9 times) and sat on the dashed
                    // clear-space line. Keep them only when there are no bars.
                    if (!opt.xDimensions) {
                        addLabel(keyGroup, "x", logoCX, bounds.top + xUnit + 2, opt, colour, "Label - clear space top");
                        addLabel(keyGroup, "x", logoCX, bounds.bottom - xUnit - opt.labelSize - 2, opt, colour, "Label - clear space bottom");
                        addLabel(keyGroup, "x", bounds.left - xUnit - opt.labelSize * 0.8, logoCY, opt, colour, "Label - clear space left");
                        addLabel(keyGroup, "x", bounds.right + xUnit + 3, logoCY, opt, colour, "Label - clear space right");
                        report.labels += 4;
                    }
                    addLabel(keyGroup, "x = " + measureText(xUnit, opt),
                             bounds.left - xUnit, bounds.top + xUnit + opt.labelSize * 0.7, opt, colour, "Label - x value");
                    report.labels += 1;
                }
            }
            if (opt.dimensions) {
                var dimOff = Math.max(10, opt.padding * 0.55);
                var tick = Math.max(3, opt.markerSize);
                var dimY = bounds.bottom - dimOff;
                addLine(keyGroup, { x: bounds.left, y: bounds.bottom - 2 }, { x: bounds.left, y: dimY - tick },
                        opt, faint, 0.7, false, "Dimension extension L");
                addLine(keyGroup, { x: bounds.right, y: bounds.bottom - 2 }, { x: bounds.right, y: dimY - tick },
                        opt, faint, 0.7, false, "Dimension extension R");
                addLine(keyGroup, { x: bounds.left, y: dimY }, { x: bounds.right, y: dimY },
                        opt, colour, 1, false, "Dimension width " + fmt(logoW, 3) + "pt");
                addLine(keyGroup, { x: bounds.left, y: dimY - tick }, { x: bounds.left, y: dimY + tick },
                        opt, colour, 1, false, "Dimension tick");
                addLine(keyGroup, { x: bounds.right, y: dimY - tick }, { x: bounds.right, y: dimY + tick },
                        opt, colour, 1, false, "Dimension tick");
                var dimX = bounds.right + dimOff;
                addLine(keyGroup, { x: bounds.right + 2, y: bounds.top }, { x: dimX + tick, y: bounds.top },
                        opt, faint, 0.7, false, "Dimension extension T");
                addLine(keyGroup, { x: bounds.right + 2, y: bounds.bottom }, { x: dimX + tick, y: bounds.bottom },
                        opt, faint, 0.7, false, "Dimension extension B");
                addLine(keyGroup, { x: dimX, y: bounds.bottom }, { x: dimX, y: bounds.top },
                        opt, colour, 1, false, "Dimension height " + fmt(logoH, 3) + "pt");
                addLine(keyGroup, { x: dimX - tick, y: bounds.top }, { x: dimX + tick, y: bounds.top },
                        opt, colour, 1, false, "Dimension tick");
                addLine(keyGroup, { x: dimX - tick, y: bounds.bottom }, { x: dimX + tick, y: bounds.bottom },
                        opt, colour, 1, false, "Dimension tick");
                if (opt.labels) {
                    addLabel(keyGroup, measureText(logoW, opt), logoCX - opt.labelSize * 1.6,
                             dimY - opt.labelSize - 3, opt, colour, "Label - width");
                    addLabel(keyGroup, measureText(logoH, opt), dimX + tick + 3,
                             logoCY, opt, colour, "Label - height");
                    addLabel(keyGroup, "W : H  =  1 : " + fmt(logoH / logoW, 3) +
                             "    (" + fmt(logoW / logoH, 3) + " : 1)",
                             bounds.left, dimY - opt.labelSize * 2.4 - 4, opt, colour, "Label - proportion");
                    report.labels += 3;
                }
            }
            if (opt.xDimensions) {
                var xDimGroup = keyGroup.groupItems.add();
                xDimGroup.name = "X-unit dimensions";
                var xu = Math.min(logoW, logoH) * opt.clearSpacePct / 100;
                if (xu > 0) {
                    report.xUnit = xu;
                    var barW = Math.max(1.2, opt.stroke * 4);
                    var topBarY = bounds.top + xu + Math.max(12, opt.padding * 0.45);
                    var botBarY = bounds.bottom - xu - Math.max(12, opt.padding * 0.45);
                    var leftBarX = bounds.left - xu - Math.max(12, opt.padding * 0.45);
                    var rightBarX = bounds.right + xu + Math.max(12, opt.padding * 0.45);
                    // Day 2 Tutor test: bars floated with nothing tying their
                    // ends to the edges they measure. Faint witness lines run
                    // from each measured edge to just past its bar.
                    function witness(x1, y1, x2, y2) {
                        addLine(xDimGroup, { x: x1, y: y1 }, { x: x2, y: y2 }, opt, faint, 0.7, false,
                                "Dimension witness line");
                    }
                    witness(bounds.left, bounds.bottom - xu - 4, bounds.left, botBarY - 5);
                    witness(bounds.right, bounds.bottom - xu - 4, bounds.right, botBarY - 5);
                    witness(leftBarX - 5, bounds.top, bounds.left - xu - 4, bounds.top);
                    witness(leftBarX - 5, bounds.bottom, bounds.left - xu - 4, bounds.bottom);
                    witness(bounds.left - xu, bounds.top + xu + 4, bounds.left - xu, topBarY + 5);
                    witness(bounds.left, bounds.top + xu + 4, bounds.left, topBarY + 5);
                    witness(bounds.right, bounds.top + xu + 4, bounds.right, topBarY + 5);
                    witness(bounds.right + xu, bounds.top + xu + 4, bounds.right + xu, topBarY + 5);
                    witness(bounds.right + xu + 4, bounds.top + xu, rightBarX + 5, bounds.top + xu);
                    witness(bounds.right + xu + 4, bounds.top, rightBarX + 5, bounds.top);
                    witness(bounds.right + xu + 4, bounds.bottom, rightBarX + 5, bounds.bottom);
                    witness(bounds.right + xu + 4, bounds.bottom - xu, rightBarX + 5, bounds.bottom - xu);
                    function xBarH(x1, x2, y, label) {
                        var bar = addLine(xDimGroup, { x: x1, y: y }, { x: x2, y: y }, opt, colour, 1, false,
                                          "Dimension bar " + label);
                        bar.strokeWidth = barW;
                        if (opt.labels) {
                            // Centre by estimated text width; a fixed offset
                            // left long labels ("42.89x") visibly off-centre.
                            addLabel(xDimGroup, label,
                                     (x1 + x2) / 2 - label.length * opt.labelSize * 0.31,
                                     y + 3, opt, colour, "Label - " + label);
                            report.labels++;
                        }
                    }
                    function xBarV(x, y1, y2, label) {
                        var bar = addLine(xDimGroup, { x: x, y: y1 }, { x: x, y: y2 }, opt, colour, 1, false,
                                          "Dimension bar " + label);
                        bar.strokeWidth = barW;
                        if (opt.labels) {
                            // End the text a fixed gap left of the bar; a fixed
                            // offset put "16x" almost touching its bar.
                            addLabel(xDimGroup, label,
                                     x - label.length * opt.labelSize * 0.62 - 5,
                                     (y1 + y2) / 2, opt, colour, "Label - " + label);
                            report.labels++;
                        }
                    }
                    xBarH(bounds.left, bounds.right, botBarY, xLabel(logoW, xu));
                    xBarV(leftBarX, bounds.bottom, bounds.top, xLabel(logoH, xu));
                    xBarH(bounds.left - xu, bounds.left, topBarY, "x");
                    xBarH(bounds.right, bounds.right + xu, topBarY, "x");
                    xBarV(rightBarX, bounds.top, bounds.top + xu, "x");
                    xBarV(rightBarX, bounds.bottom - xu, bounds.bottom, "x");
                    var split = opt.clusterBoxes ? findClusterSplit() : null;
                    if (split) {
                        addRect(xDimGroup, split.left.left, split.left.top,
                                split.left.right - split.left.left, split.left.top - split.left.bottom,
                                opt, colour, 0.8, false, "Icon / left cluster box");
                        addRect(xDimGroup, split.right.left, split.right.top,
                                split.right.right - split.right.left, split.right.top - split.right.bottom,
                                opt, colour, 0.8, false, "Wordmark / right cluster box");
                        xBarH(split.left.left, split.left.right, topBarY + opt.labelSize * 1.8,
                              xLabel(split.left.right - split.left.left, xu));
                        xBarH(split.right.left, split.right.right, topBarY + opt.labelSize * 1.8,
                              xLabel(split.right.right - split.right.left, xu));
                        xBarH(split.left.right, split.right.left, bounds.bottom - xu * 0.5,
                              xLabel(split.gap, xu));
                        report.clusterGap = split.gap;
                    }
                }
            }
            if (opt.extendEdges) {
                var edgeGroup = keyGroup.groupItems.add();
                edgeGroup.name = "Straight edge extensions";
                var edges = collectEdges(opt);
                report.edges = edges.length;
                var seenAngles = {};
                var ei;
                for (ei = 0; ei < edges.length; ei++) {
                    var edge = edges[ei];
                    // Day 1 Tutor test: H/V edge lines duplicated alignment
                    // lines at the same coordinate and darkened the sheet.
                    if (opt._alignXs) {
                        var eDeg = edge.angle * 180 / Math.PI;
                        var dupTol = Math.max(opt.lineTol, logoH * 0.015);
                        var dupList = null, dupCoord = 0, di;
                        if (eDeg < 1 || eDeg > 179) { dupList = opt._alignYs; dupCoord = edge.through.y; }
                        else if (Math.abs(eDeg - 90) < 1) { dupList = opt._alignXs; dupCoord = edge.through.x; }
                        if (dupList) {
                            var isDup = false;
                            for (di = 0; di < dupList.length; di++) {
                                if (Math.abs(dupList[di] - dupCoord) <= dupTol) { isDup = true; break; }
                            }
                            if (isDup) continue;
                        }
                    }
                    var clipped = clipLineToRect(edge.through, edge.angle, rect);
                    if (!clipped) continue;
                    var deg = edge.angle * 180 / Math.PI;
                    addLine(edgeGroup, clipped[0], clipped[1], opt, faint, 0.7, false,
                            "Edge line " + fmt(deg, 2) + " deg  from " + edge.sources + " segment(s)");
                    if (opt.labels && opt.angleLabels) {
                        var isHV = deg < 0.05 || Math.abs(deg - 90) < 0.05 || deg > 179.95;
                        var key = fmt(deg, 1);
                        if (!isHV && !seenAngles[key]) {
                            seenAngles[key] = true;
                            addLabel(edgeGroup, fmt(deg, 1) + "\u00B0",
                                     edge.mid.x + 3, edge.mid.y + 3, opt, colour, "Label - angle " + key);
                            report.labels++;
                        }
                    }
                }
            }
            if (opt.anchorMarkers) {
                var markerGroup = keyGroup.groupItems.add();
                markerGroup.name = "Anchor points";
                var seenPts = {}, ai;
                for (ai = 0; ai < anchors.length; ai++) {
                    var aKey = fmt(anchors[ai].x, 2) + "|" + fmt(anchors[ai].y, 2);
                    if (seenPts[aKey]) continue;
                    seenPts[aKey] = true;
                    addMarker(markerGroup, anchors[ai], opt.markerSize, opt.markerShape, opt, colour,
                              "Anchor " + fmt(anchors[ai].x, 2) + "," + fmt(anchors[ai].y, 2));
                    report.markers++;
                }
            }
            if (opt.handles) {
                var handleGroup = keyGroup.groupItems.add();
                handleGroup.name = "Bezier handles";
                var hi;
                for (hi = 0; hi < segments.length; hi++) {
                    var hs = segments[hi];
                    if (dist(hs.p0, hs.p1) > 0.01) {
                        addLine(handleGroup, hs.p0, hs.p1, opt, faint, 0.6, false, "Handle");
                        addMarker(handleGroup, hs.p1, Math.max(1.5, opt.markerSize * 0.5), 0, opt, faint, "Handle point");
                    }
                    if (dist(hs.p3, hs.p2) > 0.01) {
                        addLine(handleGroup, hs.p3, hs.p2, opt, faint, 0.6, false, "Handle");
                        addMarker(handleGroup, hs.p2, Math.max(1.5, opt.markerSize * 0.5), 0, opt, faint, "Handle point");
                    }
                }
            }
            if (opt.minSizeShow) {
                try {
                    var minGroup = keyGroup.groupItems.add();
                    minGroup.name = "Minimum size " + fmt(opt.minSizeMm, 1) + " mm wide";
                    var mi;
                    for (mi = 0; mi < selectedItems.length; mi++) {
                        try { selectedItems[mi].duplicate(minGroup, ElementPlacement.PLACEATEND); } catch (e) {}
                    }
                    var targetW = opt.minSizeMm * 72 / 25.4;
                    var pct = targetW / logoW * 100;
                    var minTop = bounds.bottom - opt.padding - opt.labelSize * 3.5;
                    minGroup.resize(pct, pct, true, true, true, true, pct, Transformation.TOPLEFT);
                    minGroup.position = [bounds.left, minTop];
                    if (opt.labels) {
                        addLabel(keyGroup, "Minimum size: " + fmt(opt.minSizeMm, 1) + " mm wide",
                                 bounds.left, minTop - logoH * pct / 100 - opt.labelSize - 3,
                                 opt, colour, "Label - minimum size");
                        report.labels++;
                    }
                } catch (e2) { /* minimum-size copy is optional; construction stays valid */ }
            }
        }

        if (opt.presentationText) {
            var presGroup = root.groupItems.add();
            presGroup.name = "Presentation text (editable)";
            // Per-look text colour: hardcoded #111111 was invisible on the
            // Blueprint (1.11:1) and Dark Studio (1.08:1) sheets (Day 7).
            var textColour = makeColour(opt.presentationHex || "#111111");
            var savedSize = opt.labelSize;
            opt.labelSize = Math.max(9, savedSize * 1.15);
            addLabel(presGroup, "LOGO", rect.left + opt.labelSize, rect.top - opt.labelSize * 1.4, opt, textColour, "Presentation - logo");
            addLabel(presGroup, "CONSTRUCTION", rect.left + opt.labelSize, rect.top - opt.labelSize * 2.7, opt, textColour, "Presentation - construction");
            // Right-side lines are right-aligned by estimated text width;
            // fixed offsets clipped them at the artboard edge (Day 1 test).
            function rightX(text) {
                return rect.right - opt.labelSize - text.length * opt.labelSize * 0.62;
            }
            if (opt.brandName) {
                addLabel(presGroup, opt.brandName, rightX(opt.brandName),
                         rect.top - opt.labelSize * 1.4, opt, textColour, "Presentation - brand");
                addLabel(presGroup, "BRAND IDENTITY", rightX("BRAND IDENTITY"),
                         rect.top - opt.labelSize * 2.7, opt, textColour, "Presentation - brand identity");
            }
            if (opt.designerName) {
                // Bottom lines sit a little higher than before: at 1.1x the
                // text frame touched the sheet's bottom edge (Day 7 preview).
                addLabel(presGroup, "DESIGNED BY", rect.left + opt.labelSize, rect.bottom + opt.labelSize * 2.65, opt, textColour, "Presentation - designed by");
                addLabel(presGroup, opt.designerName, rect.left + opt.labelSize, rect.bottom + opt.labelSize * 1.35, opt, textColour, "Presentation - designer");
            }
            addLabel(presGroup, "\u00A9 ALL RIGHTS RESERVED", rightX("\u00A9 ALL RIGHTS RESERVED"),
                     rect.bottom + opt.labelSize * 1.35, opt, textColour, "Presentation - rights");
            opt.labelSize = savedSize;
            report.labels += 6;
        }

        return report;
    }

    /* ============================================================
       Interface - every value is typed, nothing is guessed
       ============================================================ */

    function reportText(report, opt) {
        var lines = [];
        if (opt.useGrid) {
            lines.push("Grid: " + report.gridLines + " lines, unit " + fmt(report.gridUnitX, 3) + " pt" +
                (Math.abs(report.gridUnitX - report.gridUnitY) > 0.001 ? " x " + fmt(report.gridUnitY, 3) + " pt" : " square") + ".");
        }
        if (opt.useGeometric) {
            lines.push("Geometric: " + report.circles + " circle(s) drawn" +
                (report.circlesFound > report.circles ? " of " + report.circlesFound + " found (raise Maximum circles to see all)" : "") +
                ", worst fit error " + fmt(report.maxCircleError, 3) + " pt. " +
                report.circleRejected + " curve(s) did not fit a circle inside your tolerance and were left alone.");
        }
        if (opt.useKeyline) {
            if (opt.xDimensions && report.xUnit) {
                // Keyline preset: edge extensions / markers are off, so the
                // old "0 edge lines, 0 markers" line said nothing useful.
                lines.push("Keyline: logo " + fmt(logoW, 2) + " x " + fmt(logoH, 2) + " pt = " +
                    xLabel(logoW, report.xUnit) + " wide x " + xLabel(logoH, report.xUnit) +
                    " high, x = " + fmt(report.xUnit, 2) + " pt clear space on all sides" +
                    (report.clusterGap ? ", icon-to-wordmark gap " + xLabel(report.clusterGap, report.xUnit) : "") + ".");
            } else {
                lines.push("Keyline: logo " + fmt(logoW, 2) + " x " + fmt(logoH, 2) + " pt, W:H = 1:" + fmt(logoH / logoW, 3) +
                    ", " + report.edges + " unique edge line(s), " + report.markers + " anchor marker(s).");
            }
        }
        if (!opt.useGrid && !opt.useGeometric && !opt.useKeyline) {
            lines.push("Tick at least one construction type at the top.");
        }
        return lines.join("\n");
    }

        var layer = freshOutputLayer();
        var report = buildConstruction(layer, opt);
        // Deselect: selected paths draw magenta layer-colour edges,
        // which looked like a pink outline logo in the Lumera test.
        try { doc.selection = null; } catch (eSel) {}
        try { app.redraw(); } catch (e) {}
        return { ok: true, message: "Built on layer \"" + layer.name + "\".\n" +
                 reportText(report, opt) +
                 "\nEverything is editable. Original logo unchanged." };
}

/* ============================================================
   Ememty Studio Phase 1 - extra tools
   Lockup balance, app icon, scale test, grid maker.
   Pure math helpers are kept separate so they can be tested.
   ============================================================ */

function emJson(obj) {
    function esc(s) {
        return '"' + String(s).replace(/\\/g, "\\\\").replace(/"/g, '\\"')
            .replace(/\n/g, "\\n").replace(/\r/g, "\\r").replace(/\t/g, "\\t") + '"';
    }
    if (obj === null || typeof obj === "undefined") return "null";
    if (typeof obj === "number" || typeof obj === "boolean") return String(obj);
    if (typeof obj === "string") return esc(obj);
    var parts = [], k;
    if (obj instanceof Array) {
        for (k = 0; k < obj.length; k++) parts.push(emJson(obj[k]));
        return "[" + parts.join(",") + "]";
    }
    for (k in obj) {
        if (obj.hasOwnProperty(k)) parts.push(esc(k) + ":" + emJson(obj[k]));
    }
    return "{" + parts.join(",") + "}";
}
function emOk(message) { return emJson({ ok: true, message: message }); }
function emErr(message) { return emJson({ ok: false, error: message }); }
function emParse(json) {
    try { return eval("(" + json + ")"); } catch (e) { return {}; }
}
function emHexColour(hex) {
    var h = String(hex || "").replace(/^#/, "");
    if (!/^[0-9a-fA-F]{6}$/.test(h)) h = "111111";
    var c = new RGBColor();
    c.red = parseInt(h.substring(0, 2), 16);
    c.green = parseInt(h.substring(2, 4), 16);
    c.blue = parseInt(h.substring(4, 6), 16);
    return c;
}
function emDoc() {
    if (!app.documents || app.documents.length === 0) return null;
    return app.activeDocument;
}
function emSelection(doc) {
    var items = [], i;
    if (!doc.selection) return items;
    for (i = 0; i < doc.selection.length; i++) {
        var it = doc.selection[i], layerName = "";
        try { layerName = it.layer ? it.layer.name : ""; } catch (e) {}
        if (layerName.indexOf("Logo Construction - Ememty Studio") === 0) continue;
        if (layerName.indexOf("_Logo Construction Preview") === 0) continue;
        items.push(it);
    }
    // One group selected: work with its children (icon + typography).
    if (items.length === 1 && items[0].typename === "GroupItem" && items[0].pageItems.length > 1) {
        var children = [];
        for (i = 0; i < items[0].pageItems.length; i++) children.push(items[0].pageItems[i]);
        return children;
    }
    return items;
}
function emBounds(item) {
    var b = item.geometricBounds; // [left, top, right, bottom]
    return { left: b[0], top: b[1], right: b[2], bottom: b[3],
             width: b[2] - b[0], height: b[1] - b[3],
             cx: (b[0] + b[2]) / 2, cy: (b[1] + b[3]) / 2 };
}
function emUnionBounds(list) {
    var u = null, i;
    for (i = 0; i < list.length; i++) {
        var b = emBounds(list[i]);
        if (!u) { u = { left: b.left, top: b.top, right: b.right, bottom: b.bottom }; }
        else {
            if (b.left < u.left) u.left = b.left;
            if (b.right > u.right) u.right = b.right;
            if (b.top > u.top) u.top = b.top;
            if (b.bottom < u.bottom) u.bottom = b.bottom;
        }
    }
    if (u) {
        u.width = u.right - u.left; u.height = u.top - u.bottom;
        u.cx = (u.left + u.right) / 2; u.cy = (u.top + u.bottom) / 2;
    }
    return u;
}

/* Pure: largest gap split along one axis.
   axis "x": icon left / text right. axis "y": icon top / text bottom
   (already-stacked lockup, so Gap/Text still work after V Balance).
   Day 3 fix: threshold raised. A wordmark's letter gaps (Tutor: 13.35pt
   on 720pt wide) must never count as an icon/text split, or H Balance
   would tear the wordmark apart between two letters. */
function emClusterSplit(boundsList, axis) {
    if (!boundsList || boundsList.length < 2) return null;
    var sorted = boundsList.slice().sort(function (a, b) {
        return axis === "y" ? b.top - a.top : a.left - b.left;
    });
    var minL = sorted[0].left, maxR = sorted[0].right,
        minB = sorted[0].bottom, maxT = sorted[0].top, i;
    for (i = 0; i < sorted.length; i++) {
        if (sorted[i].left < minL) minL = sorted[i].left;
        if (sorted[i].right > maxR) maxR = sorted[i].right;
        if (sorted[i].bottom < minB) minB = sorted[i].bottom;
        if (sorted[i].top > maxT) maxT = sorted[i].top;
    }
    var bestGap = 0, bestAt = -1;
    var running = axis === "y" ? sorted[0].bottom : sorted[0].right;
    for (i = 1; i < sorted.length; i++) {
        var gap = axis === "y" ? running - sorted[i].top
                               : sorted[i].left - running;
        if (gap > bestGap) { bestGap = gap; bestAt = i; }
        if (axis === "y") { if (sorted[i].bottom < running) running = sorted[i].bottom; }
        else if (sorted[i].right > running) running = sorted[i].right;
    }
    var totalW = maxR - minL, totalH = maxT - minB;
    var threshold = Math.max(4, totalW * 0.035, totalH * 0.08);
    if (bestAt < 1 || bestGap < threshold) return null;
    return { at: bestAt, gap: bestGap, sorted: sorted, axis: axis };
}
function emClusterSplitIndex(boundsList) {
    var s = emClusterSplit(boundsList, "x");
    return s ? s.at : -1;
}
function emClusters(items) {
    var withBounds = [], i;
    for (i = 0; i < items.length; i++) withBounds.push({ item: items[i], b: emBounds(items[i]) });
    var boundsList = [];
    for (i = 0; i < withBounds.length; i++) boundsList.push(withBounds[i].b);
    var sx = emClusterSplit(boundsList, "x");
    var sy = emClusterSplit(boundsList, "y");
    // Prefer the clearer separation; stacked lockups split on y.
    var split = null;
    if (sx && sy) split = sy.gap > sx.gap ? sy : sx;
    else split = sx || sy;
    if (!split) return null;
    var ordered = withBounds.slice().sort(function (a, b) {
        return split.axis === "y" ? b.b.top - a.b.top : a.b.left - b.b.left;
    });
    var icon = [], text = [];
    for (i = 0; i < ordered.length; i++) {
        if (i < split.at) icon.push(ordered[i].item); else text.push(ordered[i].item);
    }
    return { icon: icon, text: text, axis: split.axis, gap: split.gap,
             iconBounds: emUnionBounds(icon), textBounds: emUnionBounds(text) };
}
/* Scale every item about the CLUSTER centre, not its own centre.
   Day 3 fix: per-item centres made letters grow in place, changed
   letter spacing unevenly and pushed counters off-centre. */
function emScaleItemsAbout(items, pct, centreBounds) {
    var s = pct / 100, i;
    for (i = 0; i < items.length; i++) {
        var b = emBounds(items[i]);
        try {
            items[i].resize(pct, pct, true, true, true, true, pct, Transformation.CENTER);
            items[i].translate((b.cx - centreBounds.cx) * (s - 1),
                               (b.cy - centreBounds.cy) * (s - 1));
        } catch (e) {}
    }
}

/* Pure balance math. mode: "H" side-by-side, "V" stacked.
   ratio: "optical" gap = 0.30 x icon height,
          "golden"  gap = icon height / 1.618 x 0.618 (icon height x 0.382).
   Returns target gap + how far the text cluster must move. */
function emBalanceMath(iconB, textB, mode, ratio) {
    var gap = ratio === "golden" ? iconB.height * 0.381966 : iconB.height * 0.30;
    if (mode === "V") {
        return { gap: gap,
                 dx: iconB.cx - textB.cx,
                 dy: (iconB.bottom - gap - textB.height / 2) - textB.cy };
    }
    return { gap: gap,
             dx: (iconB.right + gap + textB.width / 2) - textB.cx,
             dy: iconB.cy - textB.cy };
}
function emMoveItems(items, dx, dy) {
    var i;
    for (i = 0; i < items.length; i++) {
        try { items[i].translate(dx, dy); } catch (e) {}
    }
}

/* ---- App icon helpers (Day 4) ----
   Padding is a PERCENT of the frame, not absolute pt: 24pt was 3.3% of
   the 720pt Tutor wordmark but 24% of a 100pt icon, so the same setting
   meant something different on every logo. Padding p means the longest
   side of the artwork occupies (100 - 2p)% of the frame.
   Circle: the frame is enlarged further when needed so the artwork's
   bounding-box corners stay inside the circle (old code let the Tutor
   T spill ~22pt outside its circle at the default padding). Diagonal
   clearance ends up at half the side padding, as a % of the frame. */
function emAppIconMath(w, h, shape, paddingPct) {
    var pct = parseFloat(paddingPct);
    if (isNaN(pct)) pct = 16;
    pct = Math.max(0, Math.min(40, pct));
    var p = pct / 100;
    var size = Math.max(w, h) / (1 - 2 * p);
    var circleEnlarged = false;
    if (shape === "circle") {
        var diag = Math.sqrt(w * w + h * h);
        var need = diag / (1 - p);
        if (need > size) { size = need; circleEnlarged = true; }
    }
    var aspect = h > 0 ? w / h : 0;
    return { size: size, paddingPct: pct, aspect: aspect,
             circleEnlarged: circleEnlarged,
             wide: aspect > 1.8 || (aspect > 0 && aspect < 0.55) };
}
function emHexRgb(hex) {
    var h = String(hex || "").replace(/^#/, "");
    if (!/^[0-9a-fA-F]{6}$/.test(h)) return null;
    return [parseInt(h.substring(0, 2), 16), parseInt(h.substring(2, 4), 16),
            parseInt(h.substring(4, 6), 16)];
}
function emContrastRatio(hexA, hexB) {
    function lum(rgb) {
        var out = [], i, c;
        for (i = 0; i < 3; i++) {
            c = rgb[i] / 255;
            out.push(c <= 0.03928 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4));
        }
        return 0.2126 * out[0] + 0.7152 * out[1] + 0.0722 * out[2];
    }
    var a = emHexRgb(hexA), b = emHexRgb(hexB);
    if (!a || !b) return 21;
    var la = lum(a), lb = lum(b);
    return (Math.max(la, lb) + 0.05) / (Math.min(la, lb) + 0.05);
}
/* Near-white fill = knockout/counter (Tutor o counter is a separate
   254,254,254 path). Recolouring it to the icon colour fills the
   counter in solid, so knockouts take the BG colour instead. */
function emIsKnockoutColour(colour) {
    if (!colour) return false;
    try {
        if (colour.typename === "RGBColor")
            return colour.red > 240 && colour.green > 240 && colour.blue > 240;
        if (colour.typename === "CMYKColor")
            return colour.cyan < 5 && colour.magenta < 5 &&
                   colour.yellow < 5 && colour.black < 5;
        if (colour.typename === "GrayColor") return colour.gray < 5;
    } catch (e) {}
    return false;
}
/* Selection as-is (no group expansion): app icon / scale test duplicate
   whole groups so nested groups / clipping masks survive. Generated
   Ememty layers are not valid sources for either tool. */
function emAppIconSelection(doc) {
    var items = [], generated = 0, i;
    if (!doc.selection) return { items: items, generated: generated };
    for (i = 0; i < doc.selection.length; i++) {
        var it = doc.selection[i], layerName = "";
        try { layerName = it.layer ? it.layer.name : ""; } catch (e) {}
        if (layerName.indexOf("Logo Construction - Ememty Studio") === 0 ||
            layerName.indexOf("_Logo Construction Preview") === 0 ||
            layerName.indexOf("App Icon - Ememty Studio") === 0 ||
            layerName.indexOf("Scale Test - Ememty Studio") === 0 ||
            layerName.indexOf("Grid Maker - Ememty Studio") === 0 ||
            layerName.indexOf("Corner Sync - Ememty Studio") === 0 ||
            layerName.indexOf("Pencil Sketch - Ememty Studio") === 0 ||
            layerName.indexOf("Bento - Ememty Studio") === 0) {
            generated++;
            continue;
        }
        items.push(it);
    }
    return { items: items, generated: generated };
}

/* ---- Scale test helpers (Day 5) ----
   Sizes are WIDTHS in pt, and the label must say so with the resulting
   height: a 16pt-wide Tutor wordmark is only 6.0pt high, which the old
   "16 pt" label hid. Copies sit BOTTOM-aligned on one baseline (old
   code top-aligned them, so labels staircased and small copies floated
   at the top). Label is two 9pt lines; widest line ~55pt still fits
   the tightest pitch (32pt copy + 30pt gap = 62pt), so labels on one
   line under the baseline never overlap. */
function emScaleTestMath(w, h) {
    var widths = [200, 128, 64, 32, 16], gap = 30, copies = [], i;
    for (i = 0; i < widths.length; i++) {
        copies.push({ w: widths[i], h: h * widths[i] / w,
                      pct: widths[i] / w * 100 });
    }
    var rowWidth = gap * (widths.length - 1);
    for (i = 0; i < widths.length; i++) rowWidth += widths[i];
    return { copies: copies, gap: gap, rowWidth: rowWidth,
             maxH: copies[0].h, labelGap: 12,
             rowHeight: copies[0].h + 12 + 24,
             aspect: h > 0 ? w / h : 0 };
}
function emFormat1(v) { return (Math.round(v * 10) / 10).toFixed(1); }
/* Count gradient fills / stroked paths in a selection (recursive), so
   the report can warn that gradients go muddy and hairline strokes
   vanish at the small sizes instead of staying silent. */
function emCountPaint(item, stats) {
    var k;
    try {
        if (item.typename === "PathItem") {
            if (item.guides || item.clipping) return;
            if (item.filled && item.fillColor &&
                item.fillColor.typename === "GradientColor") stats.gradients++;
            if (item.stroked) stats.stroked++;
        } else if (item.typename === "CompoundPathItem") {
            for (k = 0; k < item.pathItems.length; k++)
                emCountPaint(item.pathItems[k], stats);
        } else if (item.typename === "GroupItem") {
            for (k = 0; k < item.pageItems.length; k++)
                emCountPaint(item.pageItems[k], stats);
        }
    } catch (e) {}
}


/* ---- Auto Kern helpers (Phase 2, Day 8) ----
   Outlined type only: Illustrator kerning works on live text, this
   moves the outlined letter shapes themselves. The gap between two
   letters is measured as OPTICAL AREA, not bounding-box distance:
   scan horizontal rows through the shared letter band, take the
   white distance between the facing ink edges on each row, cap each
   row at 0.30 x band height (open tops / counters / crossbars would
   otherwise flood the average with rows where a letter recedes),
   then average. Tutor wordmark (720 x 268.59 pt, band 162 pt):
   bbox gaps are T-u -94.6, u-t 13.4, t-o -1.1, o-r 9.0 pt (the T
   bar hangs over the u, the t crossbar nearly touches the o), so a
   bbox kern would tear it apart. Optical gaps are 27.1 / 33.3 /
   36.4 / 27.3 pt (target 30.3), so Auto Kern only nudges:
   u +3.2, t +0.2, o -3.1, r -0.1 pt, first letter fixed, word
   width -0.1 pt. A closest-gap floor (6.5 pt) stops t-o closing
   fully: its tightest row (t crossbar to o, 9.8 pt) would nearly
   touch, so that pair lands at 33.2 pt optical / 6.5 pt closest. */
function emKernMedian(values) {
    var v = values.slice().sort(function (a, b) { return a - b; });
    var n = v.length;
    if (n === 0) return 0;
    return n % 2 ? v[(n - 1) / 2] : (v[n / 2 - 1] + v[n / 2]) / 2;
}
/* Pure kern math. pairs: [{optical, minGap}] left to right.
   Target = median optical gap (the word's own tracking is kept,
   only unevenness is removed). Returns per-pair shifts and the
   cumulative move for each letter (letter 0 always 0), or an error
   when the selection does not look like one kernable word. */
function emKernMath(pairs, bandH) {
    var i, opticals = [];
    for (i = 0; i < pairs.length; i++) opticals.push(pairs[i].optical);
    var target = emKernMedian(opticals);
    var floor = Math.max(1.5, bandH * 0.04);
    var shifts = [], cumulative = [0], clamped = [], total = 0;
    for (i = 0; i < pairs.length; i++) {
        if (pairs[i].minGap < -0.5)
            return { error: "Letters " + (i + 1) + " and " + (i + 2) +
                " already overlap by " + emFormat1(-pairs[i].minGap) +
                " pt at their closest row, so nothing was moved. " +
                "Separate them by hand first, or select one word at a time." };
        if ((pairs[i].rawMean || pairs[i].optical) > bandH * 0.60)
            return { error: "The gap between letters " + (i + 1) + " and " +
                (i + 2) + " is about " +
                emFormat1(pairs[i].rawMean || pairs[i].optical) +
                " pt, much wider than the other letter gaps. That looks " +
                "like a word space or an icon, not one word, so nothing " +
                "was moved. Select a single word only." };
        var shift = target - pairs[i].optical;
        if (Math.abs(shift) > bandH * 0.30)
            return { error: "Making letters " + (i + 1) + " and " + (i + 2) +
                " even would move a letter by " + emFormat1(Math.abs(shift)) +
                " pt, which would damage the wordmark, so nothing was " +
                "moved. Check the selection is one outlined word." };
        var isClamped = false;
        if (shift < 0) {
            var maxClose = pairs[i].minGap - floor;
            if (maxClose < 0) maxClose = 0;
            if (-shift > maxClose) { shift = -maxClose; isClamped = true; }
        }
        shifts.push(shift);
        clamped.push(isClamped);
        total += shift;
        if (Math.abs(total) > bandH * 0.45)
            return { error: "Evening these gaps would shift the end of " +
                "the word by " + emFormat1(Math.abs(total)) + " pt, which " +
                "would damage the wordmark, so nothing was moved." };
        cumulative.push(total);
    }
    return { target: target, floor: floor, shifts: shifts,
             cumulative: cumulative, clamped: clamped };
}
/* Flatten one path's beziers to a polygon for scanline measuring. */
function emKernFlatten(item) {
    var pts = item.pathPoints, poly = [], i, j;
    if (!pts || pts.length < 2) return poly;
    var SUB = 12;
    for (i = 0; i < pts.length; i++) {
        var a = pts[i], b = pts[(i + 1) % pts.length];
        var p0 = a.anchor, p1 = a.rightDirection,
            p2 = b.leftDirection, p3 = b.anchor;
        for (j = 0; j < SUB; j++) {
            var t = j / SUB, mt = 1 - t;
            poly.push([
                mt * mt * mt * p0[0] + 3 * mt * mt * t * p1[0] +
                3 * mt * t * t * p2[0] + t * t * t * p3[0],
                mt * mt * mt * p0[1] + 3 * mt * mt * t * p1[1] +
                3 * mt * t * t * p2[1] + t * t * t * p3[1]]);
        }
    }
    return poly;
}
/* Collect ink polygons under an item. Near-white filled paths are
   counters/knockouts (Tutor o counter): they move with their letter
   but are not ink, so they never set a letter's edge. */
function emKernCollect(item, out, stats) {
    var k;
    try {
        if (item.locked) stats.locked++;
        if (item.hidden) stats.hidden++;
        if (item.typename === "TextFrame") { stats.text++; return; }
        if (item.typename === "PathItem") {
            if (item.guides || item.clipping) { stats.guides++; return; }
            var poly = emKernFlatten(item);
            if (poly.length < 3) return;
            var knockout = item.filled && emIsKnockoutColour(item.fillColor);
            if (knockout) stats.knockouts++;
            if (!item.filled && item.stroked) stats.strokedOnly++;
            out.push({ poly: poly, knockout: knockout });
        } else if (item.typename === "CompoundPathItem") {
            for (k = 0; k < item.pathItems.length; k++)
                emKernCollect(item.pathItems[k], out, stats);
        } else if (item.typename === "GroupItem") {
            for (k = 0; k < item.pageItems.length; k++)
                emKernCollect(item.pageItems[k], out, stats);
        } else {
            stats.unsupported++;
        }
    } catch (e) { stats.unsupported++; }
}
/* Facing ink edges of a unit on one scan row: [leftmost, rightmost]
   or null when the row misses the letter. Only the outer edges set
   the white gap, so counters inside the span do not matter. */
function emKernRowEdges(polys, y) {
    var lo = null, hi = null, i, j;
    for (i = 0; i < polys.length; i++) {
        var poly = polys[i];
        for (j = 0; j < poly.length; j++) {
            var a = poly[j], b = poly[(j + 1) % poly.length];
            if ((a[1] <= y && y < b[1]) || (b[1] <= y && y < a[1])) {
                var x = a[0] + (y - a[1]) * (b[0] - a[0]) / (b[1] - a[1]);
                if (lo === null || x < lo) lo = x;
                if (hi === null || x > hi) hi = x;
            }
        }
    }
    return lo === null ? null : [lo, hi];
}
/* Optical + closest gap between two neighbouring units. */
function emKernPairGap(leftPolys, rightPolys, bandBottom, bandTop, bandH) {
    var cap = bandH * 0.30;
    var rows = 90, step = (bandTop - bandBottom) / rows;
    var sum = 0, rawSum = 0, count = 0, minGap = null, i;
    for (i = 0; i < rows; i++) {
        var y = bandBottom + (i + 0.5) * step;
        var le = emKernRowEdges(leftPolys, y);
        var re = emKernRowEdges(rightPolys, y);
        if (!le || !re) continue;
        var gap = re[0] - le[1];
        sum += Math.min(gap, cap);
        rawSum += gap;
        count++;
        if (minGap === null || gap < minGap) minGap = gap;
    }
    if (count < 8) return null;
    return { optical: sum / count, rawMean: rawSum / count,
             minGap: minGap, rows: count };
}

/* ---- Corner Sync helpers (Phase 2) ----
   PiixGrid reference: icon is rounded, typography corners are sharp;
   select both, Corner Sync rounds the typography corners to match,
   original stays, a new copy is created, Roundness +/- adjusts.
   Honest limits: ExtendScript has no live-corner API, so this is
   anchor surgery on a COPY only. Only corners where two STRAIGHT
   segments meet at an angle can be rounded; a corner next to a
   curve is skipped (trimming it would distort the curve), and the
   trim is clamped so it never eats more than 45% of either edge
   (two corners sharing one edge share 90% of it), so the effective
   radius can be smaller than the detected one. That is reported.
   Radius detection: a "corner arc" is a curved chain between two
   near-straight edge runs whose sampled points fit one circle
   (sweep 45-135 deg, fit error small, tangents matching the edges,
   radius 2-35% of the path height, edge runs at least 0.6x radius).
   Tutor simulation: T stem-bottom arc fits r 51.1 (sweep 78.5,
   err 0.26); the swoosh inner arc r 87.9 is rejected (too large,
   short edge run), the r 3.1 notch is rejected (too small). The
   detected radius is the SMALLEST corner arc: larger arcs are
   bowls/terminals (u bowl r 67.9/71.1 rejected by size, t bowl
   r 53.5 and inner r 19.0 pass but lose to the u fillet r 15.6
   when the whole wordmark is selected with no separate icon). */
function emCornerDist(a, b) {
    var dx = b[0] - a[0], dy = b[1] - a[1];
    return Math.sqrt(dx * dx + dy * dy);
}
function emCornerHandleLen(p, key) { return emCornerDist(p.anchor, p[key]); }
/* Collapse duplicate anchors (PDF-extracted artwork like the Tutor T
   has 83 anchors, half of them duplicates) and drop redundant
   anchors sitting on a straight edge (Tutor u has a 2.2 pt step
   anchor on its left stem edge; without this its top corner could
   only trim 2.0 pt while the right stem trimmed 18). */
function emCornerClean(points) {
    var out = [], removed = 0, i, q;
    for (i = 0; i < points.length; i++) {
        q = points[i];
        if (out.length && emCornerDist(q.anchor, out[out.length - 1].anchor) < 0.01) {
            out[out.length - 1].right = [q.right[0], q.right[1]];
            removed++;
        } else {
            out.push({ anchor: [q.anchor[0], q.anchor[1]],
                       left: [q.left[0], q.left[1]],
                       right: [q.right[0], q.right[1]] });
        }
    }
    if (out.length > 1 &&
        emCornerDist(out[0].anchor, out[out.length - 1].anchor) < 0.01) {
        out[0].left = out[out.length - 1].left;
        out.pop(); removed++;
    }
    var changed = true;
    while (changed && out.length > 3) {
        changed = false;
        for (i = 0; i < out.length; i++) {
            var prev = out[(i + out.length - 1) % out.length];
            var cur = out[i], nxt = out[(i + 1) % out.length];
            if (emCornerHandleLen(prev, "right") > 0.01 ||
                emCornerHandleLen(cur, "left") > 0.01 ||
                emCornerHandleLen(cur, "right") > 0.01 ||
                emCornerHandleLen(nxt, "left") > 0.01) continue;
            var vin = [cur.anchor[0] - prev.anchor[0],
                       cur.anchor[1] - prev.anchor[1]];
            var vout = [nxt.anchor[0] - cur.anchor[0],
                        nxt.anchor[1] - cur.anchor[1]];
            var lin = Math.sqrt(vin[0] * vin[0] + vin[1] * vin[1]);
            var lout = Math.sqrt(vout[0] * vout[0] + vout[1] * vout[1]);
            if (lin < 0.01 || lout < 0.01) continue;
            var cross = (vin[0] * vout[1] - vin[1] * vout[0]) / (lin * lout);
            var dot = (vin[0] * vout[0] + vin[1] * vout[1]) / (lin * lout);
            if (Math.abs(Math.atan2(cross, dot)) < 0.035) { // under ~2 deg
                out.splice(i, 1); removed++; changed = true; break;
            }
        }
    }
    return { points: out, removed: removed };
}
function emCornerSampleSeg(pts, i, n) {
    var a = pts[i], b = pts[(i + 1) % pts.length], out = [], j;
    for (j = 0; j <= n; j++) {
        var t = j / n, mt = 1 - t;
        out.push([
            mt * mt * mt * a.anchor[0] + 3 * mt * mt * t * a.right[0] +
            3 * mt * t * t * b.left[0] + t * t * t * b.anchor[0],
            mt * mt * mt * a.anchor[1] + 3 * mt * mt * t * a.right[1] +
            3 * mt * t * t * b.left[1] + t * t * t * b.anchor[1]]);
    }
    return out;
}
function emCornerSegFlat(pts, i) {
    var P = emCornerSampleSeg(pts, i, 10), a = P[0], b = P[P.length - 1];
    var chord = emCornerDist(a, b), j, dev = 0;
    if (chord < 0.01) return true;
    for (j = 0; j < P.length; j++) {
        var d = Math.abs((P[j][0] - a[0]) * (b[1] - a[1]) -
                         (P[j][1] - a[1]) * (b[0] - a[0])) / chord;
        if (d > dev) dev = d;
    }
    return dev <= Math.max(0.6, chord * 0.015);
}
function emCornerFitCircle(P) {
    var n = P.length, mx = 0, my = 0, i;
    for (i = 0; i < n; i++) { mx += P[i][0]; my += P[i][1]; }
    mx /= n; my /= n;
    var Suu = 0, Svv = 0, Suv = 0, Suuu = 0, Svvv = 0, Suvv = 0, Svuu = 0;
    for (i = 0; i < n; i++) {
        var u = P[i][0] - mx, v = P[i][1] - my;
        Suu += u * u; Svv += v * v; Suv += u * v;
        Suuu += u * u * u; Svvv += v * v * v;
        Suvv += u * v * v; Svuu += v * u * u;
    }
    var det = 2 * (Suu * Svv - Suv * Suv);
    if (Math.abs(det) < 1e-9) return null;
    var uc = (Svv * (Suuu + Suvv) - Suv * (Svvv + Svuu)) / det;
    var vc = (Suu * (Svvv + Svuu) - Suv * (Suuu + Suvv)) / det;
    var cx = mx + uc, cy = my + vc, r = 0, err = 0;
    for (i = 0; i < n; i++) r += emCornerDist(P[i], [cx, cy]);
    r /= n;
    for (i = 0; i < n; i++) {
        var e = Math.abs(emCornerDist(P[i], [cx, cy]) - r);
        if (e > err) err = e;
    }
    return { cx: cx, cy: cy, r: r, err: err };
}
/* Corner arcs in one closed path. Returns [{r, err, sweep, cx, cy}]. */
function emCornerFillets(rawPoints) {
    var pts = emCornerClean(rawPoints).points, n = pts.length, out = [];
    if (n < 4) return out;
    var minY = pts[0].anchor[1], maxY = minY, i, j;
    for (i = 0; i < n; i++) {
        if (pts[i].anchor[1] < minY) minY = pts[i].anchor[1];
        if (pts[i].anchor[1] > maxY) maxY = pts[i].anchor[1];
    }
    var pathH = maxY - minY;
    if (pathH < 1) return out;
    var flat = [], seen = [];
    for (i = 0; i < n; i++) { flat.push(emCornerSegFlat(pts, i)); seen.push(false); }
    function segLen(k) {
        return emCornerDist(pts[k].anchor, pts[(k + 1) % n].anchor);
    }
    function flatRun(idx, step) {
        var total = 0, k = idx, guard = 0;
        while (flat[(k % n + n) % n] && guard <= n) {
            total += segLen((k % n + n) % n);
            k += step; guard++;
        }
        return total;
    }
    function angleBetween(u, v) {
        var lu = Math.sqrt(u[0] * u[0] + u[1] * u[1]);
        var lv = Math.sqrt(v[0] * v[0] + v[1] * v[1]);
        if (lu < 0.001 || lv < 0.001) return 180;
        var c = (u[0] * v[0] + u[1] * v[1]) / (lu * lv);
        if (c > 1) c = 1; if (c < -1) c = -1;
        return Math.acos(c) * 180 / Math.PI;
    }
    for (i = 0; i < n; i++) {
        if (flat[i] || seen[i]) continue;
        var s = i;
        while (!flat[(s - 1 + n) % n] && (s - 1 + n) % n !== i) s = (s - 1 + n) % n;
        var chain = [], k = s;
        while (!flat[k % n] && chain.length < n) {
            chain.push(k % n); seen[k % n] = true; k++;
        }
        if (chain.length >= n) continue;
        var P = [];
        for (j = 0; j < chain.length; j++) {
            var sp = emCornerSampleSeg(pts, chain[j], 14);
            for (var m = 0; m < sp.length - 1; m++) P.push(sp[m]);
            if (j === chain.length - 1) P.push(sp[sp.length - 1]);
        }
        var fit = emCornerFitCircle(P);
        if (!fit || fit.r <= 0) continue;
        var sweep = 0, prevAng = Math.atan2(P[0][1] - fit.cy, P[0][0] - fit.cx);
        for (j = 1; j < P.length; j++) {
            var ang = Math.atan2(P[j][1] - fit.cy, P[j][0] - fit.cx);
            var dAng = ang - prevAng;
            while (dAng > Math.PI) dAng -= 2 * Math.PI;
            while (dAng < -Math.PI) dAng += 2 * Math.PI;
            sweep += dAng; prevAng = ang;
        }
        sweep = Math.abs(sweep * 180 / Math.PI);
        var prevSeg = (s - 1 + n) % n, nextSeg = (s + chain.length) % n;
        var prevDir = [pts[(prevSeg + 1) % n].anchor[0] - pts[prevSeg].anchor[0],
                       pts[(prevSeg + 1) % n].anchor[1] - pts[prevSeg].anchor[1]];
        var nextDir = [pts[(nextSeg + 1) % n].anchor[0] - pts[nextSeg].anchor[0],
                       pts[(nextSeg + 1) % n].anchor[1] - pts[nextSeg].anchor[1]];
        var tanIn = [P[2][0] - P[0][0], P[2][1] - P[0][1]];
        var tanOut = [P[P.length - 1][0] - P[P.length - 3][0],
                      P[P.length - 1][1] - P[P.length - 3][1]];
        if (sweep < 45 || sweep > 135) continue;
        if (fit.err > Math.max(0.6, fit.r * 0.02)) continue;
        if (fit.r < pathH * 0.02 || fit.r > pathH * 0.35) continue;
        if (flatRun(prevSeg, -1) < fit.r * 0.6) continue;
        if (flatRun(nextSeg, 1) < fit.r * 0.6) continue;
        if (angleBetween(prevDir, tanIn) > 20) continue;
        if (angleBetween(tanOut, nextDir) > 20) continue;
        out.push({ r: fit.r, err: fit.err, sweep: sweep,
                   cx: fit.cx, cy: fit.cy });
    }
    return out;
}
/* Detected radius from a list of paths' points: smallest corner arc. */
function emCornerDetect(pointsList) {
    var candidates = [], i, j;
    for (i = 0; i < pointsList.length; i++) {
        var f = emCornerFillets(pointsList[i]);
        for (j = 0; j < f.length; j++) candidates.push(f[j].r);
    }
    candidates.sort(function (a, b) { return a - b; });
    return { radius: candidates.length ? candidates[0] : null,
             candidates: candidates };
}
/* Pure rounding plan for one closed path at a target radius.
   Returns new anchor list + counts. Corners: two straight segments
   meeting at 25-155 deg. Trim d = r*tan(turn/2), clamped to 45% of
   either edge and to a 90% share of any shared edge. The corner
   anchor is replaced by two anchors joined by a cubic arc
   approximation (handle = 4/3*tan(turn/4)*effective r). */
function emCornerPlan(rawPoints, radius) {
    var cleaned = emCornerClean(rawPoints);
    var pts = cleaned.points, n = pts.length;
    var res = { points: pts, changed: 0, clamped: 0, convex: 0,
                concave: 0, skippedCurved: 0, skippedAngle: 0,
                skippedShort: 0, tiny: false, rMin: null, rMax: null,
                removed: cleaned.removed };
    if (n < 4) { res.tiny = true; return res; }
    var area = 0, i;
    for (i = 0; i < n; i++) {
        var a = pts[i].anchor, b = pts[(i + 1) % n].anchor;
        area += a[0] * b[1] - b[0] * a[1];
    }
    var wind = area > 0 ? 1 : -1;
    var corners = {};
    for (i = 0; i < n; i++) {
        var prev = pts[(i + n - 1) % n], cur = pts[i], nxt = pts[(i + 1) % n];
        var straight = emCornerHandleLen(prev, "right") <= 0.01 &&
                       emCornerHandleLen(cur, "left") <= 0.01 &&
                       emCornerHandleLen(cur, "right") <= 0.01 &&
                       emCornerHandleLen(nxt, "left") <= 0.01;
        /* Turn from tangents (handles when present, else neighbours),
           so smooth curve anchors are not counted as skipped corners. */
        var vin = emCornerHandleLen(cur, "left") > 0.01 ?
            [cur.anchor[0] - cur.left[0], cur.anchor[1] - cur.left[1]] :
            [cur.anchor[0] - prev.anchor[0], cur.anchor[1] - prev.anchor[1]];
        var vout = emCornerHandleLen(cur, "right") > 0.01 ?
            [cur.right[0] - cur.anchor[0], cur.right[1] - cur.anchor[1]] :
            [nxt.anchor[0] - cur.anchor[0], nxt.anchor[1] - cur.anchor[1]];
        var linT = Math.sqrt(vin[0] * vin[0] + vin[1] * vin[1]);
        var loutT = Math.sqrt(vout[0] * vout[0] + vout[1] * vout[1]);
        if (linT < 0.01 || loutT < 0.01) continue;
        var cross = (vin[0] * vout[1] - vin[1] * vout[0]) / (linT * loutT);
        var dot = (vin[0] * vout[0] + vin[1] * vout[1]) / (linT * loutT);
        var turn = Math.atan2(cross, dot) * 180 / Math.PI;
        if (Math.abs(turn) < 25) continue;
        if (!straight) {
            /* Count only truly sharp anchors (no handles of their own)
               blocked by a neighbouring curve. An anchor WITH handles
               is an already-rounded corner, not a skipped sharp one
               (Tutor u inner fillet anchors, r shoulder tip). */
            if (emCornerHandleLen(cur, "left") <= 0.01 &&
                emCornerHandleLen(cur, "right") <= 0.01)
                res.skippedCurved++;
            continue;
        }
        if (Math.abs(turn) > 155) { res.skippedAngle++; continue; }
        var lin = emCornerDist(prev.anchor, cur.anchor);
        var lout = emCornerDist(cur.anchor, nxt.anchor);
        if (lin < 0.01 || lout < 0.01) { res.skippedShort++; continue; }
        corners[i] = {
            turn: turn,
            uin: [(cur.anchor[0] - prev.anchor[0]) / lin,
                  (cur.anchor[1] - prev.anchor[1]) / lin],
            uout: [(nxt.anchor[0] - cur.anchor[0]) / lout,
                   (nxt.anchor[1] - cur.anchor[1]) / lout],
            lin: lin, lout: lout,
            d: radius * Math.tan(Math.abs(turn) * Math.PI / 360),
            convex: turn * wind > 0
        };
    }
    var allow = [];
    for (i = 0; i < n; i++) {
        var segLen = emCornerDist(pts[i].anchor, pts[(i + 1) % n].anchor);
        var d1 = corners[i] ? corners[i].d : 0;
        var d2 = corners[(i + 1) % n] ? corners[(i + 1) % n].d : 0;
        var scale = (d1 + d2 > segLen * 0.9 && d1 + d2 > 0) ?
                    segLen * 0.9 / (d1 + d2) : 1;
        allow.push([d1 * scale, d2 * scale]);
    }
    var out = [];
    for (i = 0; i < n; i++) {
        var c = corners[i], p = pts[i];
        if (!c) {
            out.push({ anchor: [p.anchor[0], p.anchor[1]],
                       left: [p.left[0], p.left[1]],
                       right: [p.right[0], p.right[1]] });
            continue;
        }
        var d = Math.min(c.d, c.lin * 0.45, c.lout * 0.45,
                         allow[(i + n - 1) % n][1], allow[i][0]);
        if (d < 0.5) {
            res.skippedShort++;
            out.push({ anchor: [p.anchor[0], p.anchor[1]],
                       left: [p.left[0], p.left[1]],
                       right: [p.right[0], p.right[1]] });
            continue;
        }
        var rEff = d / Math.tan(Math.abs(c.turn) * Math.PI / 360);
        if (d < c.d - 0.01) res.clamped++;
        res.changed++;
        if (c.convex) res.convex++; else res.concave++;
        if (res.rMin === null || rEff < res.rMin) res.rMin = rEff;
        if (res.rMax === null || rEff > res.rMax) res.rMax = rEff;
        var h = 4 / 3 * Math.tan(Math.abs(c.turn) * Math.PI / 720) * rEff;
        var A = [p.anchor[0] - c.uin[0] * d, p.anchor[1] - c.uin[1] * d];
        var B = [p.anchor[0] + c.uout[0] * d, p.anchor[1] + c.uout[1] * d];
        out.push({ anchor: A, left: [A[0], A[1]],
                   right: [A[0] + c.uin[0] * h, A[1] + c.uin[1] * h] });
        out.push({ anchor: B,
                   left: [B[0] - c.uout[0] * h, B[1] - c.uout[1] * h],
                   right: [B[0], B[1]] });
    }
    res.points = out;
    return res;
}
/* Collect PathItems under an item (groups/compound paths recursed). */
function emCornerCollect(item, out, stats) {
    var k;
    try {
        if (item.locked) stats.locked++;
        if (item.hidden) stats.hidden++;
        if (item.typename === "TextFrame") { stats.text++; return; }
        if (item.typename === "PathItem") {
            if (item.guides || item.clipping) { stats.guides++; return; }
            out.push(item);
        } else if (item.typename === "CompoundPathItem") {
            for (k = 0; k < item.pathItems.length; k++)
                emCornerCollect(item.pathItems[k], out, stats);
        } else if (item.typename === "GroupItem") {
            for (k = 0; k < item.pageItems.length; k++)
                emCornerCollect(item.pageItems[k], out, stats);
        } else {
            stats.unsupported++;
        }
    } catch (e) { stats.unsupported++; }
}
function emCornerPointsOf(item) {
    var pts = [], i, pp = item.pathPoints;
    for (i = 0; i < pp.length; i++) {
        pts.push({ anchor: [pp[i].anchor[0], pp[i].anchor[1]],
                   left: [pp[i].leftDirection[0], pp[i].leftDirection[1]],
                   right: [pp[i].rightDirection[0], pp[i].rightDirection[1]] });
    }
    return pts;
}

/* ---- Pencil Sketch helpers (Phase 2) ----
   PiixGrid reference: convert the icon to a pencil sketch, colour
   changeable with a custom colour code, green colour-pencil look.
   Here: a COPY on a paper card below the original, original
   untouched. The sketch is built from the real paths, not a filter:
   - soft tone fill (7% pencil colour) so shapes read shaded, not
     just outlined;
   - diagonal hatch clipped GEOMETRICALLY inside each filled shape
     (scanline intersections, so counters stay empty with no
     clipping mask), angle/spacing jittered per stroke, ends inset
     irregularly, some strokes broken short, darker toward the
     bottom of each shape, plus a faint cross-hatch in the lower
     shadow zone;
   - 2-4 outline passes with smooth low-frequency hand jitter
     (deterministic seed, so re-runs match), split into pressure
     chunks of varying width/opacity, plus short overshoot strokes
     crossing sharp corners the way a hand does.
   Counters: a near-white filled path inside another shape (Tutor
   "o" counter) and odd-depth compound subpaths are holes: their
   outline is drawn, hatch/tone are knocked out. Gradient/pattern
   fills become flat pencil tone (counted, reported). Open or
   stroked-only paths get outline passes only, no hatch.
   Element cap 2500 paths (same as Grid Maker): the plan is built
   and counted BEFORE anything is created, so a refusal leaves the
   document untouched. Tutor wordmark (720 x 268.59 pt) at 100%:
   127 hatch + 30 cross-hatch + 180 outline + 8 tone/card = 345. */
function emPencilRng(seed) {
    var state = seed % 4294967296;
    return function () {
        state = (state * 1664525 + 1013904223) % 4294967296;
        return state / 4294967296;
    };
}
function emPencilFlatten(points, closed, tol) {
    var out = [], n = points.length, i;
    function sub(p0, p1, p2, p3, depth) {
        var dx = p3[0] - p0[0], dy = p3[1] - p0[1];
        var len = Math.sqrt(dx * dx + dy * dy), d1, d2;
        if (len < 0.000001) {
            d1 = Math.sqrt((p1[0] - p0[0]) * (p1[0] - p0[0]) +
                           (p1[1] - p0[1]) * (p1[1] - p0[1]));
            d2 = Math.sqrt((p2[0] - p0[0]) * (p2[0] - p0[0]) +
                           (p2[1] - p0[1]) * (p2[1] - p0[1]));
        } else {
            d1 = Math.abs((p1[0] - p0[0]) * dy - (p1[1] - p0[1]) * dx) / len;
            d2 = Math.abs((p2[0] - p0[0]) * dy - (p2[1] - p0[1]) * dx) / len;
        }
        if (depth > 10 || Math.max(d1, d2) <= tol) { out.push(p3); return; }
        function mid(a, b) { return [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2]; }
        var p01 = mid(p0, p1), p12 = mid(p1, p2), p23 = mid(p2, p3);
        var p012 = mid(p01, p12), p123 = mid(p12, p23);
        var p0123 = mid(p012, p123);
        sub(p0, p01, p012, p0123, depth + 1);
        sub(p0123, p123, p23, p3, depth + 1);
    }
    var segCount = closed ? n : n - 1;
    for (i = 0; i < segCount; i++) {
        var a = points[i], b = points[(i + 1) % n];
        if (i === 0) out.push([a.anchor[0], a.anchor[1]]);
        sub([a.anchor[0], a.anchor[1]], [a.right[0], a.right[1]],
            [b.left[0], b.left[1]], [b.anchor[0], b.anchor[1]], 0);
    }
    if (closed && out.length > 1) {
        var f = out[0], l = out[out.length - 1];
        if (Math.sqrt((f[0] - l[0]) * (f[0] - l[0]) +
                      (f[1] - l[1]) * (f[1] - l[1])) < 0.01) out.pop();
    }
    return out;
}
function emPencilArea(poly) {
    var sum = 0, i;
    for (i = 0; i < poly.length; i++) {
        var a = poly[i], b = poly[(i + 1) % poly.length];
        sum += a[0] * b[1] - b[0] * a[1];
    }
    return Math.abs(sum) / 2;
}
function emPencilCentroid(poly) {
    var x = 0, y = 0, i;
    for (i = 0; i < poly.length; i++) { x += poly[i][0]; y += poly[i][1]; }
    return [x / poly.length, y / poly.length];
}
function emPencilPointIn(p, poly) {
    var inside = false, i;
    for (i = 0; i < poly.length; i++) {
        var a = poly[i], b = poly[(i + 1) % poly.length];
        if ((a[1] > p[1]) !== (b[1] > p[1])) {
            if (p[0] < a[0] + (p[1] - a[1]) * (b[0] - a[0]) / (b[1] - a[1]))
                inside = !inside;
        }
    }
    return inside;
}
/* Pure sketch plan. shapes: [{poly, closed, filled, stroked,
   strokeWidth, knockout, compound}] already flattened.
   Returns {strokes:[{pts,width,opacity,kind}], counts, counters,
   inkShapes} where kind is tone / tonehole / hatch / cross /
   outline. Tone strokes are filled polygons, the rest stroked. */
function emPencilPlan(shapes, bounds, intensity) {
    var rng = emPencilRng(20261217);
    function uni(a, b) { return a + rng() * (b - a); }
    var H = bounds.height;
    var s = Math.max(0.35, Math.min(2, H / 270));
    var strokes = [], i, j, k;
    /* Classify holes: near-white counters and odd-depth compound
       subpaths inside a larger filled shape. */
    var isHole = [], holeOf = [], counters = 0;
    for (i = 0; i < shapes.length; i++) { isHole.push(false); holeOf.push(-1); }
    for (i = 0; i < shapes.length; i++) {
        var sh = shapes[i];
        if (!sh.closed || !sh.filled || (!sh.knockout && !sh.compound))
            continue;
        var c = emPencilCentroid(sh.poly), depth = 0, best = -1,
            bestArea = Infinity;
        for (j = 0; j < shapes.length; j++) {
            if (j === i || !shapes[j].closed || !shapes[j].filled) continue;
            var aj = emPencilArea(shapes[j].poly);
            if (aj > emPencilArea(sh.poly) &&
                emPencilPointIn(c, shapes[j].poly)) {
                depth++;
                if (aj < bestArea) { bestArea = aj; best = j; }
            }
        }
        if (depth > 0 && (sh.knockout || depth % 2 === 1)) {
            isHole[i] = true; holeOf[i] = best; counters++;
        }
    }
    function holesFor(idx) {
        var out = [];
        for (var m = 0; m < shapes.length; m++)
            if (isHole[m] && holeOf[m] === idx) out.push(shapes[m].poly);
        return out;
    }
    var inkShapes = 0;
    for (i = 0; i < shapes.length; i++) {
        if (shapes[i].closed && shapes[i].filled && !isHole[i]) {
            inkShapes++;
            strokes.push({ pts: shapes[i].poly, width: 0,
                           opacity: Math.min(14, 7 * intensity),
                           kind: "tone" });
            var hs = holesFor(i);
            for (j = 0; j < hs.length; j++)
                strokes.push({ pts: hs[j], width: 0, opacity: 100,
                               kind: "tonehole" });
        }
    }
    /* Hatch + cross-hatch, clipped by scanline intersection. */
    function hatchLayer(angleDeg, spacing, cross) {
        var ang = angleDeg * Math.PI / 180;
        var d = [Math.cos(ang), Math.sin(ang)], nrm = [-d[1], d[0]];
        for (var idx = 0; idx < shapes.length; idx++) {
            var shape = shapes[idx];
            if (!shape.closed || !shape.filled || isHole[idx]) continue;
            var rings = [shape.poly].concat(holesFor(idx));
            var cMin = Infinity, cMax = -Infinity, yMin = Infinity,
                yMax = -Infinity, r, m;
            for (r = 0; r < rings.length; r++)
                for (m = 0; m < rings[r].length; m++) {
                    var cv = rings[r][m][0] * nrm[0] + rings[r][m][1] * nrm[1];
                    if (cv < cMin) cMin = cv;
                    if (cv > cMax) cMax = cv;
                }
            for (m = 0; m < shape.poly.length; m++) {
                if (shape.poly[m][1] < yMin) yMin = shape.poly[m][1];
                if (shape.poly[m][1] > yMax) yMax = shape.poly[m][1];
            }
            var c = Math.floor(cMin / spacing) * spacing;
            var guard = 0;
            while (c <= cMax && guard < 4000) {
                guard++;
                var ts = [];
                for (r = 0; r < rings.length; r++) {
                    var ring = rings[r];
                    for (m = 0; m < ring.length; m++) {
                        var a = ring[m], b = ring[(m + 1) % ring.length];
                        var ca = a[0] * nrm[0] + a[1] * nrm[1] - c;
                        var cb = b[0] * nrm[0] + b[1] * nrm[1] - c;
                        if ((ca < 0) !== (cb < 0)) {
                            var f = ca / (ca - cb);
                            var x = a[0] + f * (b[0] - a[0]);
                            var y = a[1] + f * (b[1] - a[1]);
                            ts.push(x * d[0] + y * d[1]);
                        }
                    }
                }
                ts.sort(function (p, q) { return p - q; });
                var dd = [];
                for (m = 0; m < ts.length; m++)
                    if (!dd.length || ts[m] - dd[dd.length - 1] > 0.05)
                        dd.push(ts[m]);
                for (m = 0; m + 1 < dd.length; m += 2) {
                    var t0 = dd[m], t1 = dd[m + 1];
                    if (t1 - t0 < (cross ? 10 : 7)) continue;
                    var mx = nrm[0] * c + d[0] * (t0 + t1) / 2;
                    var my = nrm[1] * c + d[1] * (t0 + t1) / 2;
                    var depthFrac = (yMax - my) / Math.max(1, yMax - yMin);
                    if (cross && depthFrac < 0.62) continue;
                    var inset0 = uni(1, 6.5) * s, inset1 = uni(1, 6.5) * s;
                    if (cross) { inset0 = uni(2, 8) * s; inset1 = uni(2, 8) * s; }
                    else {
                        if (rng() < 0.18) inset0 = uni(0, 1.2) * s;
                        if (rng() < 0.18) inset1 = uni(0, 1.2) * s;
                        if (rng() < 0.10) inset1 += uni(0.1, 0.32) * (t1 - t0);
                        if (rng() < 0.10) inset0 += uni(0.1, 0.25) * (t1 - t0);
                    }
                    var a0 = t0 + inset0, a1 = t1 - inset1;
                    if (a1 - a0 < (cross ? 6 : 5)) continue;
                    var nseg = Math.max(2, Math.floor((a1 - a0) / 26));
                    var pts = [], ph = uni(0, 6.283),
                        amp = uni(0.3, 0.9) * s;
                    for (var q = 0; q <= nseg; q++) {
                        var t = a0 + (a1 - a0) * q / nseg;
                        var off = amp * Math.sin(ph + q * 1.7) *
                                  (0.3 + 0.7 * Math.sin(Math.PI * q / nseg));
                        if (cross)
                            off = 0.6 * s * Math.sin(ph + q * 1.9) *
                                  Math.sin(Math.PI * q / nseg);
                        pts.push([nrm[0] * c + d[0] * t + nrm[0] * off,
                                  nrm[1] * c + d[1] * t + nrm[1] * off]);
                    }
                    if (cross) {
                        strokes.push({ pts: pts, width: 0.8 * s,
                            opacity: 20 * intensity * uni(0.7, 1.2),
                            kind: "cross" });
                    } else {
                        var shade = 0.55 + 0.45 * depthFrac;
                        var da = uni(-2.6, 2.6) * Math.PI / 180;
                        var cxp = 0, cyp = 0;
                        for (q = 0; q < pts.length; q++) {
                            cxp += pts[q][0]; cyp += pts[q][1];
                        }
                        cxp /= pts.length; cyp /= pts.length;
                        var rot = [];
                        for (q = 0; q < pts.length; q++)
                            rot.push([
                                cxp + (pts[q][0] - cxp) * Math.cos(da) -
                                      (pts[q][1] - cyp) * Math.sin(da),
                                cyp + (pts[q][0] - cxp) * Math.sin(da) +
                                      (pts[q][1] - cyp) * Math.cos(da)]);
                        strokes.push({ pts: rot,
                            width: (0.95 + 0.6 * shade) * s * uni(0.7, 1.3),
                            opacity: Math.min(82, (34 + 38 * shade) *
                                              intensity * uni(0.62, 1.25)),
                            kind: "hatch" });
                    }
                }
                c += cross ? spacing : spacing * uni(0.8, 1.22);
            }
        }
    }
    var spacing = Math.max(4.5, Math.min(15, H * 0.037)) /
                  (0.75 + 0.25 * intensity);
    hatchLayer(-33, spacing, false);
    hatchLayer(38, spacing * 1.5, true);
    /* Outline passes with hand jitter + pressure chunks. */
    function resample(poly, closed, step) {
        var out = [poly[0]], acc = 0, n = poly.length;
        var segCount = closed ? n : n - 1;
        for (var m = 0; m < segCount; m++) {
            var a = poly[m], b = poly[(m + 1) % n];
            var L = Math.sqrt((b[0] - a[0]) * (b[0] - a[0]) +
                              (b[1] - a[1]) * (b[1] - a[1]));
            if (L < 0.000001) continue;
            var t = step - acc;
            while (t < L) {
                out.push([a[0] + (b[0] - a[0]) * t / L,
                          a[1] + (b[1] - a[1]) * t / L]);
                t += step;
            }
            acc = (acc + L) % step;
            if (closed || m + 2 < n) {
                var c2 = poly[(m + 2) % n];
                var v1 = [b[0] - a[0], b[1] - a[1]];
                var v2 = [c2[0] - b[0], c2[1] - b[1]];
                var l1 = Math.sqrt(v1[0] * v1[0] + v1[1] * v1[1]);
                var l2 = Math.sqrt(v2[0] * v2[0] + v2[1] * v2[1]);
                if (l1 > 0 && l2 > 0 &&
                    (v1[0] * v2[0] + v1[1] * v2[1]) / (l1 * l2) < 0.82) {
                    var last = out[out.length - 1];
                    if (Math.sqrt((last[0] - b[0]) * (last[0] - b[0]) +
                                  (last[1] - b[1]) * (last[1] - b[1])) > 2)
                        out.push(b);
                    acc = 0;
                }
            }
        }
        if (!closed) out.push(poly[n - 1]);
        return out;
    }
    var passes = [[2.35, 90, 1.55], [1.3, 50, 2.3], [0.8, 32, 3.0]];
    if (intensity < 0.8) passes = passes.slice(0, 2);
    if (intensity > 1.4) passes.push([1.7, 55, 0.8]);
    for (var pi = 0; pi < passes.length; pi++) {
        for (i = 0; i < shapes.length; i++) {
            var shp = shapes[i];
            if (shp.poly.length < 2) continue;
            var rs = resample(shp.poly, shp.closed, 9 * s);
            var n = rs.length;
            if (n < 2) continue;
            var ctrl = [], m2;
            for (m2 = 0; m2 < Math.floor(n / 6) + 3; m2++)
                ctrl.push(uni(-1, 1));
            var jit = [];
            for (m2 = 0; m2 < n; m2++) {
                var pa = rs[(m2 - 1 + n) % n], pb = rs[(m2 + 1) % n];
                if (!shp.closed) {
                    pa = rs[Math.max(0, m2 - 1)];
                    pb = rs[Math.min(n - 1, m2 + 1)];
                }
                var tx = pb[0] - pa[0], ty = pb[1] - pa[1];
                var tl = Math.sqrt(tx * tx + ty * ty) || 1;
                var f2 = m2 / 6, i0 = Math.floor(f2), fr = f2 - i0;
                var sm = 0.5 - 0.5 * Math.cos(Math.PI * fr);
                var v = ctrl[i0] * (1 - sm) +
                        ctrl[Math.min(i0 + 1, ctrl.length - 1)] * sm;
                var off2 = v * passes[pi][2] * s + uni(-0.34, 0.34) * s;
                jit.push([rs[m2][0] + (-ty / tl) * off2,
                          rs[m2][1] + (tx / tl) * off2]);
            }
            var baseW = passes[pi][0] * s;
            if (!shp.filled && shp.stroked && pi === 0)
                baseW = Math.max(baseW, shp.strokeWidth || 0);
            var chunks = [], cur = [jit[0]], acc2 = 0;
            var steps = shp.closed ? n : n - 1;
            for (m2 = 1; m2 <= steps; m2++) {
                var qa = jit[m2 - 1], qb = jit[m2 % n];
                acc2 += Math.sqrt((qb[0] - qa[0]) * (qb[0] - qa[0]) +
                                  (qb[1] - qa[1]) * (qb[1] - qa[1]));
                cur.push(qb);
                if (acc2 > 75 * s && m2 < steps) {
                    chunks.push(cur);
                    cur = [jit[Math.max(0, m2 - 1)], qb];
                    acc2 = 0;
                }
            }
            if (cur.length > 1) chunks.push(cur);
            for (m2 = 0; m2 < chunks.length; m2++) {
                if (chunks[m2].length < 2) continue;
                strokes.push({ pts: chunks[m2],
                    width: baseW * uni(0.82, 1.18),
                    opacity: Math.min(95, passes[pi][1] *
                        (0.7 + 0.3 * intensity) * uni(0.8, 1.1)),
                    kind: "outline" });
            }
        }
    }
    /* Corner overshoots: short strokes crossing sharp corners. */
    for (i = 0; i < shapes.length; i++) {
        if (!shapes[i].closed) continue;
        var poly = shapes[i].poly, nn = poly.length;
        for (j = 0; j < nn; j++) {
            var a3 = poly[(j - 1 + nn) % nn], b3 = poly[j],
                c3 = poly[(j + 1) % nn];
            var w1 = [b3[0] - a3[0], b3[1] - a3[1]];
            var w2 = [c3[0] - b3[0], c3[1] - b3[1]];
            var lw1 = Math.sqrt(w1[0] * w1[0] + w1[1] * w1[1]);
            var lw2 = Math.sqrt(w2[0] * w2[0] + w2[1] * w2[1]);
            if (lw1 < 14 || lw2 < 14) continue;
            if ((w1[0] * w2[0] + w1[1] * w2[1]) / (lw1 * lw2) > 0.26)
                continue;
            if (rng() < 0.25) continue;
            var dirs = [[w1, lw1], [w2, lw2]];
            for (k = 0; k < 2; k++) {
                var u = [dirs[k][0][0] / dirs[k][1],
                         dirs[k][0][1] / dirs[k][1]];
                var back = uni(8, 14) * s, over = uni(2, 4.5) * s;
                var p0 = [b3[0] - u[0] * back + uni(-0.8, 0.8) * s,
                          b3[1] - u[1] * back + uni(-0.8, 0.8) * s];
                var p1 = [b3[0] + u[0] * over, b3[1] + u[1] * over];
                var midp = [(p0[0] + p1[0]) / 2 + uni(-0.7, 0.7) * s,
                            (p0[1] + p1[1]) / 2 + uni(-0.7, 0.7) * s];
                strokes.push({ pts: [p0, midp, p1],
                    width: 1.6 * s * uni(0.8, 1.15),
                    opacity: 38 * uni(0.75, 1.1), kind: "outline" });
            }
        }
    }
    var counts = { tone: 0, tonehole: 0, hatch: 0, cross: 0, outline: 0 };
    for (i = 0; i < strokes.length; i++) counts[strokes[i].kind]++;
    return { strokes: strokes, counts: counts, counters: counters,
             inkShapes: inkShapes, scale: s, spacing: spacing };
}
/* Collect PathItems for Pencil Sketch (groups/compound recursed). */
function emPencilCollect(item, out, stats, compound) {
    var k;
    try {
        if (item.locked) stats.locked++;
        if (item.hidden) stats.hidden++;
        if (item.typename === "TextFrame") { stats.text++; return; }
        if (item.typename === "PathItem") {
            if (item.guides) { stats.guides++; return; }
            if (item.clipping) { stats.clipping++; return; }
            out.push({ item: item, compound: !!compound });
        } else if (item.typename === "CompoundPathItem") {
            for (k = 0; k < item.pathItems.length; k++)
                emPencilCollect(item.pathItems[k], out, stats, true);
        } else if (item.typename === "GroupItem") {
            for (k = 0; k < item.pageItems.length; k++)
                emPencilCollect(item.pageItems[k], out, stats, compound);
        } else {
            stats.unsupported++;
        }
    } catch (e) { stats.unsupported++; }
}

/* ---- Font Sync + Match helpers (Phase 2) ----
   PiixGrid reference: icon + text selected, Sync auto-chooses the
   font style/weight that matches the icon; Match tab lists only
   matching styles, All fonts lists everything, Favourite saves
   preferred fonts, Apply / Reset, Weight +/- keeps the family.
   Honest limit: this measures WEIGHT and coarse style hints only.
   It cannot identify or match a typeface design, and font-name
   tokens (Bold, Rounded, a geometric family name) are the only
   style evidence on the font side. The icon stem is measured from
   real paths: horizontal + vertical scanlines through the ink
   (compound counters knocked out by parity, near-white knockout
   paths subtracted), run lengths pooled, stem = median of runs
   near the smoothed mode. Tutor wordmark: stem 40.5 pt.
   Reference height: icon height normally; a wide selection
   (aspect > 1.8, 3+ shapes) is wordmark-like, so the median shape
   height stands in for letter height (Tutor: 160 pt, not the
   268.6 pt ascender-to-baseline height, which would read a chunky
   wordmark as Medium). Ratio stem/refH is read against a real
   calibration measured from Noto Sans H stems / cap height:
   Thin .036, ExtraLight .055, Light .081, Regular .126,
   Medium .151, SemiBold .179, Bold .211, ExtraBold .239,
   Black .272. Target weight interpolates between those points. */
function emFontWeightOf(family, style, name) {
    var s = (" " + (family || "") + " " + (style || "") + " " +
             (name || "") + " ").toLowerCase()
            .replace(/[-_]/g, " ");
    var w = 400, assumed = true;
    if (/extra ?bold|ultra ?bold/.test(s)) { w = 800; assumed = false; }
    else if (/semi ?bold|demi ?bold|demibold/.test(s)) { w = 600; assumed = false; }
    else if (/extra ?light|ultra ?light/.test(s)) { w = 200; assumed = false; }
    else if (/black|heavy/.test(s)) { w = 900; assumed = false; }
    else if (/thin|hairline/.test(s)) { w = 100; assumed = false; }
    else if (/light/.test(s)) { w = 300; assumed = false; }
    else if (/medium/.test(s)) { w = 500; assumed = false; }
    else if (/bold/.test(s)) { w = 700; assumed = false; }
    else if (/regular|book|normal|roman/.test(s)) { w = 400; assumed = false; }
    var fam = String(family || "").toLowerCase();
    var geoNames = ["futura", "poppins", "montserrat", "century gothic",
                    "comfortaa", "quicksand", "josefin", "nunito",
                    "raleway", "geometric", "geo "];
    var geo = false, i;
    for (i = 0; i < geoNames.length; i++)
        if (fam.indexOf(geoNames[i]) >= 0) geo = true;
    return { weight: w, assumed: assumed,
             italic: /italic|oblique/.test(s),
             condensed: /condensed|narrow|compressed/.test(s),
             roundedName: /round|rounded|soft/.test(s),
             sharpName: /sharp|angular|stencil/.test(s),
             geoName: geo };
}
function emFontWeightLabel(w) {
    var names = [[100, "Thin"], [200, "ExtraLight"], [300, "Light"],
                 [400, "Regular"], [500, "Medium"], [600, "SemiBold"],
                 [700, "Bold"], [800, "ExtraBold"], [900, "Black"]];
    var best = names[0], i;
    for (i = 0; i < names.length; i++)
        if (Math.abs(names[i][0] - w) < Math.abs(best[0] - w)) best = names[i];
    return best[1];
}
function emFontTargetWeight(ratio) {
    var pts = [[0.036, 100], [0.055, 200], [0.081, 300], [0.126, 400],
               [0.151, 500], [0.179, 600], [0.211, 700], [0.239, 800],
               [0.272, 900]];
    if (ratio <= pts[0][0]) return 100;
    var i;
    for (i = 1; i < pts.length; i++) {
        if (ratio <= pts[i][0]) {
            var t = (ratio - pts[i - 1][0]) / (pts[i][0] - pts[i - 1][0]);
            return Math.round(pts[i - 1][1] + t * (pts[i][1] - pts[i - 1][1]));
        }
    }
    return 900;
}
/* Style stats from anchor points: curved vs straight segments and
   sharp corners (big turn, handles tucked in). Coarse hints only. */
function emFontStyleStats(pointsList) {
    var segs = 0, curved = 0, sharp = 0, anchors = 0, i, j;
    for (i = 0; i < pointsList.length; i++) {
        var pts = pointsList[i], n = pts.length;
        if (n < 2) continue;
        for (j = 0; j < n; j++) {
            var a = pts[j], b = pts[(j + 1) % n];
            anchors++; segs++;
            var vx = b.anchor[0] - a.anchor[0],
                vy = b.anchor[1] - a.anchor[1];
            var chord = Math.sqrt(vx * vx + vy * vy);
            var dev = 0, hs = [a.right, b.left], k;
            for (k = 0; k < 2; k++) {
                if (chord > 0) {
                    var d = Math.abs((hs[k][0] - a.anchor[0]) * vy -
                                     (hs[k][1] - a.anchor[1]) * vx) / chord;
                    if (d > dev) dev = d;
                }
            }
            if (dev > 0.5 && dev > 0.02 * chord) curved++;
            var prev = pts[(j + n - 1) % n].anchor, nxt = b.anchor;
            var v1x = a.anchor[0] - prev[0], v1y = a.anchor[1] - prev[1];
            var v2x = nxt[0] - a.anchor[0], v2y = nxt[1] - a.anchor[1];
            var l1 = Math.sqrt(v1x * v1x + v1y * v1y),
                l2 = Math.sqrt(v2x * v2x + v2y * v2y);
            var hl = emCornerDist(a.anchor, a.left),
                hr = emCornerDist(a.anchor, a.right);
            if (l1 > 3 && l2 > 3 && hl < 2 && hr < 2) {
                var cos = (v1x * v2x + v1y * v2y) / (l1 * l2);
                if (cos < -1) cos = -1;
                if (cos > 1) cos = 1;
                if (Math.acos(cos) * 180 / Math.PI > 50) sharp++;
            }
        }
    }
    var curveRatio = segs ? curved / segs : 0;
    var sharpRatio = anchors ? sharp / anchors : 0;
    return { segments: segs, curved: curved, sharp: sharp,
             anchors: anchors, curveRatio: curveRatio,
             sharpRatio: sharpRatio,
             rounded: curveRatio >= 0.18 && sharpRatio <= 0.25,
             geometric: segs > 0 && (1 - curveRatio) >= 0.55,
             sharpHint: curveRatio < 0.08 && sharp >= 3 };
}
function emFontMedian(values) {
    if (!values.length) return 0;
    var v = values.slice().sort(function (a, b) { return a - b; });
    var m = Math.floor(v.length / 2);
    return v.length % 2 ? v[m] : (v[m - 1] + v[m]) / 2;
}
function emFontCrossings(poly, y) {
    var xs = [], i;
    for (i = 0; i < poly.length; i++) {
        var a = poly[i], b = poly[(i + 1) % poly.length];
        if ((a[1] <= y && y < b[1]) || (b[1] <= y && y < a[1]))
            xs.push(a[0] + (y - a[1]) * (b[0] - a[0]) / (b[1] - a[1]));
    }
    return xs;
}
function emFontUnion(iv) {
    iv = iv.slice().sort(function (a, b) { return a[0] - b[0]; });
    var out = [], i;
    for (i = 0; i < iv.length; i++) {
        if (out.length && iv[i][0] <= out[out.length - 1][1]) {
            if (iv[i][1] > out[out.length - 1][1])
                out[out.length - 1][1] = iv[i][1];
        } else out.push([iv[i][0], iv[i][1]]);
    }
    return out;
}
/* Ink intervals on one scanline: parity inside each compound group
   (counters stay empty), union across shapes, knockouts subtracted.
   swap=true scans a vertical line (polys pre-transposed). */
function emFontScanIntervals(shapes, y) {
    var groups = {}, order = [], holes = [], i, j;
    for (i = 0; i < shapes.length; i++) {
        var sh = shapes[i];
        if (sh.knockout) {
            var hx = emFontCrossings(sh.poly, y).sort(
                function (a, b) { return a - b; });
            for (j = 0; j + 1 < hx.length; j += 2) holes.push([hx[j], hx[j + 1]]);
        } else {
            var key = "g" + sh.group;
            if (!groups[key]) { groups[key] = []; order.push(key); }
            var xs = emFontCrossings(sh.poly, y);
            for (j = 0; j < xs.length; j++) groups[key].push(xs[j]);
        }
    }
    var iv = [];
    for (i = 0; i < order.length; i++) {
        var gx = groups[order[i]].sort(function (a, b) { return a - b; });
        for (j = 0; j + 1 < gx.length; j += 2) iv.push([gx[j], gx[j + 1]]);
    }
    iv = emFontUnion(iv);
    holes = emFontUnion(holes);
    for (i = 0; i < holes.length; i++) {
        var out = [];
        for (j = 0; j < iv.length; j++) {
            var a = iv[j][0], b = iv[j][1];
            if (holes[i][1] <= a || holes[i][0] >= b) out.push(iv[j]);
            else {
                if (holes[i][0] > a) out.push([a, holes[i][0]]);
                if (holes[i][1] < b) out.push([holes[i][1], b]);
            }
        }
        iv = out;
    }
    return iv;
}
function emFontStemFromRuns(runs, boundsH) {
    var lo = 0.015 * boundsH, hi = 0.5 * boundsH, filt = [], i;
    for (i = 0; i < runs.length; i++)
        if (runs[i] >= lo && runs[i] <= hi) filt.push(runs[i]);
    if (filt.length < 12) return null;
    var binW = Math.max(0.4, boundsH * 0.008);
    var bins = {}, maxBin = 0;
    for (i = 0; i < filt.length; i++) {
        var b = Math.floor(filt[i] / binW);
        bins[b] = (bins[b] || 0) + 1;
        if (b > maxBin) maxBin = b;
    }
    var bestBin = 0, bestScore = -1;
    for (i = 0; i <= maxBin; i++) {
        var score = (bins[i - 1] || 0) + 2 * (bins[i] || 0) +
                    (bins[i + 1] || 0);
        if (score > bestScore) { bestScore = score; bestBin = i; }
    }
    var mode = (bestBin + 0.5) * binW;
    var near = [], tol = Math.max(2, mode * 0.2);
    for (i = 0; i < filt.length; i++)
        if (Math.abs(filt[i] - mode) <= tol) near.push(filt[i]);
    if (!near.length) near = filt;
    return { stem: emFontMedian(near), mode: mode,
             filtered: filt.length, near: near.length,
             confidence: near.length / filt.length };
}
/* shapes: [{poly, knockout, group, height}] filled closed ink.
   strokeWidths: stroked-only paths (line icons). */
function emFontMeasure(shapes, bounds, strokeWidths, styleStats) {
    var notes = [], i, j;
    var aspect = bounds.height > 0 ? bounds.width / bounds.height : 0;
    var inkHeights = [];
    for (i = 0; i < shapes.length; i++)
        if (!shapes[i].knockout && shapes[i].height > 0)
            inkHeights.push(shapes[i].height);
    var refH = bounds.height, refKind = "icon height";
    if (aspect > 1.8 && inkHeights.length >= 3) {
        refH = emFontMedian(inkHeights);
        refKind = "median letter/shape height (wide selection)";
        notes.push("Wide selection: weight read against median " +
            "letter/shape height " + emFormat1(refH) + " pt, not the " +
            emFormat1(bounds.height) + " pt total height. Selecting " +
            "the icon alone gives the truest read.");
    }
    var stem = null, stemH = null, stemV = null, conf = 0,
        runCount = 0, nearCount = 0, samples = [];
    if (shapes.length) {
        var rows = 240, runsH = [], runsV = [], sampleRuns = [];
        for (i = 0; i < rows; i++) {
            var y = bounds.bottom + bounds.height * (i + 0.5) / rows;
            var iv = emFontScanIntervals(shapes, y);
            for (j = 0; j < iv.length; j++) {
                runsH.push(iv[j][1] - iv[j][0]);
                sampleRuns.push({ x1: iv[j][0], x2: iv[j][1], y: y,
                                  len: iv[j][1] - iv[j][0] });
            }
        }
        var transposed = [];
        for (i = 0; i < shapes.length; i++) {
            var tp = [];
            for (j = 0; j < shapes[i].poly.length; j++)
                tp.push([shapes[i].poly[j][1], shapes[i].poly[j][0]]);
            transposed.push({ poly: tp, knockout: shapes[i].knockout,
                              group: shapes[i].group,
                              height: shapes[i].height });
        }
        var cols = Math.round(240 * aspect);
        if (cols < 120) cols = 120;
        if (cols > 360) cols = 360;
        for (i = 0; i < cols; i++) {
            var x = bounds.left + bounds.width * (i + 0.5) / cols;
            var ivv = emFontScanIntervals(transposed, x);
            for (j = 0; j < ivv.length; j++)
                runsV.push(ivv[j][1] - ivv[j][0]);
        }
        var mh = emFontStemFromRuns(runsH, bounds.height);
        var mv = emFontStemFromRuns(runsV, bounds.height);
        var both = emFontStemFromRuns(runsH.concat(runsV), bounds.height);
        if (mh) stemH = mh.stem;
        if (mv) stemV = mv.stem;
        if (both) {
            stem = both.stem; conf = both.confidence;
            runCount = both.filtered; nearCount = both.near;
            var good = [];
            for (i = 0; i < sampleRuns.length; i++)
                if (Math.abs(sampleRuns[i].len - stem) <= stem * 0.06)
                    good.push(sampleRuns[i]);
            var stride = Math.max(1, Math.floor(good.length / 12));
            for (i = 0; i < good.length && samples.length < 12;
                 i += stride)
                samples.push(good[i]);
        }
        if (strokeWidths && strokeWidths.length)
            notes.push(strokeWidths.length + " stroked-only path(s) " +
                "ignored in the stem measure (filled shapes were used).");
    }
    if (stem === null && strokeWidths && strokeWidths.length) {
        stem = emFontMedian(strokeWidths);
        conf = 1; runCount = strokeWidths.length; nearCount = runCount;
        notes.push("Line icon: stem = median stroke width " +
            emFormat1(stem) + " pt of " + strokeWidths.length +
            " stroked path(s).");
    }
    if (stem === null || stem <= 0 || refH <= 0) return null;
    var ratio = stem / refH;
    var target = emFontTargetWeight(ratio);
    if (conf < 0.15)
        notes.push("Low confidence: only " + Math.round(conf * 100) +
            "% of scanline runs agree on one stem width, so the icon " +
            "may have mixed stroke weights. Treat the target as rough.");
    return { stem: stem, stemH: stemH, stemV: stemV, refH: refH,
             refKind: refKind, ratio: ratio, targetWeight: target,
             weightLabel: emFontWeightLabel(target),
             confidence: conf, runCount: runCount, nearCount: nearCount,
             aspect: aspect, samples: samples, notes: notes,
             hints: styleStats || null };
}
/* Rank installed fonts for a target weight + style hints. Score is
   explainable: weight distance, italic/condensed penalties, name
   hint bonuses. Lower is better. */
function emFontRank(fonts, targetWeight, hints) {
    var out = [], i;
    for (i = 0; i < fonts.length; i++) {
        var f = fonts[i];
        var info = emFontWeightOf(f.family, f.style, f.name);
        var score = Math.abs(info.weight - targetWeight);
        var why = [];
        if (info.italic) { score += 70; why.push("italic"); }
        if (info.condensed) { score += 35; why.push("condensed"); }
        if (hints && hints.rounded && info.roundedName) {
            score -= 45; why.push("rounded name");
        }
        if (hints && hints.geometric && info.geoName) {
            score -= 30; why.push("geometric family");
        }
        if (hints && hints.sharpHint && info.sharpName) {
            score -= 20; why.push("sharp name");
        }
        if (info.assumed) why.push("weight assumed Regular");
        out.push({ name: f.name, family: f.family, style: f.style,
                   weight: info.weight,
                   weightLabel: emFontWeightLabel(info.weight),
                   italic: info.italic, score: score,
                   why: why.join(", ") });
    }
    out.sort(function (a, b) {
        if (a.score !== b.score) return a.score - b.score;
        if (a.family !== b.family) return a.family < b.family ? -1 : 1;
        return a.weight - b.weight;
    });
    return out;
}
/* Styles of one family, one per weight (non-italic preferred),
   sorted light to black. */
function emFontFamilyStyles(fonts, family, wantItalic) {
    var byWeight = {}, i;
    for (i = 0; i < fonts.length; i++) {
        if (fonts[i].family !== family) continue;
        var info = emFontWeightOf(fonts[i].family, fonts[i].style,
                                  fonts[i].name);
        if (info.condensed) continue;
        var key = "w" + info.weight;
        var entry = { name: fonts[i].name, family: fonts[i].family,
                      style: fonts[i].style, weight: info.weight,
                      italic: info.italic };
        if (!byWeight[key]) byWeight[key] = entry;
        else if (byWeight[key].italic !== !!wantItalic &&
                 entry.italic === !!wantItalic) byWeight[key] = entry;
    }
    var out = [], k;
    for (k in byWeight) if (byWeight.hasOwnProperty(k)) out.push(byWeight[k]);
    out.sort(function (a, b) { return a.weight - b.weight; });
    return out;
}
function emFontNearestStyle(styles, targetWeight) {
    var best = null, i;
    for (i = 0; i < styles.length; i++)
        if (!best || Math.abs(styles[i].weight - targetWeight) <
                     Math.abs(best.weight - targetWeight)) best = styles[i];
    return best;
}
function emFontStepStyle(styles, currentWeight, dir) {
    var i, cand = null;
    for (i = 0; i < styles.length; i++) {
        if (dir > 0 && styles[i].weight > currentWeight &&
            (!cand || styles[i].weight < cand.weight)) cand = styles[i];
        if (dir < 0 && styles[i].weight < currentWeight &&
            (!cand || styles[i].weight > cand.weight)) cand = styles[i];
    }
    return cand;
}
var emFontOriginals = {};
function emFontCollect(item, out, stats, groupId) {
    var k;
    try {
        if (item.locked) stats.locked++;
        if (item.hidden) stats.hidden++;
        if (item.typename === "TextFrame") {
            stats.textFrames.push(item);
            return;
        }
        if (item.typename === "PathItem") {
            if (item.guides) { stats.guides++; return; }
            if (item.clipping) { stats.clipping++; return; }
            out.push({ item: item, group: groupId });
        } else if (item.typename === "CompoundPathItem") {
            stats.nextGroup++;
            var gid = stats.nextGroup;
            for (k = 0; k < item.pathItems.length; k++)
                emFontCollect(item.pathItems[k], out, stats, gid);
        } else if (item.typename === "GroupItem") {
            for (k = 0; k < item.pageItems.length; k++)
                emFontCollect(item.pageItems[k], out, stats, groupId);
        } else {
            stats.unsupported++;
        }
    } catch (e) { stats.unsupported++; }
}

/* ---- Bento Grid helpers (Phase 2, final feature) ----
   Brand presentation board built from ACTUAL copies of the selected
   logo (PiixGrid reference: AI bento grids distort the logo, this
   keeps the real paths). Four presets are four different
   COMPOSITIONS, not colour swaps:
     agency   asymmetric editorial: oversized header, hero primary
              left, inverted + monogram column right, palette bars
              wide, pattern strip bottom-right. Sharp corners.
     behance  case-study cover: full-width primary hero, three-up
              row, palette + typography, construction row, pattern
              footer band. Slightly rounded blocks.
     swiss    strict hairline grid, numbered labels, primary spans
              2x2, content left-aligned, fills only where the block
              itself is the colour (inverted / monogram / palette).
     minimal  no boxes at all: huge negative space, primary alone,
              small satellites, palette as dots, faint pattern.
   Landscape (16:9) gets its own table per preset; square reuses the
   portrait composition. Every preset carries the same eleven
   blocks: header, primary, inverted, monogram, app icon,
   clearspace, typography, palette, construction, scale, pattern.
   Coordinates are board pt, origin top-left, y down; the host
   converts to Illustrator coords when drawing. Pure plan function
   so the simulation preview renders the exact host geometry. */
function emBentoMix(hexA, hexB, t) {
    var a = emHexRgb(hexA), b = emHexRgb(hexB), out = "#", i, v;
    if (!a) a = [17, 17, 17];
    if (!b) b = [245, 243, 236];
    for (i = 0; i < 3; i++) {
        v = Math.round(a[i] + (b[i] - a[i]) * t);
        out += (v < 16 ? "0" : "") + v.toString(16).toUpperCase();
    }
    return out;
}
function emBentoOnColour(bgHex) {
    return emContrastRatio(bgHex, "#FFFFFF") >=
           emContrastRatio(bgHex, "#111111") ? "#FFFFFF" : "#111111";
}
function emBentoTables(preset, landscape) {
    /* [kind, x, y, w, h] as fractions of the content area. */
    if (preset === "agency") {
        if (landscape) return [
            ["header", 0, 0, 0.50, 0.20], ["monogram", 0.50, 0, 0.25, 0.20],
            ["pattern", 0.75, 0, 0.25, 0.20],
            ["primary", 0, 0.20, 0.50, 0.50], ["inverted", 0.50, 0.20, 0.25, 0.50],
            ["appicon", 0.75, 0.20, 0.25, 0.25], ["clearspace", 0.75, 0.45, 0.25, 0.25],
            ["typography", 0, 0.70, 0.34, 0.30], ["palette", 0.34, 0.70, 0.33, 0.30],
            ["construction", 0.67, 0.70, 0.165, 0.30], ["scale", 0.835, 0.70, 0.165, 0.30]];
        return [
            ["header", 0, 0, 0.58, 0.15], ["monogram", 0.58, 0, 0.42, 0.15],
            ["primary", 0, 0.15, 0.58, 0.33], ["inverted", 0.58, 0.15, 0.42, 0.33],
            ["construction", 0, 0.48, 0.42, 0.19], ["clearspace", 0.42, 0.48, 0.30, 0.19],
            ["appicon", 0.72, 0.48, 0.28, 0.19],
            ["typography", 0, 0.67, 0.38, 0.17], ["palette", 0.38, 0.67, 0.62, 0.17],
            ["scale", 0, 0.84, 0.70, 0.16], ["pattern", 0.70, 0.84, 0.30, 0.16]];
    }
    if (preset === "behance") {
        if (landscape) return [
            ["header", 0, 0, 1, 0.12],
            ["primary", 0, 0.12, 0.55, 0.52], ["inverted", 0.55, 0.12, 0.225, 0.26],
            ["monogram", 0.775, 0.12, 0.225, 0.26], ["appicon", 0.55, 0.38, 0.225, 0.26],
            ["clearspace", 0.775, 0.38, 0.225, 0.26],
            ["typography", 0, 0.64, 0.28, 0.28], ["palette", 0.28, 0.64, 0.28, 0.28],
            ["construction", 0.56, 0.64, 0.22, 0.28], ["scale", 0.78, 0.64, 0.22, 0.28],
            ["pattern", 0, 0.92, 1, 0.08]];
        return [
            ["header", 0, 0, 1, 0.09], ["primary", 0, 0.09, 1, 0.29],
            ["inverted", 0, 0.38, 0.40, 0.19], ["appicon", 0.40, 0.38, 0.30, 0.19],
            ["monogram", 0.70, 0.38, 0.30, 0.19],
            ["palette", 0, 0.57, 0.55, 0.17], ["typography", 0.55, 0.57, 0.45, 0.17],
            ["construction", 0, 0.74, 0.34, 0.17], ["clearspace", 0.34, 0.74, 0.33, 0.17],
            ["scale", 0.67, 0.74, 0.33, 0.17], ["pattern", 0, 0.91, 1, 0.09]];
    }
    if (preset === "swiss") {
        if (landscape) return [
            ["header", 0, 0, 1, 0.16],
            ["primary", 0, 0.16, 0.50, 0.54], ["inverted", 0.50, 0.16, 0.25, 0.27],
            ["monogram", 0.75, 0.16, 0.25, 0.27], ["construction", 0.50, 0.43, 0.25, 0.27],
            ["clearspace", 0.75, 0.43, 0.25, 0.27],
            ["appicon", 0, 0.70, 0.20, 0.30], ["typography", 0.20, 0.70, 0.20, 0.30],
            ["palette", 0.40, 0.70, 0.20, 0.30], ["scale", 0.60, 0.70, 0.20, 0.30],
            ["pattern", 0.80, 0.70, 0.20, 0.30]];
        return [
            ["header", 0, 0, 1, 0.12],
            ["primary", 0, 0.12, 0.667, 0.42], ["inverted", 0.667, 0.12, 0.333, 0.21],
            ["monogram", 0.667, 0.33, 0.333, 0.21],
            ["construction", 0, 0.54, 0.333, 0.22], ["clearspace", 0.333, 0.54, 0.334, 0.22],
            ["appicon", 0.667, 0.54, 0.333, 0.22],
            ["typography", 0, 0.76, 0.333, 0.24], ["palette", 0.333, 0.76, 0.334, 0.24],
            ["scale", 0.667, 0.76, 0.333, 0.12], ["pattern", 0.667, 0.88, 0.333, 0.12]];
    }
    /* minimal */
    if (landscape) return [
        ["header", 0, 0, 1, 0.16],
        ["primary", 0, 0.16, 0.60, 0.54], ["inverted", 0.60, 0.16, 0.20, 0.27],
        ["monogram", 0.80, 0.16, 0.20, 0.27], ["appicon", 0.60, 0.43, 0.20, 0.27],
        ["clearspace", 0.80, 0.43, 0.20, 0.27],
        ["typography", 0, 0.70, 0.30, 0.30], ["palette", 0.30, 0.70, 0.30, 0.30],
        ["construction", 0.60, 0.70, 0.14, 0.30], ["scale", 0.74, 0.70, 0.13, 0.30],
        ["pattern", 0.87, 0.70, 0.13, 0.30]];
    return [
        ["header", 0, 0, 1, 0.13], ["primary", 0, 0.13, 1, 0.36],
        ["inverted", 0, 0.49, 0.25, 0.20], ["monogram", 0.25, 0.49, 0.25, 0.20],
        ["appicon", 0.50, 0.49, 0.25, 0.20], ["clearspace", 0.75, 0.49, 0.25, 0.20],
        ["typography", 0, 0.69, 0.50, 0.17], ["palette", 0.50, 0.69, 0.50, 0.17],
        ["construction", 0, 0.86, 0.34, 0.14], ["scale", 0.34, 0.86, 0.33, 0.14],
        ["pattern", 0.67, 0.86, 0.33, 0.14]];
}
function emBentoPlan(preset, ratio, mode, primary, secondary, bg) {
    var sizes = { "4:5": [1080, 1350], "1:1": [1200, 1200],
                  "16:9": [1600, 900] };
    var size = sizes[ratio] || sizes["4:5"];
    var W = size[0], H = size[1], landscape = ratio === "16:9";
    var scale = W / 1080;
    var margin = (preset === "minimal" ? 58 : preset === "swiss" ? 42 :
                  preset === "behance" ? 46 : 44) * scale;
    var gap = (preset === "swiss" ? 0 : preset === "minimal" ? 22 :
               preset === "behance" ? 16 : 14) * scale;
    var radius = preset === "behance" ? 14 * scale : 0;
    if (!emHexRgb(bg)) bg = mode === "light" ? "#F4F2EC" : "#111111";
    if (!emHexRgb(primary)) primary = "#006A4E";
    if (!emHexRgb(secondary)) secondary = "#F42A41";
    var ink = emBentoOnColour(bg) === "#FFFFFF" ? "#F5F3EC" : "#141414";
    var dark = ink === "#F5F3EC";
    var colours = {
        bg: bg.toUpperCase(), ink: ink, dark: dark,
        surface: emBentoMix(bg, ink, dark ? 0.075 : 0.05),
        surface2: emBentoMix(bg, ink, dark ? 0.14 : 0.10),
        muted: emBentoMix(bg, ink, 0.52),
        hairline: emBentoMix(bg, ink, dark ? 0.20 : 0.16),
        accent: "#CCFD0E",
        primary: primary.toUpperCase(), secondary: secondary.toUpperCase(),
        onPrimary: emBentoOnColour(primary),
        onSecondary: emBentoOnColour(secondary)
    };
    var labels = { primary: "PRIMARY LOGO", inverted: "INVERTED",
        monogram: "MONOGRAM", appicon: "APP ICON",
        clearspace: "CLEARSPACE", typography: "TYPOGRAPHY",
        palette: "COLOUR PALETTE", construction: "CONSTRUCTION",
        scale: "SCALE / MINIMUM", pattern: "PATTERN" };
    var cw = W - margin * 2, ch = H - margin * 2;
    var table = emBentoTables(preset, landscape);
    var blocks = [], i, t, kind;
    for (i = 0; i < table.length; i++) {
        t = table[i]; kind = t[0];
        var b = { kind: kind, index: i,
            x: margin + t[1] * cw + gap / 2,
            y: margin + t[2] * ch + gap / 2,
            w: t[3] * cw - gap, h: t[4] * ch - gap,
            fill: colours.bg, stroke: "", logoColour: "",
            label: labels[kind] || "", labelInk: colours.muted,
            align: "centre", valign: "middle",
            padFrac: preset === "minimal" ? 0.16 :
                     (kind === "primary" || kind === "inverted") ? 0.075 :
                     kind === "monogram" ? 0.09 : 0.11 };
        if (preset === "agency") {
            if (kind === "primary" || kind === "typography" ||
                kind === "clearspace" || kind === "appicon")
                b.fill = colours.surface;
            if (kind === "monogram") { b.fill = "#111111"; b.logoColour = colours.primary; }
            if (kind === "inverted") { b.fill = colours.primary; b.logoColour = colours.onPrimary; }
            if (kind === "pattern") { b.fill = colours.secondary; b.logoColour = colours.onSecondary; }
            if (kind === "construction" || kind === "scale" ||
                kind === "palette")
                b.stroke = colours.hairline;
            if (kind === "primary") { b.align = "left"; b.valign = "bottom"; }
            if (kind === "header" || kind === "typography" ||
                kind === "palette" || kind === "scale") b.align = "left";
        } else if (preset === "behance") {
            b.fill = colours.surface;
            if (kind === "header") { b.fill = colours.bg; b.align = "left"; }
            if (kind === "inverted") { b.fill = colours.primary; b.logoColour = colours.onPrimary; }
            if (kind === "monogram") { b.fill = "#111111"; b.logoColour = "#FFFFFF"; }
            if (kind === "pattern") { b.fill = colours.primary; b.logoColour = colours.onPrimary; }
            if (kind === "typography" || kind === "palette") b.align = "left";
        } else if (preset === "swiss") {
            b.stroke = colours.hairline; b.align = "left";
            b.padFrac = 0.09;
            if (kind === "header") b.stroke = "";
            if (kind === "inverted") { b.fill = colours.primary; b.stroke = ""; b.logoColour = colours.onPrimary; }
            if (kind === "monogram") { b.fill = "#111111"; b.stroke = ""; b.logoColour = "#FFFFFF"; }
            if (kind === "pattern") b.logoColour = colours.primary;
            if (kind === "primary") b.valign = "bottom";
        } else { /* minimal: no boxes, colour only where it earns it */
            if (kind === "inverted") { b.fill = colours.primary; b.logoColour = colours.onPrimary; }
            if (kind === "monogram") b.logoColour = colours.primary;
            if (kind === "pattern") b.logoColour = colours.muted;
            if (kind === "typography" || kind === "palette" ||
                kind === "header") b.align = "left";
        }
        if (b.fill === colours.primary || b.fill === colours.secondary)
            b.labelInk = emBentoMix(b.fill, emBentoOnColour(b.fill), 0.72);
        else if (b.fill === "#111111")
            b.labelInk = "#8A8A8A";
        if (preset === "agency" || preset === "swiss")
            b.label = (i < 10 ? "0" : "") + i + " / " + b.label;
        if (kind === "header") b.label = "";
        if (kind === "pattern") {
            b.tileCols = Math.max(2, Math.min(8, Math.round(b.w / (86 * scale))));
            b.tileRows = Math.max(1, Math.min(5, Math.round(b.h / (86 * scale))));
            while (b.tileCols * b.tileRows > 36) {
                if (b.tileCols > b.tileRows) b.tileCols--; else b.tileRows--;
            }
            b.tiles = b.tileCols * b.tileRows;
        }
        blocks.push(b);
    }
    return { preset: preset, ratio: ratio, mode: mode,
             boardW: W, boardH: H, margin: margin, gap: gap,
             radius: radius, scale: scale, colours: colours,
             blocks: blocks };
}
/* Fit a logo of the given aspect inside a block, reserving a label
   zone at the top. Returns board-coord rect {x,y,w,h}. */
function emBentoFit(block, aspect, plan, extraPad) {
    var pad = Math.min(block.w, block.h) * block.padFrac + (extraPad || 0);
    var labelZone = block.label ? 30 * plan.scale : 0;
    var availW = Math.max(10, block.w - pad * 2);
    var availH = Math.max(10, block.h - labelZone - pad * 1.1);
    var w = availW, h = w / aspect;
    if (h > availH) { h = availH; w = h * aspect; }
    var x = block.x + (block.w - w) / 2;
    if (block.align === "left") x = block.x + pad;
    var y = block.y + labelZone + (block.h - labelZone - h) / 2;
    if (block.valign === "bottom") y = block.y + block.h - pad * 0.8 - h;
    if (block.valign === "top") y = block.y + labelZone + pad * 0.4;
    return { x: x, y: y, w: w, h: h, pad: pad, labelZone: labelZone };
}
function emBentoCollect(item, out, stats) {
    var k;
    try {
        if (item.locked) stats.locked++;
        if (item.hidden) stats.hidden++;
        if (item.typename === "TextFrame") { stats.text++; return; }
        if (item.typename === "PathItem") {
            if (item.guides) { stats.guides++; return; }
            if (item.clipping) { stats.clipping++; return; }
            out.push(item);
        } else if (item.typename === "CompoundPathItem") {
            for (k = 0; k < item.pathItems.length; k++)
                emBentoCollect(item.pathItems[k], out, stats);
        } else if (item.typename === "GroupItem") {
            for (k = 0; k < item.pageItems.length; k++)
                emBentoCollect(item.pageItems[k], out, stats);
        } else stats.unsupported++;
    } catch (e) { stats.unsupported++; }
}
function emBentoAnchors(item, out, cap) {
    var k;
    if (out.length >= cap) return;
    try {
        if (item.typename === "PathItem" && !item.guides && !item.clipping) {
            for (k = 0; k < item.pathPoints.length && out.length < cap; k++)
                out.push(item.pathPoints[k].anchor);
        } else if (item.typename === "CompoundPathItem") {
            for (k = 0; k < item.pathItems.length; k++)
                emBentoAnchors(item.pathItems[k], out, cap);
        } else if (item.typename === "GroupItem") {
            for (k = 0; k < item.pageItems.length; k++)
                emBentoAnchors(item.pageItems[k], out, cap);
        }
    } catch (e) {}
}
function emBentoOutline(item, hex, widthPt) {
    var k;
    try {
        if (item.typename === "PathItem") {
            if (!item.guides && !item.clipping) {
                item.filled = false;
                item.stroked = true;
                item.strokeColor = emHexColour(hex);
                item.strokeWidth = widthPt;
            }
        } else if (item.typename === "CompoundPathItem") {
            for (k = 0; k < item.pathItems.length; k++)
                emBentoOutline(item.pathItems[k], hex, widthPt);
        } else if (item.typename === "GroupItem") {
            for (k = 0; k < item.pageItems.length; k++)
                emBentoOutline(item.pageItems[k], hex, widthPt);
        }
    } catch (e) {}
}
/* Monogram source: icon cluster if the selection splits icon/text,
   else first letter unit (counters/accents attached, Auto Kern
   rules), else the whole selection. Returns {items, how}. */
function emBentoMonogram(items, totalBounds) {
    var i, j;
    var clusters = null;
    try { clusters = emClusters(items); } catch (e) {}
    if (clusters && clusters.icon.length > 0 &&
        clusters.iconBounds.width < totalBounds.width * 0.75)
        return { items: clusters.icon, how: "icon cluster" };
    var units = [];
    for (i = 0; i < items.length; i++)
        units.push({ items: [items[i]], bounds: emBounds(items[i]) });
    var byArea = units.slice().sort(function (a, b) {
        return a.bounds.width * a.bounds.height -
               b.bounds.width * b.bounds.height;
    });
    for (i = 0; i < byArea.length; i++) {
        var small = byArea[i];
        if (small.attachedTo) continue;
        for (j = 0; j < units.length; j++) {
            var big = units[j];
            if (big === small || big.attachedTo) continue;
            if (small.bounds.left >= big.bounds.left - 0.5 &&
                small.bounds.right <= big.bounds.right + 0.5 &&
                small.bounds.bottom >= big.bounds.bottom - 0.5 &&
                small.bounds.top <= big.bounds.top + 0.5 &&
                big.bounds.width * big.bounds.height >
                    small.bounds.width * small.bounds.height * 1.2) {
                small.attachedTo = big;
                break;
            }
        }
    }
    var live = [];
    for (i = 0; i < units.length; i++)
        if (!units[i].attachedTo) live.push(units[i]);
    if (live.length >= 3) {
        var heights = [];
        for (i = 0; i < live.length; i++) heights.push(live[i].bounds.height);
        var medH = emKernMedian(heights);
        var bottoms = [];
        for (i = 0; i < live.length; i++) bottoms.push(live[i].bounds.bottom);
        var baseline = emKernMedian(bottoms);
        for (i = 0; i < units.length; i++) {
            var u = units[i];
            if (u.attachedTo) continue;
            if (u.bounds.height < medH * 0.55 &&
                u.bounds.bottom > baseline + medH * 0.45) {
                var best = null, bestDist = null;
                for (j = 0; j < live.length; j++) {
                    var cand = live[j];
                    if (cand === u || cand.bounds.height < medH * 0.55)
                        continue;
                    var d = Math.abs(cand.bounds.cx - u.bounds.cx);
                    if (bestDist === null || d < bestDist) {
                        bestDist = d; best = cand;
                    }
                }
                if (best) u.attachedTo = best;
            }
        }
        live = [];
        for (i = 0; i < units.length; i++) {
            if (units[i].attachedTo) {
                var host = units[i].attachedTo;
                while (host.attachedTo) host = host.attachedTo;
                host.items = host.items.concat(units[i].items);
            } else live.push(units[i]);
        }
        for (i = 0; i < live.length; i++)
            live[i].bounds = emUnionBounds(live[i].items);
        live.sort(function (a, b) {
            return a.bounds.left - b.bounds.left ||
                   a.bounds.cx - b.bounds.cx;
        });
        if (live.length >= 3 &&
            live[0].bounds.width < totalBounds.width * 0.6)
            return { items: live[0].items, how: "first letter" };
    }
    return { items: items, how: "whole logo (no separable first cluster)" };
}


var EmemtyStudio = {

    construction: function (style, brandName) {
        try {
            var opt = emConstructionPreset(style, brandName);
            if (!opt) return emErr("Unknown construction style: " + style);
            var result = emRunConstruction(opt);
            if (result && result.ok === false) return emErr(result.error);
            return emOk(result.message);
        } catch (e) { return emErr("Construction failed: " + e.message); }
    },

    studioLook: function (look, brandName) {
        try {
            var opt = emConstructionPreset("geometric", brandName);
            /* Day 7 (Tutor simulation, contrasts vs sheet background):
               old looks covered the WHOLE artboard (logo band lost in a
               1080x1350 sheet, corner text far away, other artwork hidden
               under the sheet), Blueprint was black not blue with the
               original coloured logo showing through its outline-only
               duplicate, Dark's #D4D4D4 logo (11.7:1) swallowed the lime
               circles, and corner text was #111111 on dark sheets.
               Now: sheet is a card around the logo (pad 0.32 x logo
               height), exact sheet edge, per-look text colour, logo is a
               quiet backdrop mass in every look. */
            opt.extent = 0;
            opt.padLogoHFrac = 0.32;
            opt.sheetExact = true;
            var lookName, lookNote;
            if (look === "swiss") {
                lookName = "Swiss Minimal";
                lookNote = "black construction on white, light grey logo";
                opt.colourHex = "#111111"; opt.faintHex = "#B8B8B8"; opt.background = 1;
                opt.logoGreyHex = "#CFCFCF"; opt.presentationHex = "#111111";
                opt.stroke = 0.5;
            } else if (look === "blueprint") {
                lookName = "Blueprint";
                lookNote = "white construction on blueprint blue, blue logo with white edge";
                opt.colourHex = "#FFFFFF"; opt.faintHex = "#8FB4DE"; opt.background = 5;
                // Filled duplicate (lighter blue + white stroke), NOT
                // outline-only: outline let the original coloured logo
                // show through underneath.
                opt.logoMode = 1; opt.logoGreyHex = "#1E5AA8";
                opt.applyDupStroke = true; opt.dupStroke = 1.1;
                opt.presentationHex = "#FFFFFF";
                opt.stroke = 0.6;
            } else if (look === "dark") {
                lookName = "Dark Studio";
                lookNote = "lime construction on dark, quiet dark grey logo";
                opt.colourHex = "#CCFD0E"; opt.faintHex = "#66743A"; opt.background = 4;
                opt.logoGreyHex = "#404040"; opt.presentationHex = "#F5F5F5";
                opt.stroke = 0.55;
            } else if (look === "pencil") {
                lookName = "Pencil Sheet";
                lookNote = "graphite construction and hatched logo on warm paper";
                opt.colourHex = "#4A463F"; opt.faintHex = "#C4BCAC"; opt.background = 3;
                opt.logoMode = 4; opt.logoGreyHex = "#DCD6C8"; opt.hatchHex = "#7D7668";
                opt.presentationHex = "#3D3A34";
                opt.stroke = 0.5;
                // Hatch spacing scales with logo height in the builder
                // (Tutor: 4.83pt, 281 lines); the old hatchSpacing=3 here
                // was silently ignored, so it is not set any more.
            } else {
                return emErr("Unknown studio look: " + look);
            }
            opt.layerLabel = lookName;
            var result = emRunConstruction(opt);
            if (result && result.ok === false) return emErr(result.error);
            var msg = "Studio look applied: " + lookName + " (" + lookNote + ").\n" +
                result.message +
                "\nSheet is a card around the logo; the artboard outside it is untouched. " +
                "Clicking another look hides this sheet (never deletes it).";
            if (!opt.brandName) {
                msg += "\nBrand name box (section 1) was empty, so the top-right brand text " +
                    "was skipped. Type the brand name there and click the look again.";
            }
            return emOk(msg);
        } catch (e) { return emErr("Studio look failed: " + e.message); }
    },

    lockup: function (action, ratio) {
        try {
            var doc = emDoc();
            if (!doc) return emErr("Open a document first.");
            var items = emSelection(doc);
            if (items.length < 2) {
                return emErr("Select the icon and the typography together (2 or more objects, or one group containing both).");
            }
            var cl = emClusters(items);
            if (!cl) {
                return emErr("No clear icon-to-typography gap found, so nothing was changed. Lockup Balance needs a separate icon and typography with a real gap between them. A single wordmark (letters only) cannot be balanced this way. If your logo has an icon, move icon and text a little apart, select both, then try again.");
            }
            var step = Math.max(1, cl.iconBounds.height * 0.02);
            if (action === "hBalance" || action === "vBalance") {
                var m = emBalanceMath(cl.iconBounds, cl.textBounds,
                                      action === "vBalance" ? "V" : "H", ratio);
                emMoveItems(cl.text, m.dx, m.dy);
                app.redraw();
                return emOk((action === "vBalance" ? "Vertical" : "Horizontal") +
                    " balance done (" + (ratio === "golden" ? "golden ratio 1.618" : "optical") +
                    "). Gap set to " + Math.round(m.gap * 100) / 100 + " pt.");
            }
            if (action === "textPlus" || action === "textMinus") {
                var pct = action === "textPlus" ? 105 : 95.238;
                emScaleItemsAbout(cl.text, pct, cl.textBounds);
                app.redraw();
                return emOk("Typography " + (action === "textPlus" ? "bigger" : "smaller") + " (5%).");
            }
            if (action === "gapPlus" || action === "gapMinus") {
                var dir = action === "gapPlus" ? 1 : -1;
                if (cl.axis === "y") emMoveItems(cl.text, 0, -dir * step);
                else emMoveItems(cl.text, dir * step, 0);
                app.redraw();
                return emOk("Gap " + (dir > 0 ? "increased" : "decreased") +
                    " by " + Math.round(step * 100) / 100 + " pt.");
            }
            return emErr("Unknown lockup action: " + action);
        } catch (e) { return emErr("Lockup failed: " + e.message); }
    },

    appIcon: function (shape, bgHex, iconHex, paddingPct) {
        try {
            var doc = emDoc();
            if (!doc) return emErr("Open a document first.");
            if (shape !== "circle" && shape !== "square")
                return emErr("Unknown app icon shape: " + shape);
            var sel = emAppIconSelection(doc);
            var items = sel.items;
            if (items.length === 0) {
                if (sel.generated > 0)
                    return emErr("That selection is on a generated Ememty layer (construction sheet, app icon, scale test or grid), so nothing was made. Select the original icon artwork instead.");
                return emErr("Select the icon first.");
            }
            var b = emUnionBounds(items);
            if (!b || b.width <= 0 || b.height <= 0)
                return emErr("Selected artwork has no size, so no app icon was made.");
            if (iconHex && emHexRgb(iconHex) && emHexRgb(bgHex) &&
                String(iconHex).toLowerCase().replace(/^#/, "") ===
                String(bgHex).toLowerCase().replace(/^#/, "")) {
                return emErr("Icon colour and BG colour are the same, so the icon would be invisible. Pick two different colours. Nothing was made.");
            }
            var m = emAppIconMath(b.width, b.height, shape, paddingPct);
            var size = m.size;
            // Repeated runs must not stack invisibly on the same spot.
            var existing = 0, li;
            for (li = 0; li < doc.layers.length; li++) {
                try {
                    if (doc.layers[li].name.indexOf("App Icon - Ememty Studio") === 0) existing++;
                } catch (e) {}
            }
            var layer = doc.layers.add();
            layer.name = "App Icon - Ememty Studio";
            var group = layer.groupItems.add();
            group.name = "App icon (" + shape + ")";
            var frameLeft = b.right + 60 + existing * (size + 40);
            var frameTop = b.cy + size / 2;
            var frame;
            if (shape === "circle") {
                frame = group.pathItems.ellipse(frameTop, frameLeft, size, size);
            } else {
                frame = group.pathItems.rectangle(frameTop, frameLeft, size, size);
            }
            frame.name = "Frame";
            frame.stroked = false;
            frame.filled = true;
            frame.fillColor = emHexColour(bgHex);
            var dx = (frameLeft + size / 2) - b.cx;
            var dy = (frameTop - size / 2) - b.cy;
            var stats = { knockouts: 0, gradients: 0 };
            var i;
            for (i = 0; i < items.length; i++) {
                var dup = items[i].duplicate(group, ElementPlacement.PLACEATEND);
                try { dup.hidden = false; } catch (e) {}
                dup.translate(dx, dy);
                if (iconHex) emRecolour(dup, emHexColour(iconHex),
                                        emHexColour(bgHex), stats);
            }
            app.redraw();
            var notes = [];
            if (m.wide)
                notes.push("Warning: selected artwork is " +
                    (Math.round(m.aspect * 100) / 100) + ":1, so it sits small inside a square/circle frame. For an app icon, select only the icon mark, not the whole wordmark.");
            if (m.circleEnlarged)
                notes.push("Circle frame enlarged so the artwork corners stay inside the circle.");
            if (stats.gradients > 0)
                notes.push(stats.gradients + " gradient fill(s) replaced with the flat icon colour (untick recolour to keep gradients). Original untouched.");
            if (stats.knockouts > 0)
                notes.push(stats.knockouts + " white counter/knockout path(s) set to the BG colour so counters stay open.");
            if (iconHex && emContrastRatio(bgHex, iconHex) < 1.6)
                notes.push("Warning: BG and icon colours are very close (contrast " +
                    (Math.round(emContrastRatio(bgHex, iconHex) * 10) / 10) +
                    ":1), the icon will be hard to see.");
            if (existing > 0)
                notes.push("Placed beside the previous app icon so runs do not stack.");
            try {
                var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
                if (frameLeft < ab[0] || frameTop > ab[1] ||
                    frameLeft + size > ab[2] || frameTop - size < ab[3])
                    notes.push("Note: the frame extends beyond the active artboard. Move the group if you need it inside.");
            } catch (e) {}
            return emOk("App icon created on layer \"App Icon - Ememty Studio\". Original untouched. Size " +
                Math.round(size) + " x " + Math.round(size) + " pt, padding " +
                m.paddingPct + "%, artwork " +
                Math.round(b.width / size * 100) + "% wide x " +
                Math.round(b.height / size * 100) + "% high in the frame." +
                (notes.length ? "\n" + notes.join("\n") : ""));
        } catch (e) { return emErr("App icon failed: " + e.message); }
    },

    scaleTest: function () {
        try {
            var doc = emDoc();
            if (!doc) return emErr("Open a document first.");
            var sel = emAppIconSelection(doc);
            var items = [], guides = 0, i, j;
            for (i = 0; i < sel.items.length; i++) {
                if (sel.items[i].typename === "PathItem" && sel.items[i].guides) guides++;
                else items.push(sel.items[i]);
            }
            if (items.length === 0) {
                if (sel.generated > 0)
                    return emErr("That selection is on a generated Ememty layer (construction sheet, app icon, scale test or grid), so nothing was made. Select the original logo artwork instead.");
                return emErr("Select the logo first.");
            }
            var b = emUnionBounds(items);
            if (!b || b.width <= 0 || b.height <= 0)
                return emErr("Selected artwork has no size, so no scale test was made.");
            var m = emScaleTestMath(b.width, b.height);
            // Repeated runs must not stack invisibly on the same spot.
            var existing = 0, li;
            for (li = 0; li < doc.layers.length; li++) {
                try {
                    if (doc.layers[li].name.indexOf("Scale Test - Ememty Studio") === 0) existing++;
                } catch (e) {}
            }
            var x = b.left, shifted = false;
            var rowTop = b.bottom - 50 - existing * (m.rowHeight + 40);
            var baseline = rowTop - m.maxH;
            var ab = null;
            try {
                ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
            } catch (e) {}
            if (ab && m.rowWidth <= ab[2] - ab[0]) {
                var clamped = Math.max(ab[0], Math.min(x, ab[2] - m.rowWidth));
                if (Math.abs(clamped - x) > 0.5) shifted = true;
                x = clamped;
            }
            var layer = doc.layers.add();
            layer.name = "Scale Test - Ememty Studio";
            var row = layer.groupItems.add();
            row.name = "Scale test (200 to 16 pt wide)";
            var rule = row.pathItems.add();
            rule.name = "Baseline";
            rule.setEntirePath([[x, baseline], [x + m.rowWidth, baseline]]);
            rule.filled = false;
            rule.stroked = true;
            rule.strokeColor = emHexColour("#CCCCCC");
            rule.strokeWidth = 0.5;
            var cx = x, sizes = [], small = [];
            for (i = 0; i < m.copies.length; i++) {
                var c = m.copies[i];
                var copyGroup = row.groupItems.add();
                copyGroup.name = "Scale " + c.w + " pt wide x " + emFormat1(c.h) + " pt high";
                var art = copyGroup.groupItems.add();
                art.name = "Artwork " + c.w + " pt wide";
                for (j = 0; j < items.length; j++) {
                    var dup = items[j].duplicate(art, ElementPlacement.PLACEATEND);
                    try { dup.hidden = false; } catch (e) {}
                }
                art.resize(c.pct, c.pct, true, true, true, true, c.pct,
                           Transformation.TOPLEFT);
                art.position = [cx, baseline + c.h];
                var label = copyGroup.textFrames.add();
                label.name = "Label " + c.w + " pt";
                label.contents = c.w + " pt wide\r" + emFormat1(c.h) + " pt high";
                label.position = [cx, baseline - m.labelGap];
                try {
                    label.textRange.characterAttributes.size = 9;
                    label.textRange.characterAttributes.fillColor = emHexColour("#888888");
                } catch (e) {}
                sizes.push(c.w + "x" + emFormat1(c.h));
                if (c.h < 10) small.push(c.w + " pt wide is only " +
                                          emFormat1(c.h) + " pt high");
                cx += c.w + m.gap;
            }
            app.redraw();
            var notes = [];
            if (small.length)
                notes.push("Warning: " + small.join("; ") +
                    ". At that height a wordmark is normally illegible and counters close up. For small sizes, test the icon mark on its own.");
            else if (m.aspect > 1.8)
                notes.push("Note: sizes are widths, and this artwork is " +
                    emFormat1(m.aspect) + ":1, so heights are much smaller than the widths suggest.");
            var stats = { gradients: 0, stroked: 0 };
            for (i = 0; i < items.length; i++) emCountPaint(items[i], stats);
            if (stats.gradients > 0)
                notes.push(stats.gradients + " gradient fill(s) scale with the copies. Check the 32 and 16 pt copies: gradients usually turn muddy there.");
            if (stats.stroked > 0)
                notes.push(stats.stroked + " stroked path(s): stroke widths scale proportionally, so check hairlines do not vanish at 16 pt.");
            if (guides > 0)
                notes.push(guides + " guide(s) in the selection were skipped.");
            if (shifted)
                notes.push("Row shifted sideways so it fits inside the active artboard.");
            if (existing > 0)
                notes.push("Placed below the previous scale test so runs do not stack.");
            if (ab && (x < ab[0] || rowTop > ab[1] ||
                       x + m.rowWidth > ab[2] || baseline - 36 < ab[3]))
                notes.push("Note: the row extends beyond the active artboard. Move the \"Scale test\" group if you need it inside.");
            return emOk("Scale test created on layer \"Scale Test - Ememty Studio\": " +
                sizes.join(", ") + " pt (width x height), bottom-aligned on one baseline, row " +
                m.rowWidth + " pt wide. Original untouched." +
                (notes.length ? "\n" + notes.join("\n") : ""));
        } catch (e) { return emErr("Scale test failed: " + e.message); }
    },

    autoKern: function (action) {
        try {
            var doc = emDoc();
            if (!doc) return emErr("Open a document first.");
            if (action !== "auto" && action !== "plus" && action !== "minus")
                return emErr("Unknown kern action: " + action);
            var sel = emAppIconSelection(doc);
            if (sel.generated > 0)
                return emErr("That selection is on a generated Ememty layer (construction sheet, app icon, scale test or grid), so nothing was moved. Select the original outlined wordmark instead.");
            var items = [], guides = 0, i, j;
            for (i = 0; i < sel.items.length; i++) {
                if (sel.items[i].typename === "PathItem" && sel.items[i].guides) guides++;
                else items.push(sel.items[i]);
            }
            if (items.length === 0)
                return emErr("Select the outlined wordmark first. Live text thakle Type > Create Outlines kore nao, tarpor prottek letter alada object thakbe.");
            if (items.length === 1 && items[0].typename === "GroupItem") {
                var children = [];
                for (i = 0; i < items[0].pageItems.length; i++)
                    children.push(items[0].pageItems[i]);
                items = children;
            }
            if (items.length < 2)
                return emErr("Only one object is selected, so there is no letter gap to kern. Select the whole outlined word (each letter its own object, or one group of letters). Live text hole Type > Create Outlines kore nao.");
            if (items.length > 60)
                return emErr(items.length + " objects selected. That is more than one word, so nothing was moved. Select a single outlined word at a time.");

            /* One unit per top-level object, then attach counters
               (fully inside another letter) and accents (small marks
               high above the baseline, e.g. the Tutor flag on the r,
               or the dot of an i) to their letter so they travel
               with it instead of being kerned as letters. */
            var units = [], stats = { text: 0, locked: 0, hidden: 0,
                guides: guides, knockouts: 0, strokedOnly: 0, unsupported: 0 };
            for (i = 0; i < items.length; i++) {
                var polys = [];
                emKernCollect(items[i], polys, stats);
                units.push({ items: [items[i]], bounds: emBounds(items[i]),
                             polys: polys });
            }
            if (stats.text > 0)
                return emErr("Live text is in the selection, so nothing was moved. Auto Kern works on outlined type: select the text, Type > Create Outlines, ungroup so each letter is its own object, then click Auto Kern again.");
            if (stats.locked > 0)
                return emErr("Part of the selection is locked, so nothing was moved. Unlock the letters first (Object > Unlock All).");
            if (stats.hidden > 0)
                return emErr("Part of the selection is hidden, so nothing was moved. Show the hidden letters first, or deselect them.");
            if (stats.unsupported > 0)
                return emErr("The selection contains an object Auto Kern cannot measure (placed image, mesh or similar), so nothing was moved. Select outlined letter shapes only.");
            for (i = 0; i < units.length; i++) {
                if (!units[i].bounds || units[i].bounds.width <= 0 ||
                    units[i].bounds.height <= 0 || units[i].polys.length === 0)
                    return emErr("One selected object has no measurable shape, so nothing was moved. Select outlined letter shapes only.");
            }
            var attached = 0;
            var byArea = units.slice().sort(function (a, b) {
                return a.bounds.width * a.bounds.height -
                       b.bounds.width * b.bounds.height;
            });
            for (i = 0; i < byArea.length; i++) {
                var small = byArea[i];
                if (small.attachedTo) continue;
                for (j = 0; j < units.length; j++) {
                    var big = units[j];
                    if (big === small || big.attachedTo) continue;
                    if (small.bounds.left >= big.bounds.left - 0.5 &&
                        small.bounds.right <= big.bounds.right + 0.5 &&
                        small.bounds.bottom >= big.bounds.bottom - 0.5 &&
                        small.bounds.top <= big.bounds.top + 0.5 &&
                        big.bounds.width * big.bounds.height >
                            small.bounds.width * small.bounds.height * 1.2) {
                        small.attachedTo = big;
                        attached++;
                        break;
                    }
                }
            }
            var live = [];
            for (i = 0; i < units.length; i++)
                if (!units[i].attachedTo) live.push(units[i]);
            var heights = [], bottoms = [];
            for (i = 0; i < live.length; i++) {
                heights.push(live[i].bounds.height);
                bottoms.push(live[i].bounds.bottom);
            }
            var medH = emKernMedian(heights);
            var baseline = emKernMedian(bottoms);
            for (i = 0; i < live.length; i++) {
                var u = live[i];
                if (u.bounds.height < medH * 0.55 &&
                    u.bounds.bottom > baseline + medH * 0.45) {
                    var best = null, bestDist = null;
                    for (j = 0; j < live.length; j++) {
                        var cand = live[j];
                        if (cand === u) continue;
                        if (cand.bounds.height < medH * 0.55 &&
                            cand.bounds.bottom > baseline + medH * 0.45)
                            continue;
                        var dist = Math.abs(cand.bounds.cx - u.bounds.cx);
                        if (bestDist === null || dist < bestDist) {
                            bestDist = dist; best = cand;
                        }
                    }
                    if (best) { u.attachedTo = best; attached++; }
                }
            }
            live = [];
            for (i = 0; i < units.length; i++)
                if (!units[i].attachedTo) live.push(units[i]);
            /* Re-measure band from real letters only: with the flag
               counted, Tutor median height/baseline were 160/554.5
               instead of the letters' 162/542. */
            heights = []; bottoms = [];
            for (i = 0; i < live.length; i++) {
                heights.push(live[i].bounds.height);
                bottoms.push(live[i].bounds.bottom);
            }
            medH = emKernMedian(heights);
            baseline = emKernMedian(bottoms);
            if (live.length < 2)
                return emErr("After attaching counters/accents only one letter is left, so there is no gap to kern. Select the whole outlined word.");
            for (i = 0; i < units.length; i++) {
                if (units[i].attachedTo) {
                    var host = units[i].attachedTo;
                    while (host.attachedTo) host = host.attachedTo;
                    host.items = host.items.concat(units[i].items);
                    host.polys = host.polys.concat(units[i].polys);
                }
            }
            for (i = 0; i < live.length; i++)
                live[i].bounds = emUnionBounds(live[i].items);
            live.sort(function (a, b) {
                return a.bounds.left - b.bounds.left ||
                       a.bounds.cx - b.bounds.cx;
            });
            for (i = 1; i < live.length; i++) {
                if (live[i].bounds.cx <= live[i - 1].bounds.cx)
                    return emErr("Two selected objects sit on top of each other instead of side by side, so nothing was moved. Select one horizontal outlined word.");
                if (Math.abs(live[i].bounds.bottom - baseline) > medH * 0.55 &&
                    Math.abs(live[i - 1].bounds.bottom - baseline) <= medH * 0.55)
                    return emErr("The selection looks like more than one line (letter baselines differ a lot), so nothing was moved. Select a single line / word at a time.");
            }

            /* Ink polygons per letter (knockouts excluded unless the
               whole letter is near-white, e.g. white type). */
            var whiteType = false;
            for (i = 0; i < live.length; i++) {
                var ink = [];
                for (j = 0; j < live[i].polys.length; j++)
                    if (!live[i].polys[j].knockout)
                        ink.push(live[i].polys[j].poly);
                if (ink.length === 0) {
                    whiteType = true;
                    for (j = 0; j < live[i].polys.length; j++)
                        ink.push(live[i].polys[j].poly);
                }
                live[i].ink = ink;
            }
            /* Measure inside the letter band (baseline to median
               letter height): ascenders, descenders and accents
               above/below it do not set the perceived gap. */
            var bandH = medH;
            var bandBottom = baseline;
            var bandTop = baseline + bandH;
            var pairs = [];
            for (i = 0; i < live.length - 1; i++) {
                var pair = emKernPairGap(live[i].ink, live[i + 1].ink,
                                         bandBottom, bandTop, bandH);
                if (!pair)
                    return emErr("Letters " + (i + 1) + " and " + (i + 2) +
                        " do not share a vertical band, so nothing was moved. Select one horizontal outlined word.");
                pairs.push(pair);
            }

            var notes = [];
            if (attached > 0)
                notes.push(attached + " counter/accent object(s) attached to their letter and moved with it.");
            if (stats.strokedOnly > 0)
                notes.push(stats.strokedOnly + " stroked-only path(s) measured by their centreline; check the result by eye.");
            if (whiteType)
                notes.push("Near-white letter shapes were measured as ink (white type).");
            if (guides > 0)
                notes.push(guides + " guide(s) in the selection were skipped.");

            function pairLines(shifts) {
                var lines = [], k;
                for (k = 0; k < pairs.length; k++) {
                    lines.push("Letters " + (k + 1) + "-" + (k + 2) +
                        ": optical gap " + emFormat1(pairs[k].optical) +
                        " -> " + emFormat1(pairs[k].optical + shifts[k]) +
                        " pt (closest " + emFormat1(pairs[k].minGap) +
                        " -> " + emFormat1(pairs[k].minGap + shifts[k]) + " pt)");
                }
                return lines;
            }

            if (action === "plus" || action === "minus") {
                var step = Math.max(0.5, bandH * 0.01);
                var dir = action === "plus" ? 1 : -1;
                var floor = Math.max(1.5, bandH * 0.04);
                if (dir < 0) {
                    for (i = 0; i < pairs.length; i++) {
                        if (pairs[i].minGap - step < floor)
                            return emErr("Kern - refused: letters " + (i + 1) +
                                " and " + (i + 2) + " are already only " +
                                emFormat1(pairs[i].minGap) + " pt apart at " +
                                "their closest row. Closing more would make " +
                                "them nearly touch, so nothing was moved.");
                    }
                }
                var pShifts = [];
                for (i = 0; i < pairs.length; i++) pShifts.push(dir * step);
                for (i = 1; i < live.length; i++)
                    emMoveItems(live[i].items, dir * step * i, 0);
                app.redraw();
                return emOk("Kern " + (dir > 0 ? "+" : "-") + " done: every " +
                    "letter gap " + (dir > 0 ? "opened" : "closed") + " by " +
                    emFormat1(step) + " pt, first letter fixed.\n" +
                    pairLines(pShifts).join("\n") +
                    (notes.length ? "\n" + notes.join("\n") : "") +
                    "\nUndo: Ctrl+Z.");
            }

            var math = emKernMath(pairs, bandH);
            if (math.error) return emErr(math.error);
            var maxMove = 0;
            for (i = 0; i < math.cumulative.length; i++)
                if (Math.abs(math.cumulative[i]) > maxMove)
                    maxMove = Math.abs(math.cumulative[i]);
            if (maxMove < 0.25) {
                return emOk("Auto Kern: gaps are already visually even " +
                    "(target " + emFormat1(math.target) + " pt), so nothing " +
                    "was moved.\n" + pairLines(math.shifts).join("\n") +
                    (notes.length ? "\n" + notes.join("\n") : ""));
            }
            for (i = 1; i < live.length; i++)
                if (Math.abs(math.cumulative[i]) > 0.01)
                    emMoveItems(live[i].items, math.cumulative[i], 0);
            app.redraw();
            for (i = 0; i < pairs.length; i++) {
                if (math.clamped[i])
                    notes.push("Letters " + (i + 1) + "-" + (i + 2) +
                        " were not closed fully: their closest row would " +
                        "have gone under the " + emFormat1(math.floor) +
                        " pt safety floor.");
            }
            var moves = [];
            for (i = 0; i < live.length; i++)
                moves.push((math.cumulative[i] >= 0 ? "+" : "") +
                           emFormat1(math.cumulative[i]));
            return emOk("Auto Kern done: " + live.length + " letters, " +
                "optical target gap " + emFormat1(math.target) +
                " pt, first letter fixed. Letter moves (pt): " +
                moves.join(", ") + ". Word width change " +
                (math.cumulative[live.length - 1] >= 0 ? "+" : "") +
                emFormat1(math.cumulative[live.length - 1]) + " pt.\n" +
                pairLines(math.shifts).join("\n") +
                (notes.length ? "\n" + notes.join("\n") : "") +
                "\nThis edited the selected letters in place. Undo: Ctrl+Z.");
        } catch (e) { return emErr("Auto Kern failed: " + e.message); }
    },

    cornerSync: function (factor) {
        try {
            var doc = emDoc();
            if (!doc) return emErr("Open a document first.");
            factor = parseFloat(factor);
            if (isNaN(factor) || factor <= 0) factor = 1;
            if (factor < 0.25) factor = 0.25;
            if (factor > 3) factor = 3;
            var sel = emAppIconSelection(doc);
            if (sel.generated > 0)
                return emErr("That selection is on a generated Ememty layer (construction sheet, app icon, scale test, grid or an earlier Corner Sync copy), so nothing was made. Select the original icon + typography instead.");
            var items = [], guides = 0, i, j;
            for (i = 0; i < sel.items.length; i++) {
                if (sel.items[i].typename === "PathItem" && sel.items[i].guides) guides++;
                else items.push(sel.items[i]);
            }
            if (items.length === 0)
                return emErr("Select the icon + typography first (or the whole wordmark). Live text thakle Type > Create Outlines kore nao.");
            if (items.length === 1 && items[0].typename === "GroupItem" &&
                items[0].pageItems.length > 1) {
                var children = [];
                for (i = 0; i < items[0].pageItems.length; i++)
                    children.push(items[0].pageItems[i]);
                items = children;
            }
            for (i = 0; i < items.length; i++) {
                var layerLocked = false;
                try { layerLocked = items[i].layer && items[i].layer.locked; } catch (e) {}
                if (layerLocked)
                    return emErr("Part of the selection is on a locked layer, so nothing was made. Unlock it first (Layers panel).");
            }
            /* Mode: two top-level objects = icon + typography (left/top
               one is the icon, as in the PiixGrid demo); otherwise a
               clear cluster gap splits icon/text; otherwise the whole
               selection is typography and the radius comes from its
               own rounded corners (Tutor wordmark: u fillet r 15.6). */
            var iconItems = [], textItems = [], mode = "";
            if (items.length === 2) {
                var b0 = emBounds(items[0]), b1 = emBounds(items[1]);
                var firstIsIcon = Math.abs(b0.cx - b1.cx) > 1 ?
                                  b0.cx < b1.cx : b0.cy > b1.cy;
                iconItems = [items[firstIsIcon ? 0 : 1]];
                textItems = [items[firstIsIcon ? 1 : 0]];
                mode = "icon + typography";
            } else {
                var clusters = items.length > 2 ? emClusters(items) : null;
                if (clusters) {
                    iconItems = clusters.icon;
                    textItems = clusters.text;
                    mode = "icon + typography (split by gap)";
                } else {
                    textItems = items;
                    mode = "whole selection (no separate icon)";
                }
            }
            var stats = { text: 0, locked: 0, hidden: 0, guides: guides,
                          unsupported: 0 };
            var iconPaths = [], textPaths = [];
            for (i = 0; i < iconItems.length; i++)
                emCornerCollect(iconItems[i], iconPaths, stats);
            for (i = 0; i < textItems.length; i++)
                emCornerCollect(textItems[i], textPaths, stats);
            if (stats.text > 0)
                return emErr("Live text is in the selection, so nothing was made. Corner Sync works on outlined type: select the text, Type > Create Outlines, then click Corner Sync again.");
            if (stats.locked > 0)
                return emErr("Part of the selection is locked, so nothing was made. Unlock it first (Object > Unlock All).");
            if (stats.hidden > 0)
                return emErr("Part of the selection is hidden, so nothing was made. Show the hidden artwork first, or deselect it.");
            if (stats.unsupported > 0)
                return emErr("The selection contains an object Corner Sync cannot read (placed image, mesh or similar), so nothing was made. Select vector icon + outlined typography only.");
            if (textPaths.length === 0)
                return emErr("No typography shapes found in the selection, so nothing was made. Select the icon + outlined typography.");

            var textBounds = emUnionBounds(textItems);
            var detectFrom = iconPaths.length ? iconPaths : textPaths;
            var detectList = [];
            for (i = 0; i < detectFrom.length; i++)
                if (detectFrom[i].closed)
                    detectList.push(emCornerPointsOf(detectFrom[i]));
            var detected = emCornerDetect(detectList);
            var notes = [];
            var baseRadius, radiusSource;
            if (detected.radius !== null) {
                baseRadius = detected.radius;
                radiusSource = iconPaths.length ?
                    "detected from the icon's smallest rounded corner arc" :
                    "detected from the artwork's own smallest rounded corner arc";
                if (detected.candidates.length > 1 &&
                    detected.candidates[detected.candidates.length - 1] -
                    detected.candidates[0] > 0.05) {
                    var cand = [];
                    for (i = 0; i < detected.candidates.length; i++) {
                        var cv = emFormat1(detected.candidates[i]);
                        if (!cand.length || cand[cand.length - 1] !== cv)
                            cand.push(cv);
                    }
                    notes.push("Corner arcs found (pt): " + cand.join(", ") +
                               ". Smallest used; larger arcs are usually bowls/terminals.");
                }
            } else {
                baseRadius = Math.max(2, textBounds.height * 0.06);
                radiusSource = "no rounded corner arc found in the " +
                    (iconPaths.length ? "icon" : "artwork") +
                    " (full circle / organic curves do not count), so a default of 6% of the typography height was used";
                notes.push("Adjust with Roundness -/+ and judge by eye.");
            }
            var radius = baseRadius * factor;

            /* Plan every typography path BEFORE copying, so a refusal
               leaves the document untouched. */
            var plans = [], total = { changed: 0, clamped: 0, convex: 0,
                concave: 0, skippedCurved: 0, skippedAngle: 0,
                skippedShort: 0, tiny: 0, open: 0, strokedOnly: 0,
                rMin: null, rMax: null };
            for (i = 0; i < textPaths.length; i++) {
                var tp = textPaths[i];
                if (!tp.closed) { total.open++; plans.push(null); continue; }
                if (!tp.filled && tp.stroked) {
                    total.strokedOnly++; plans.push(null); continue;
                }
                var plan = emCornerPlan(emCornerPointsOf(tp), radius);
                plans.push(plan);
                total.changed += plan.changed;
                total.clamped += plan.clamped;
                total.convex += plan.convex;
                total.concave += plan.concave;
                total.skippedCurved += plan.skippedCurved;
                total.skippedAngle += plan.skippedAngle;
                total.skippedShort += plan.skippedShort;
                if (plan.tiny) total.tiny++;
                if (plan.rMin !== null &&
                    (total.rMin === null || plan.rMin < total.rMin))
                    total.rMin = plan.rMin;
                if (plan.rMax !== null &&
                    (total.rMax === null || plan.rMax > total.rMax))
                    total.rMax = plan.rMax;
            }
            if (total.changed === 0)
                return emErr("No sharp corners to round in the typography (detected radius " +
                    emFormat1(baseRadius) + " pt, " + radiusSource + "). " +
                    "Only corners where two straight segments meet can be rounded; " +
                    total.skippedCurved + " corner(s) sit next to curves and " +
                    total.tiny + " tiny/accent path(s) were skipped. Nothing was made.");

            /* Copy the whole selection below the original on its own
               layer; earlier Corner Sync copies are hidden, not deleted,
               so Roundness +/- can be compared. Original untouched. */
            var allBounds = emUnionBounds(items);
            var dy = -(allBounds.height + 40);
            var previous = 0;
            for (i = 0; i < doc.layers.length; i++) {
                if (doc.layers[i].name.indexOf("Corner Sync - Ememty Studio") === 0) {
                    doc.layers[i].visible = false;
                    previous++;
                }
            }
            var layer = doc.layers.add();
            layer.name = "Corner Sync - Ememty Studio";
            var dupTextPaths = [];
            var ordered = iconItems.concat(textItems);
            for (i = 0; i < ordered.length; i++) {
                var dup = ordered[i].duplicate(layer, ElementPlacement.PLACEATEND);
                dup.translate(0, dy);
                if (i >= iconItems.length) {
                    var collected = [];
                    var dummy = { text: 0, locked: 0, hidden: 0, guides: 0,
                                  unsupported: 0 };
                    emCornerCollect(dup, collected, dummy);
                    for (j = 0; j < collected.length; j++)
                        dupTextPaths.push(collected[j]);
                }
            }
            var applied = 0;
            for (i = 0; i < plans.length && i < dupTextPaths.length; i++) {
                if (!plans[i] || plans[i].changed === 0) continue;
                var anchors = [];
                for (j = 0; j < plans[i].points.length; j++)
                    anchors.push([plans[i].points[j].anchor[0],
                                  plans[i].points[j].anchor[1] + dy]);
                var target = dupTextPaths[i];
                target.setEntirePath(anchors);
                for (j = 0; j < plans[i].points.length; j++) {
                    target.pathPoints[j].leftDirection =
                        [plans[i].points[j].left[0],
                         plans[i].points[j].left[1] + dy];
                    target.pathPoints[j].rightDirection =
                        [plans[i].points[j].right[0],
                         plans[i].points[j].right[1] + dy];
                }
                target.closed = true;
                applied++;
            }
            try { doc.selection = items; } catch (e) {}
            var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
            if (allBounds.bottom + dy < ab[3])
                notes.push("Note: the copy extends below the active artboard. Move it up or enlarge the artboard before exporting.");
            if (previous > 0)
                notes.push(previous + " earlier Corner Sync copy layer(s) hidden underneath (not deleted).");
            if (total.clamped > 0)
                notes.push(total.clamped + " corner(s) clamped: trim never eats more than 45% of an edge, so effective radius is " +
                           emFormat1(total.rMin) + "-" + emFormat1(total.rMax) +
                           " pt instead of " + emFormat1(radius) + " pt. Roundness - makes corners more even.");
            var skipped = [];
            if (total.skippedCurved > 0)
                skipped.push(total.skippedCurved + " corner(s) next to a curve (rounding them would distort the curve)");
            if (total.skippedAngle > 0)
                skipped.push(total.skippedAngle + " spike corner(s) over 155 degrees");
            if (total.skippedShort > 0)
                skipped.push(total.skippedShort + " corner(s) on edges too short to trim");
            if (total.tiny > 0)
                skipped.push(total.tiny + " tiny/accent path(s) with under 4 anchors (triangles/arrows keep their point)");
            if (total.open > 0)
                skipped.push(total.open + " open path(s)");
            if (total.strokedOnly > 0)
                skipped.push(total.strokedOnly + " stroked-only path(s) (centreline rounding would change the stroke look)");
            if (guides > 0)
                skipped.push(guides + " guide(s) in the selection");
            if (skipped.length) notes.push("Skipped: " + skipped.join("; ") + ".");
            app.redraw();
            return emOk("Corner Sync done (" + mode + "): radius " +
                emFormat1(baseRadius) + " pt " + radiusSource +
                ". Roundness " + Math.round(factor * 100) + "% -> applied radius " +
                emFormat1(radius) + " pt.\n" +
                total.changed + " corner(s) rounded (" + total.convex +
                " convex, " + total.concave + " concave) on " + applied +
                " typography path(s). Copy created below the original on layer \"Corner Sync - Ememty Studio\"; original untouched." +
                (notes.length ? "\n" + notes.join("\n") : "") +
                "\nNot live corners: the copy's anchors were rebuilt, so edit the copy directly or re-run Corner Sync from the original with Roundness -/+.");
        } catch (e) { return emErr("Corner Sync failed: " + e.message); }
    },

    pencilSketch: function (colourName, customHex, intensity) {
        try {
            var doc = emDoc();
            if (!doc) return emErr("Open a document first.");
            intensity = parseFloat(intensity);
            if (isNaN(intensity) || intensity <= 0) intensity = 1;
            if (intensity < 0.4) intensity = 0.4;
            if (intensity > 2) intensity = 2;
            var presets = { graphite: "#3B3833", green: "#177245",
                            red: "#B23A30" };
            var hex, colourLabel;
            if (colourName === "custom") {
                if (!emHexRgb(customHex))
                    return emErr("Custom colour \"" + customHex +
                        "\" is not a valid hex code, so nothing was made. Use a 6-digit hex like #177245, or pick Graphite / Green / Red.");
                hex = "#" + String(customHex).replace(/^#/, "").toUpperCase();
                colourLabel = "custom " + hex;
            } else if (presets[colourName]) {
                hex = presets[colourName];
                colourLabel = colourName + " " + hex;
            } else {
                return emErr("Unknown pencil colour \"" + colourName +
                    "\". Nothing was made.");
            }
            var sel = emAppIconSelection(doc);
            if (sel.generated > 0)
                return emErr("That selection is on a generated Ememty layer (construction sheet, app icon, scale test, grid, Corner Sync or an earlier Pencil Sketch copy), so nothing was made. Select the original logo artwork instead.");
            var items = sel.items, i, j;
            if (items.length === 0)
                return emErr("Select the logo first (icon or whole wordmark). Live text thakle Type > Create Outlines kore nao.");
            for (i = 0; i < items.length; i++) {
                var layerLocked = false;
                try { layerLocked = items[i].layer && items[i].layer.locked; }
                catch (e) {}
                if (layerLocked)
                    return emErr("Part of the selection is on a locked layer, so nothing was made. Unlock it first (Layers panel).");
            }
            var bounds = emUnionBounds(items);
            if (!bounds || bounds.width < 1 || bounds.height < 1)
                return emErr("The selection has almost no size, so nothing was made. Select the logo artwork itself.");
            var stats = { text: 0, locked: 0, hidden: 0, guides: 0,
                          clipping: 0, unsupported: 0 };
            var collected = [];
            for (i = 0; i < items.length; i++)
                emPencilCollect(items[i], collected, stats, false);
            if (stats.text > 0)
                return emErr("Live text is in the selection, so nothing was made. Pencil Sketch works on outlined shapes: select the text, Type > Create Outlines, then click Pencil Sketch again.");
            if (stats.locked > 0)
                return emErr("Part of the selection is locked, so nothing was made. Unlock it first (Object > Unlock All).");
            if (stats.hidden > 0)
                return emErr("Part of the selection is hidden, so nothing was made. Show the hidden artwork first, or deselect it.");
            if (stats.unsupported > 0)
                return emErr("The selection contains an object Pencil Sketch cannot read (placed image, mesh or similar), so nothing was made. Select vector logo shapes only.");
            if (collected.length === 0)
                return emErr("No vector shapes found in the selection, so nothing was made. Select the logo shapes (not guides).");
            if (collected.length > 400)
                return emErr("The selection has " + collected.length +
                    " paths, over the 400-path Pencil Sketch limit, so nothing was made. Select the logo only, or simplify it first (Object > Path > Simplify).");
            /* Flatten real paths; count paint types for the report. */
            var tol = Math.max(0.08, Math.min(0.6, bounds.height * 0.0013));
            var shapes = [], gradients = 0, patterns = 0, noPaint = 0,
                openPaths = 0, strokedOnly = 0, totalPts = 0;
            for (i = 0; i < collected.length; i++) {
                var it = collected[i].item;
                var filled = false, stroked = false, knockout = false;
                try { filled = !!it.filled; } catch (e) {}
                try { stroked = !!it.stroked; } catch (e) {}
                if (filled) {
                    try {
                        var ft = it.fillColor ? it.fillColor.typename : "";
                        if (ft === "GradientColor") gradients++;
                        else if (ft === "PatternColor") patterns++;
                        else knockout = emIsKnockoutColour(it.fillColor);
                    } catch (e) {}
                }
                if (!filled && !stroked) { noPaint++; continue; }
                var pts = emCornerPointsOf(it);
                if (pts.length < 2) { noPaint++; continue; }
                var poly = emPencilFlatten(pts, !!it.closed, tol);
                totalPts += poly.length;
                if (poly.length < 2) { noPaint++; continue; }
                if (!it.closed) openPaths++;
                else if (!filled && stroked) strokedOnly++;
                shapes.push({ poly: poly, closed: !!it.closed,
                              filled: filled, stroked: stroked,
                              strokeWidth: stroked ?
                                  (parseFloat(it.strokeWidth) || 1) : 0,
                              knockout: knockout,
                              compound: collected[i].compound });
            }
            if (shapes.length === 0)
                return emErr("No filled or stroked shapes to sketch, so nothing was made.");
            if (totalPts > 60000)
                return emErr("The artwork flattens to " + totalPts +
                    " points, over the 60000-point Pencil Sketch limit, so nothing was made. Simplify the paths first (Object > Path > Simplify).");
            /* Plan + count BEFORE creating anything (cap refusal). */
            var plan = emPencilPlan(shapes, bounds, intensity);
            var elementCount = plan.strokes.length + 1; // + paper card
            if (elementCount > 2500)
                return emErr("This sketch would need " + elementCount +
                    " paths, over the 2500-element cap, so nothing was made (Illustrator would crawl). Click Intensity - a few times, or select a simpler/smaller part of the logo.");
            var notes = [];
            if (emContrastRatio(hex, "#F6F1E7") < 1.6)
                notes.push("Warning: " + hex + " is very light on the paper card (contrast " +
                    emFormat1(emContrastRatio(hex, "#F6F1E7")) +
                    ":1), so the sketch will be faint. A darker colour reads better.");
            if (gradients > 0)
                notes.push(gradients + " gradient fill(s) became flat pencil tone: a pencil sketch is one colour, so the gradient shading is replaced by hatch shading.");
            if (patterns > 0)
                notes.push(patterns + " pattern fill(s) became flat pencil tone with hatch.");
            if (plan.counters > 0)
                notes.push(plan.counters + " counter(s) knocked out (kept empty, outline drawn), like the hole in an \"o\".");
            if (openPaths > 0)
                notes.push(openPaths + " open path(s) sketched as centreline strokes only (no hatch).");
            if (strokedOnly > 0)
                notes.push(strokedOnly + " stroked-only closed path(s) got outline passes only (no hatch inside).");
            if (stats.clipping > 0)
                notes.push(stats.clipping + " clipping mask(s) ignored: clipped artwork is sketched in full, so check anything that was masked off.");
            if (stats.guides > 0)
                notes.push(stats.guides + " guide(s) skipped.");
            if (noPaint > 0)
                notes.push(noPaint + " path(s) with no fill/stroke skipped.");
            /* Paper card below the original; earlier sketches hidden. */
            var pad = Math.max(24, bounds.height * 0.30);
            var cardW = bounds.width + pad * 2;
            var cardH = bounds.height + pad * 2;
            var cardLeft = bounds.left - pad;
            var cardTop = bounds.bottom - 40;
            var dy = (cardTop - pad) - bounds.top;
            var previous = 0;
            for (i = 0; i < doc.layers.length; i++) {
                if (doc.layers[i].name.indexOf("Pencil Sketch - Ememty Studio") === 0) {
                    doc.layers[i].visible = false;
                    previous++;
                }
            }
            var layer = doc.layers.add();
            layer.name = "Pencil Sketch - Ememty Studio";
            var group = layer.groupItems.add();
            group.name = "Pencil Sketch";
            var card = group.pathItems.rectangle(cardTop, cardLeft,
                                                 cardW, cardH);
            card.name = "Paper card";
            card.filled = true;
            card.fillColor = emHexColour("#F6F1E7");
            card.stroked = true;
            card.strokeColor = emHexColour("#D8D0BE");
            card.strokeWidth = 1;
            var pencil = emHexColour(hex);
            var paper = emHexColour("#F6F1E7");
            var subgroups = {};
            var order = ["tone", "tonehole", "hatch", "cross", "outline"];
            var names = { tone: "Tone", tonehole: "Counter knockout",
                          hatch: "Hatch", cross: "Cross hatch",
                          outline: "Outline" };
            for (i = 0; i < order.length; i++) {
                subgroups[order[i]] = group.groupItems.add();
                subgroups[order[i]].name = names[order[i]];
            }
            for (i = 0; i < plan.strokes.length; i++) {
                var st = plan.strokes[i], moved = [];
                for (j = 0; j < st.pts.length; j++)
                    moved.push([st.pts[j][0], st.pts[j][1] + dy]);
                var p = subgroups[st.kind].pathItems.add();
                p.setEntirePath(moved);
                if (st.kind === "tone" || st.kind === "tonehole") {
                    p.closed = true;
                    p.filled = true;
                    p.fillColor = st.kind === "tone" ? pencil : paper;
                    p.stroked = false;
                } else {
                    p.closed = false;
                    p.filled = false;
                    p.stroked = true;
                    p.strokeColor = pencil;
                    p.strokeWidth = Math.max(0.1, st.width);
                    try { p.strokeCap = StrokeCap.ROUNDENDCAP; }
                    catch (e) {}
                    try { p.strokeJoin = StrokeJoin.ROUNDENDJOIN; }
                    catch (e) {}
                }
                try { p.opacity = Math.max(1, Math.min(100, st.opacity)); }
                catch (e) {}
            }
            try { doc.selection = items; } catch (e) {}
            var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
            if (cardTop - cardH < ab[3] || cardLeft < ab[0] ||
                cardLeft + cardW > ab[2])
                notes.push("Note: the paper card extends outside the active artboard. Move it or enlarge the artboard before exporting.");
            if (previous > 0)
                notes.push(previous + " earlier Pencil Sketch layer(s) hidden underneath (not deleted).");
            app.redraw();
            return emOk("Pencil Sketch done (" + colourLabel + ", intensity " +
                Math.round(intensity * 100) + "%): " + plan.inkShapes +
                " filled shape(s) sketched on a paper card below the original, layer \"Pencil Sketch - Ememty Studio\"; original untouched.\n" +
                plan.counts.hatch + " hatch + " + plan.counts.cross +
                " cross-hatch + " + plan.counts.outline +
                " outline strokes, " + elementCount +
                " elements total (cap 2500). Hatch spacing " +
                emFormat1(plan.spacing) + " pt." +
                (notes.length ? "\n" + notes.join("\n") : "") +
                "\nIntensity -/+ re-sketches from the original (old copy hidden). Delete the \"Paper card\" path inside the group if you want the sketch alone. This is editable vector strokes, not a raster filter, so it scales cleanly.");
        } catch (e) { return emErr("Pencil Sketch failed: " + e.message); }
    },

    /* Font Sync + Match. Internal helpers shared by the public
       font methods below (underscore = panel should not call). */
    _fontList: function () {
        var fonts = [], i;
        try {
            for (i = 0; i < app.textFonts.length; i++) {
                var f = app.textFonts[i];
                fonts.push({ name: String(f.name),
                             family: String(f.family || f.name),
                             style: String(f.style || "") });
            }
        } catch (e) {}
        return fonts;
    },
    _fontSelection: function () {
        var doc = emDoc();
        if (!doc) return { error: "Open a document first." };
        var sel = emAppIconSelection(doc);
        if (sel.generated > 0)
            return { error: "That selection is on a generated Ememty layer (construction sheet, app icon, scale test, grid, Corner Sync or Pencil Sketch copy), so nothing was changed. Select the original icon and live text instead." };
        if (sel.items.length === 0)
            return { error: "Select the icon shapes and the live text together first. Font Sync measures the icon, then changes the text weight to match." };
        var stats = { textFrames: [], locked: 0, hidden: 0, guides: 0,
                      clipping: 0, unsupported: 0, nextGroup: 0 };
        var collected = [], i;
        for (i = 0; i < sel.items.length; i++)
            emFontCollect(sel.items[i], collected, stats, 0);
        return { doc: doc, items: sel.items, collected: collected,
                 stats: stats };
    },
    _fontMeasureSelection: function (s) {
        if (s.stats.locked > 0)
            return { error: "Part of the selection is locked, so nothing was measured. Unlock it first (Object > Unlock All)." };
        if (s.stats.hidden > 0)
            return { error: "Part of the selection is hidden, so nothing was measured. Show the hidden artwork first, or deselect it." };
        if (s.stats.unsupported > 0)
            return { error: "The selection contains an object Font Sync cannot read (placed image, mesh or similar), so nothing was measured. Select vector icon shapes plus live text only." };
        if (s.collected.length > 400)
            return { error: "The selection has " + s.collected.length + " paths, over the 400-path Font Sync limit, so nothing was measured. Select the icon only (plus the text)." };
        if (s.collected.length === 0) {
            if (s.stats.textFrames.length > 0)
                return { error: "Only live text is selected, so there is no icon to measure. Select the icon shapes together with the text, then click Measure or Sync." };
            return { error: "No vector shapes found in the selection, so nothing was measured. Select the icon shapes (not guides)." };
        }
        var pathItems = [], i;
        for (i = 0; i < s.collected.length; i++)
            pathItems.push(s.collected[i].item);
        var bounds = emUnionBounds(pathItems);
        if (!bounds || bounds.width < 1 || bounds.height < 1)
            return { error: "The icon selection has almost no size, so nothing was measured. Select the icon artwork itself." };
        var tol = Math.max(0.08, Math.min(0.6, bounds.height * 0.0013));
        var shapes = [], strokeWidths = [], pointsList = [],
            noPaint = 0, openFilled = 0;
        for (i = 0; i < s.collected.length; i++) {
            var it = s.collected[i].item;
            var filled = false, stroked = false, knockout = false;
            try { filled = !!it.filled; } catch (e) {}
            try { stroked = !!it.stroked; } catch (e) {}
            if (filled) {
                try { knockout = emIsKnockoutColour(it.fillColor); }
                catch (e2) {}
            }
            var pts = emCornerPointsOf(it);
            if (pts.length < 2) { noPaint++; continue; }
            if (!knockout) pointsList.push(pts);
            if (filled && it.closed) {
                var poly = emPencilFlatten(pts, true, tol);
                if (poly.length < 3) { noPaint++; continue; }
                var minY = poly[0][1], maxY = poly[0][1], j;
                for (j = 1; j < poly.length; j++) {
                    if (poly[j][1] < minY) minY = poly[j][1];
                    if (poly[j][1] > maxY) maxY = poly[j][1];
                }
                shapes.push({ poly: poly, knockout: knockout,
                              group: s.collected[i].group,
                              height: maxY - minY });
            } else if (stroked) {
                var sw = parseFloat(it.strokeWidth);
                if (sw > 0) strokeWidths.push(sw);
                else noPaint++;
            } else if (filled && !it.closed) {
                openFilled++;
            } else {
                noPaint++;
            }
        }
        var styleStats = emFontStyleStats(pointsList);
        var measure = emFontMeasure(shapes, bounds, strokeWidths,
                                    styleStats);
        if (!measure)
            return { error: "Could not find a consistent stem width in the icon shapes, so nothing was changed. Select a clearer icon (filled shapes or stroked lines), or pick a weight from the Match list manually." };
        if (openFilled > 0)
            measure.notes.push(openFilled + " open filled path(s) ignored (only closed filled shapes and stroked lines are measured).");
        if (noPaint > 0)
            measure.notes.push(noPaint + " path(s) with no fill/stroke skipped.");
        if (s.stats.clipping > 0)
            measure.notes.push(s.stats.clipping + " clipping mask(s) ignored: clipped artwork is measured in full, so check anything that was masked off.");
        if (s.stats.guides > 0)
            measure.notes.push(s.stats.guides + " guide(s) skipped.");
        return { measure: measure, bounds: bounds };
    },
    _fontMeasureText: function (m) {
        var hintWords = [];
        if (m.hints && m.hints.rounded) hintWords.push("rounded");
        if (m.hints && m.hints.geometric) hintWords.push("geometric");
        if (m.hints && m.hints.sharpHint) hintWords.push("sharp");
        var text = "Icon stem " + emFormat1(m.stem) + " pt" +
            (m.stemH !== null && m.stemV !== null ?
                " (horizontal runs " + emFormat1(m.stemH) +
                " pt, vertical runs " + emFormat1(m.stemV) + " pt)" : "") +
            ", " + Math.round(m.ratio * 1000) / 10 + "% of " + m.refKind +
            " " + emFormat1(m.refH) + " pt.\n" +
            "Target weight: " + m.weightLabel + " (" + m.targetWeight +
            "), confidence " + Math.round(m.confidence * 100) + "% (" +
            m.nearCount + " of " + m.runCount + " scanline runs agree)." +
            (hintWords.length ?
                "\nStyle hints from shape stats: " +
                hintWords.join(" + ") + " (curve segments " +
                Math.round(m.hints.curveRatio * 100) + "%, sharp corners " +
                m.hints.sharp + ")." : "") +
            "\nThis matches weight and coarse style only, not the typeface design itself.";
        if (m.notes.length) text += "\n" + m.notes.join("\n");
        return text;
    },
    _fontCurrent: function (frame) {
        try {
            var f = frame.textRange.characterAttributes.textFont;
            if (!f) return null;
            return { name: String(f.name),
                     family: String(f.family || f.name),
                     style: String(f.style || "") };
        } catch (e) { return null; }
    },
    _fontKey: function (frame) {
        try { if (frame.uuid) return "u" + frame.uuid; } catch (e) {}
        var b = [0, 0, 0, 0], contents = "";
        try { b = frame.geometricBounds; } catch (e2) {}
        try { contents = String(frame.contents).substring(0, 40); }
        catch (e3) {}
        return "k" + contents + "|" + Math.round(b[0]) + "," +
               Math.round(b[1]);
    },
    _fontCaptureOriginal: function (frame) {
        var key = this._fontKey(frame);
        if (!emFontOriginals[key]) {
            var cur = this._fontCurrent(frame);
            if (cur) emFontOriginals[key] = cur.name;
        }
    },
    _fontSet: function (frame, psName) {
        var font = null;
        try { font = app.textFonts.getByName(psName); } catch (e) {}
        if (!font) return false;
        try {
            frame.textRange.characterAttributes.textFont = font;
            return true;
        } catch (e2) { return false; }
    },
    _fontTextRefusal: function (s, action) {
        if (s.stats.textFrames.length > 0) return null;
        if (s.collected.length > 0)
            return "No live text is selected, so " + action +
                " cannot change any font. Outlined text is shapes, its font cannot be changed. Select live text (plus the icon for Measure/Sync), or type new text with the Type tool.";
        return "Select live text first, then " + action + ".";
    },

    getFonts: function () {
        try {
            var fonts = this._fontList();
            if (!fonts.length)
                return emErr("Illustrator reported no installed fonts (app.textFonts is empty), so the Match list cannot be built.");
            var textInfo = [];
            var doc = emDoc();
            if (doc) {
                var s = this._fontSelection();
                if (!s.error) {
                    var i;
                    for (i = 0; i < s.stats.textFrames.length; i++) {
                        var cur = this._fontCurrent(s.stats.textFrames[i]);
                        var contents = "";
                        try {
                            contents = String(
                                s.stats.textFrames[i].contents)
                                .substring(0, 40);
                        } catch (e) {}
                        textInfo.push({ contents: contents,
                                        font: cur ? cur.name : "",
                                        family: cur ? cur.family : "",
                                        style: cur ? cur.style : "" });
                    }
                }
            }
            var textSummary = "", ti;
            for (ti = 0; ti < textInfo.length; ti++) {
                if (ti > 0) textSummary += "; ";
                textSummary += "\"" + textInfo[ti].contents + "\" in " +
                    textInfo[ti].family + " " + textInfo[ti].style;
            }
            return emJson({ ok: true,
                message: fonts.length + " installed font style(s) loaded." +
                    (textInfo.length ?
                        " Selected text: " + textSummary + "." :
                        " Select icon + live text, then Measure or Sync."),
                fonts: fonts, text: textInfo });
        } catch (e) { return emErr("Font list failed: " + e.message); }
    },

    measureIcon: function () {
        try {
            var s = this._fontSelection();
            if (s.error) return emErr(s.error);
            var r = this._fontMeasureSelection(s);
            if (r.error) return emErr(r.error);
            var fonts = this._fontList();
            var ranked = emFontRank(fonts, r.measure.targetWeight,
                                    r.measure.hints);
            var top = ranked.slice(0, 60);
            var msg = this._fontMeasureText(r.measure) +
                "\nMatch list updated (" + fonts.length +
                " installed styles ranked, top " + top.length +
                " shown). Click a font, then Apply, or click Sync to " +
                "keep the current family and change only its weight.";
            return emJson({ ok: true, message: msg,
                            measure: { stem: r.measure.stem,
                                ratio: r.measure.ratio,
                                targetWeight: r.measure.targetWeight,
                                weightLabel: r.measure.weightLabel,
                                confidence: r.measure.confidence },
                            ranked: top, fontCount: fonts.length });
        } catch (e) { return emErr("Measure failed: " + e.message); }
    },

    syncFont: function () {
        try {
            var s = this._fontSelection();
            if (s.error) return emErr(s.error);
            var refusal = this._fontTextRefusal(s, "Sync");
            if (refusal) return emErr(refusal);
            var r = this._fontMeasureSelection(s);
            if (r.error) return emErr(r.error);
            var fonts = this._fontList();
            var lines = [], changed = 0, i;
            for (i = 0; i < s.stats.textFrames.length; i++) {
                var frame = s.stats.textFrames[i];
                var cur = this._fontCurrent(frame);
                if (!cur) {
                    lines.push("One text frame's current font could not be read, so it was left unchanged.");
                    continue;
                }
                var curInfo = emFontWeightOf(cur.family, cur.style,
                                             cur.name);
                var styles = emFontFamilyStyles(fonts, cur.family,
                                                curInfo.italic);
                if (styles.length < 2) {
                    lines.push(cur.family + " has only one installed style (" +
                        cur.style + "), so Sync cannot change its weight. " +
                        "Pick another family from the Match list and Apply it instead.");
                    continue;
                }
                var best = emFontNearestStyle(styles,
                                              r.measure.targetWeight);
                if (best.name === cur.name) {
                    lines.push(cur.family + " " + cur.style +
                        " already matches the icon target (" +
                        r.measure.weightLabel + " " +
                        r.measure.targetWeight + "), nothing changed.");
                    continue;
                }
                this._fontCaptureOriginal(frame);
                if (this._fontSet(frame, best.name)) {
                    changed++;
                    lines.push(cur.family + " " + cur.style + " -> " +
                        best.family + " " + best.style + " (weight " +
                        best.weight + ", target " +
                        r.measure.targetWeight +
                        (best.weight !== r.measure.targetWeight ?
                            ", nearest style this family has" : "") + ").");
                } else {
                    lines.push("Could not set " + best.family + " " +
                        best.style + " on one text frame, it was left unchanged.");
                }
            }
            if (changed > 0) app.redraw();
            return emOk(this._fontMeasureText(r.measure) + "\n" +
                        lines.join("\n") +
                        "\nReset restores the original font. Whole text frame(s) were set, so mixed styles inside a frame become one style.");
        } catch (e) { return emErr("Font Sync failed: " + e.message); }
    },

    applyFont: function (psName) {
        try {
            if (!psName)
                return emErr("Pick a font from the list first, then Apply.");
            var s = this._fontSelection();
            if (s.error) return emErr(s.error);
            var refusal = this._fontTextRefusal(s, "Apply");
            if (refusal) return emErr(refusal);
            var font = null;
            try { font = app.textFonts.getByName(psName); } catch (e) {}
            if (!font)
                return emErr("Font \"" + psName + "\" is not installed or Illustrator cannot load it, so nothing was changed. Click Fonts to reload the list.");
            var lines = [], changed = 0, i;
            for (i = 0; i < s.stats.textFrames.length; i++) {
                var frame = s.stats.textFrames[i];
                var cur = this._fontCurrent(frame);
                this._fontCaptureOriginal(frame);
                if (this._fontSet(frame, psName)) {
                    changed++;
                    lines.push((cur ? cur.family + " " + cur.style : "?") +
                        " -> " + font.family + " " + font.style + ".");
                }
            }
            if (!changed)
                return emErr("Could not apply " + font.family + " " +
                    font.style + " to the selected text, nothing was changed.");
            app.redraw();
            return emOk("Applied " + font.family + " " + font.style +
                " to " + changed + " text frame(s):\n" +
                lines.join("\n") +
                "\nReset restores the original font. Whole frame(s) were set, so mixed styles inside a frame become one style.");
        } catch (e) { return emErr("Apply font failed: " + e.message); }
    },

    resetFont: function () {
        try {
            var s = this._fontSelection();
            if (s.error) return emErr(s.error);
            var refusal = this._fontTextRefusal(s, "Reset");
            if (refusal) return emErr(refusal);
            var lines = [], restored = 0, missing = 0, i;
            for (i = 0; i < s.stats.textFrames.length; i++) {
                var frame = s.stats.textFrames[i];
                var key = this._fontKey(frame);
                var original = emFontOriginals[key];
                if (!original) { missing++; continue; }
                var cur = this._fontCurrent(frame);
                if (this._fontSet(frame, original)) {
                    restored++;
                    delete emFontOriginals[key];
                    lines.push((cur ? cur.family + " " + cur.style : "?") +
                        " -> back to " + original + ".");
                } else {
                    lines.push("Original font " + original +
                        " could not be set again (still installed?), frame left as-is.");
                }
            }
            if (!restored && missing > 0)
                return emErr("Nothing to reset: no original font was captured for the selected text in this session. Reset works after Sync / Apply / Weight +/- in the same Illustrator session.");
            if (restored > 0) app.redraw();
            return emOk("Reset done:\n" + lines.join("\n") +
                (missing > 0 ? "\n" + missing +
                    " frame(s) had no captured original and were left unchanged." : ""));
        } catch (e) { return emErr("Reset font failed: " + e.message); }
    },

    weightStep: function (dir) {
        try {
            dir = parseFloat(dir) < 0 ? -1 : 1;
            var s = this._fontSelection();
            if (s.error) return emErr(s.error);
            var refusal = this._fontTextRefusal(s, "Weight +/-");
            if (refusal) return emErr(refusal);
            var fonts = this._fontList();
            var lines = [], changed = 0, atLimit = 0, i;
            for (i = 0; i < s.stats.textFrames.length; i++) {
                var frame = s.stats.textFrames[i];
                var cur = this._fontCurrent(frame);
                if (!cur) {
                    lines.push("One text frame's current font could not be read, so it was left unchanged.");
                    continue;
                }
                var curInfo = emFontWeightOf(cur.family, cur.style,
                                             cur.name);
                var styles = emFontFamilyStyles(fonts, cur.family,
                                                curInfo.italic);
                var next = emFontStepStyle(styles, curInfo.weight, dir);
                if (!next) {
                    atLimit++;
                    lines.push(cur.family + " " + cur.style +
                        " is already the " +
                        (dir > 0 ? "heaviest" : "lightest") +
                        " installed style of its family (" +
                        styles.length + " style(s)), nothing changed.");
                    continue;
                }
                this._fontCaptureOriginal(frame);
                if (this._fontSet(frame, next.name)) {
                    changed++;
                    lines.push(cur.family + " " + cur.style + " -> " +
                        next.family + " " + next.style + " (weight " +
                        curInfo.weight + " -> " + next.weight + ").");
                } else {
                    lines.push("Could not set " + next.family + " " +
                        next.style + ", frame left unchanged.");
                }
            }
            if (!changed && atLimit > 0)
                return emErr(lines.join("\n"));
            if (changed > 0) app.redraw();
            return emOk("Weight " + (dir > 0 ? "+" : "-") + " done:\n" +
                        lines.join("\n") +
                        "\nSame family kept. Reset restores the original font.");
        } catch (e) { return emErr("Weight step failed: " + e.message); }
    },

    bentoGrid: function (preset, ratio, mode, primaryHex, secondaryHex,
                         bgHex, brandName) {
        try {
            var doc = emDoc();
            if (!doc) return emErr("Open a document first.");
            var presets = { agency: "Agency Editorial", behance: "Behance",
                            swiss: "Swiss", minimal: "Minimal" };
            if (!presets[preset])
                return emErr("Unknown Bento preset \"" + preset +
                             "\". Nothing was made.");
            if (ratio !== "4:5" && ratio !== "1:1" && ratio !== "16:9")
                return emErr("Unknown Bento ratio \"" + ratio +
                             "\". Use 4:5, 1:1 or 16:9. Nothing was made.");
            if (mode !== "dark" && mode !== "light")
                return emErr("Unknown Bento mode \"" + mode +
                             "\". Use dark or light. Nothing was made.");
            var fields = [["Primary", primaryHex],
                          ["Secondary", secondaryHex], ["BG", bgHex]];
            var fi;
            for (fi = 0; fi < fields.length; fi++) {
                if (fields[fi][1] && !emHexRgb(fields[fi][1]))
                    return emErr(fields[fi][0] + " colour \"" +
                        fields[fi][1] + "\" is not a valid hex code, so " +
                        "nothing was made. Use a 6-digit hex like #006A4E.");
            }
            var brand = String(brandName || "").replace(/^\s+|\s+$/g, "");
            var notes = [];
            if (!brand) {
                brand = "BRAND NAME";
                notes.push("Brand name box was empty, so the header says " +
                           "\"BRAND NAME\". Type the real name and run again.");
            }
            if (brand.length > 40) {
                brand = brand.substring(0, 40);
                notes.push("Brand name was cut to 40 characters for the header.");
            }
            var sel = emAppIconSelection(doc);
            if (sel.generated > 0)
                return emErr("That selection is on a generated Ememty layer (construction sheet, app icon, scale test, grid, Corner Sync, Pencil Sketch or an earlier Bento board), so nothing was made. Select the original logo artwork instead.");
            var items = [], guides = 0, i, j;
            for (i = 0; i < sel.items.length; i++) {
                if (sel.items[i].typename === "PathItem" &&
                    sel.items[i].guides) guides++;
                else items.push(sel.items[i]);
            }
            if (items.length === 0)
                return emErr("Select the logo first (icon + typography, or the whole wordmark). Live text thakle Type > Create Outlines kore nao.");
            for (i = 0; i < items.length; i++) {
                var layerLocked = false;
                try { layerLocked = items[i].layer && items[i].layer.locked; }
                catch (e) {}
                if (layerLocked)
                    return emErr("Part of the selection is on a locked layer, so nothing was made. Unlock it first (Layers panel).");
            }
            var bounds = emUnionBounds(items);
            if (!bounds || bounds.width < 1 || bounds.height < 1)
                return emErr("The selection has almost no size, so no Bento board was made. Select the logo artwork itself.");
            var stats = { text: 0, locked: 0, hidden: 0, guides: guides,
                          clipping: 0, unsupported: 0 };
            var paths = [];
            for (i = 0; i < items.length; i++)
                emBentoCollect(items[i], paths, stats);
            if (stats.text > 0)
                return emErr("Live text is in the selection, so nothing was made. Bento copies real logo paths: select the text, Type > Create Outlines, then click Build Bento Board again.");
            if (stats.locked > 0)
                return emErr("Part of the selection is locked, so nothing was made. Unlock it first (Object > Unlock All).");
            if (stats.hidden > 0)
                return emErr("Part of the selection is hidden, so nothing was made. Show the hidden artwork first, or deselect it.");
            if (stats.unsupported > 0)
                return emErr("The selection contains an object Bento cannot copy safely (placed image, mesh or similar), so nothing was made. Select vector logo shapes only.");
            if (paths.length === 0)
                return emErr("No vector shapes found in the selection, so nothing was made. Select the logo shapes (not guides).");
            /* A single group of letters/icon parts: work with children
               so the monogram can separate. Duplication still copies
               each child whole, nested groups survive. */
            var workItems = items;
            if (items.length === 1 && items[0].typename === "GroupItem" &&
                items[0].pageItems.length > 1) {
                workItems = [];
                for (i = 0; i < items[0].pageItems.length; i++)
                    workItems.push(items[0].pageItems[i]);
            }
            var mono = emBentoMonogram(workItems, bounds);
            var monoBounds = emUnionBounds(mono.items);
            var monoPaths = [];
            var monoStats = { text: 0, locked: 0, hidden: 0, guides: 0,
                              clipping: 0, unsupported: 0 };
            for (i = 0; i < mono.items.length; i++)
                emBentoCollect(mono.items[i], monoPaths, monoStats);
            var plan = emBentoPlan(preset, ratio, mode, primaryHex,
                                   secondaryHex, bgHex);
            var C = plan.colours;
            var patternBlock = null;
            for (i = 0; i < plan.blocks.length; i++)
                if (plan.blocks[i].kind === "pattern")
                    patternBlock = plan.blocks[i];
            var tiles = patternBlock ? patternBlock.tiles : 0;
            /* Element cap BEFORE creating anything: 8 whole-logo
               copies (primary, inverted, clearspace, construction,
               scale x4), monogram copies (monogram, app icon x3,
               pattern tiles), plus ~140 block/label/decoration
               items. */
            var estimate = 140 + 8 * paths.length +
                           (4 + tiles) * Math.max(1, monoPaths.length);
            if (estimate > 2500)
                return emErr("This board would need about " + estimate +
                    " elements (" + paths.length + " logo paths copied " +
                    "into 11 blocks, pattern " + tiles + " tiles), over " +
                    "the 2500-element cap, so nothing was made " +
                    "(Illustrator would crawl). Select a simpler logo " +
                    "or simplify the paths first (Object > Path > Simplify).");
            var paint = { gradients: 0, stroked: 0 };
            for (i = 0; i < items.length; i++) emCountPaint(items[i], paint);
            if (paint.gradients > 0)
                notes.push(paint.gradients + " gradient fill(s): kept in " +
                    "Primary/Clearspace/Scale, flattened to one colour in " +
                    "Inverted/Monogram/App Icon/Pattern. Original untouched.");
            if (stats.clipping > 0)
                notes.push(stats.clipping + " clipping mask(s) in the " +
                    "selection: copies keep the mask, check masked edges.");
            if (guides > 0)
                notes.push(guides + " guide(s) in the selection were skipped.");
            if (mono.how.indexOf("whole") === 0)
                notes.push("Monogram/App Icon/Pattern use the whole logo: " +
                    "no separable icon or first letter was found. Select " +
                    "icon + typography as separate objects for a true monogram.");
            else
                notes.push("Monogram source: " + mono.how + " (" +
                    Math.round(monoBounds.width) + "x" +
                    Math.round(monoBounds.height) + " pt of the " +
                    Math.round(bounds.width) + "x" +
                    Math.round(bounds.height) + " pt selection).");
            var aspect = bounds.width / bounds.height;
            if (aspect > 3.2)
                notes.push("Warning: the logo is " + emFormat1(aspect) +
                    ":1, very wide, so it sits small in square blocks " +
                    "(App Icon especially). That is the real proportion, " +
                    "nothing was stretched.");
            if (emContrastRatio(C.primary, C.bg) < 1.6)
                notes.push("Warning: Primary " + C.primary + " is very " +
                    "close to the board BG " + C.bg + " (contrast " +
                    emFormat1(emContrastRatio(C.primary, C.bg)) +
                    ":1). Inverted/Monogram blocks may disappear; pick a " +
                    "different Primary or BG.");
            if ((mode === "dark") !== C.dark)
                notes.push("Note: BG " + C.bg + " is " +
                    (C.dark ? "dark" : "light") + " but mode is " + mode +
                    ", so text ink was flipped to stay readable.");

            /* New artboard to the right of everything existing, so
               repeat runs never stack on an earlier board. */
            var maxRight = null, activeTop = null;
            try {
                for (i = 0; i < doc.artboards.length; i++) {
                    var r = doc.artboards[i].artboardRect;
                    if (maxRight === null || r[2] > maxRight) maxRight = r[2];
                }
                var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
                activeTop = ab[1];
                if (maxRight === null) { maxRight = ab[2]; }
            } catch (e) {}
            if (maxRight === null) { maxRight = bounds.right; activeTop = bounds.top; }
            var ox = maxRight + 80, oy = activeTop;
            var artboardName = "Bento - " + presets[preset] + " " + ratio;
            var madeArtboard = false;
            try {
                var nab = doc.artboards.add([ox, oy, ox + plan.boardW,
                                             oy - plan.boardH]);
                try { nab.name = artboardName; } catch (e) {}
                madeArtboard = true;
            } catch (e) {
                notes.push("Note: a new artboard could not be added (" +
                    e.message + "), so the board was built as a group " +
                    "to the right of the existing artboards instead.");
            }
            var baseLayerName = "Bento - Ememty Studio (" +
                presets[preset] + " " + ratio + ")";
            var layerName = baseLayerName, suffix = 2, previous = 0, taken;
            for (i = 0; i < doc.layers.length; i++)
                if (doc.layers[i].name.indexOf("Bento - Ememty Studio") === 0)
                    previous++;
            do {
                taken = false;
                for (i = 0; i < doc.layers.length; i++)
                    if (doc.layers[i].name === layerName) taken = true;
                if (taken) layerName = baseLayerName + " " + (suffix++);
            } while (taken);
            var layer = doc.layers.add();
            layer.name = layerName;
            var board = layer.groupItems.add();
            board.name = "Bento board (" + presets[preset] + ", " +
                         ratio + ", " + mode + ")";

            /* Board-coord drawing helpers (x right, y down from the
               board top-left; converted here). */
            function rect(group, x, y, w, h, fillHex, strokeHex, sw,
                          radius, name) {
                var p;
                if (radius && radius > 0.5) {
                    var rr = Math.min(radius, w / 2, h / 2);
                    p = group.pathItems.roundedRectangle(oy - y, ox + x,
                                                         w, h, rr, rr);
                } else {
                    p = group.pathItems.rectangle(oy - y, ox + x, w, h);
                }
                p.name = name || "";
                if (fillHex) { p.filled = true; p.fillColor = emHexColour(fillHex); }
                else p.filled = false;
                if (strokeHex) {
                    p.stroked = true;
                    p.strokeColor = emHexColour(strokeHex);
                    p.strokeWidth = sw || 1;
                } else p.stroked = false;
                return p;
            }
            function line(group, x1, y1, x2, y2, hex, sw, dashed, name) {
                var p = group.pathItems.add();
                p.name = name || "";
                p.setEntirePath([[ox + x1, oy - y1], [ox + x2, oy - y2]]);
                p.filled = false;
                p.stroked = true;
                p.strokeColor = emHexColour(hex);
                p.strokeWidth = sw || 1;
                if (dashed) { try { p.strokeDashes = [5, 4]; } catch (e) {} }
                return p;
            }
            function circle(group, cx, cy, r, fillHex, strokeHex, sw, name) {
                var p = group.pathItems.ellipse(oy - (cy - r), ox + cx - r,
                                                r * 2, r * 2);
                p.name = name || "";
                if (fillHex) { p.filled = true; p.fillColor = emHexColour(fillHex); }
                else p.filled = false;
                if (strokeHex) {
                    p.stroked = true;
                    p.strokeColor = emHexColour(strokeHex);
                    p.strokeWidth = sw || 1;
                } else p.stroked = false;
                return p;
            }
            function estTextW(str, size, tracking) {
                return String(str).length * size * 0.60 *
                       (1 + (tracking || 0) / 1000);
            }
            function text(group, str, x, y, size, hex, align, tracking,
                          bold, name) {
                var tf = group.textFrames.add();
                tf.name = name || "";
                tf.contents = String(str);
                var w = estTextW(str, size, tracking);
                var tx = x;
                if (align === "right") tx = x - w;
                else if (align === "centre") tx = x - w / 2;
                tf.position = [ox + tx, oy - y];
                try {
                    var ca = tf.textRange.characterAttributes;
                    ca.size = size;
                    ca.fillColor = emHexColour(hex);
                    if (tracking) ca.tracking = tracking;
                    try {
                        ca.textFont = app.textFonts.getByName(
                            bold ? "Arial-BoldMT" : "ArialMT");
                    } catch (e) {}
                } catch (e) {}
                return tf;
            }
            var recolourStats = { knockouts: 0, gradients: 0 };
            function placeLogo(group, srcItems, srcBounds, target,
                               colourHex, knockoutHex, name, opacity) {
                var g = group.groupItems.add();
                g.name = name;
                var k;
                for (k = 0; k < srcItems.length; k++) {
                    var dup = srcItems[k].duplicate(g,
                        ElementPlacement.PLACEATEND);
                    try { dup.hidden = false; } catch (e) {}
                    if (colourHex)
                        emRecolour(dup, emHexColour(colourHex),
                                   knockoutHex ? emHexColour(knockoutHex)
                                               : null,
                                   recolourStats);
                }
                var pct = target.w / srcBounds.width * 100;
                g.resize(pct, pct, true, true, true, true, pct,
                         Transformation.TOPLEFT);
                g.position = [ox + target.x, oy - target.y];
                if (opacity !== undefined && opacity !== null) {
                    try { g.opacity = opacity; } catch (e) {}
                }
                return g;
            }
            function blockLabel(group, b) {
                if (!b.label) return;
                var pad = Math.min(b.w, b.h) * b.padFrac;
                var size = Math.max(10, 12.5 * plan.scale);
                text(group, b.label, b.x + pad, b.y + pad * 0.72, size,
                     b.labelInk, "left", 260, true, "Label");
                /* Lime tick: the one studio accent, sparingly. */
                if (preset === "agency" || preset === "swiss")
                    rect(group, b.x + pad, b.y + pad * 0.72 + size + 5,
                         22 * plan.scale, 3, C.accent, "", 0, 0, "Accent tick");
            }

            rect(board, 0, 0, plan.boardW, plan.boardH, C.bg, "", 0, 0,
                 "Board background");
            var monoAspect = monoBounds.width / monoBounds.height;
            var blockNames = { header: "Header", primary: "Primary logo",
                inverted: "Inverted logo", monogram: "Monogram",
                appicon: "App icon", clearspace: "Clearspace",
                typography: "Typography", palette: "Colour palette",
                construction: "Construction", scale: "Scale / minimum",
                pattern: "Pattern" };
            for (i = 0; i < plan.blocks.length; i++) {
                var b = plan.blocks[i];
                var bg2 = board.groupItems.add();
                bg2.name = "Block " + (i < 10 ? "0" : "") + i + " - " +
                           blockNames[b.kind];
                rect(bg2, b.x, b.y, b.w, b.h, b.fill,
                     b.stroke || "", 1, plan.radius, "Block background");
                var pad = Math.min(b.w, b.h) * b.padFrac;
                var fit, k;
                if (b.kind === "header") {
                    var upper = brand.toUpperCase();
                    var nameSize = Math.min(b.h * (preset === "minimal" ?
                        0.30 : 0.44), (b.w - pad * 2) /
                        Math.max(1, upper.length * 0.62));
                    nameSize = Math.max(20, nameSize);
                    var hy = b.y + pad * 0.55;
                    rect(bg2, b.x + pad, hy + nameSize * 0.12,
                         nameSize * 0.16, nameSize * 0.16, C.accent,
                         "", 0, 0, "Accent square");
                    text(bg2, upper, b.x + pad + nameSize * 0.34, hy,
                         nameSize, C.ink, "left",
                         preset === "minimal" ? 180 : 10, true,
                         "Brand name");
                    var meta = "BRAND IDENTITY  /  " +
                        presets[preset].toUpperCase() + "  /  " + ratio;
                    text(bg2, meta, b.x + pad + nameSize * 0.36,
                         hy + nameSize + 12 * plan.scale,
                         Math.max(10, 12.5 * plan.scale), C.muted,
                         "left", 300, false, "Header meta");
                    if (preset === "agency") {
                        line(bg2, b.x + pad, b.y + b.h - 6,
                             b.x + b.w - pad, b.y + b.h - 6,
                             C.hairline, 1, false, "Header rule");
                    }
                    if (preset === "behance" || preset === "swiss" ||
                        preset === "minimal") {
                        text(bg2, "EMEMTY STUDIO", b.x + b.w - pad,
                             hy + nameSize * 0.18,
                             Math.max(10, 12.5 * plan.scale), C.muted,
                             "right", 300, true, "Studio credit");
                        line(bg2, b.x + pad, b.y + b.h - 6,
                             b.x + b.w - pad, b.y + b.h - 6,
                             C.hairline, 1, false, "Header rule");
                    }
                } else if (b.kind === "primary" || b.kind === "inverted") {
                    blockLabel(bg2, b);
                    fit = emBentoFit(b, aspect, plan, 0);
                    placeLogo(bg2, workItems, bounds, fit, b.logoColour,
                              b.fill, blockNames[b.kind] + " artwork");
                    if (b.kind === "primary" && preset === "agency") {
                        text(bg2, "01", b.x + b.w - pad,
                             b.y + pad * 0.4, b.h * 0.30,
                             emBentoMix(b.fill, C.ink, 0.16), "right",
                             0, true, "Index numeral");
                    }
                } else if (b.kind === "monogram") {
                    blockLabel(bg2, b);
                    fit = emBentoFit(b, monoAspect, plan, 0);
                    placeLogo(bg2, mono.items, monoBounds, fit,
                              b.logoColour, b.fill, "Monogram artwork");
                } else if (b.kind === "appicon") {
                    blockLabel(bg2, b);
                    var availH = b.h - 30 * plan.scale - pad;
                    var mainSize = Math.min(availH * 0.92,
                                            (b.w - pad * 2) * 0.62);
                    var baseY = b.y + b.h - pad * 0.8;
                    var sizes = [mainSize, mainSize * 0.44,
                                 mainSize * 0.26];
                    var ax = b.x + pad;
                    for (k = 0; k < sizes.length; k++) {
                        var s = sizes[k];
                        rect(bg2, ax, baseY - s, s, s, C.primary, "",
                             0, s * 0.24, "App icon tile " + (k + 1));
                        var inner = s * 0.20;
                        var mw = s - inner * 2, mh = mw / monoAspect;
                        if (mh > s - inner * 2) {
                            mh = s - inner * 2; mw = mh * monoAspect;
                        }
                        placeLogo(bg2, mono.items, monoBounds,
                            { x: ax + (s - mw) / 2,
                              y: baseY - s + (s - mh) / 2, w: mw, h: mh },
                            C.onPrimary, C.primary,
                            "App icon artwork " + (k + 1));
                        ax += s + pad * 0.45;
                    }
                } else if (b.kind === "clearspace") {
                    blockLabel(bg2, b);
                    fit = emBentoFit(b, aspect, plan,
                                     Math.min(b.w, b.h) * 0.10);
                    var xu = Math.max(10, fit.h * 0.34);
                    rect(bg2, fit.x - xu, fit.y - xu, fit.w + xu * 2,
                         fit.h + xu * 2, "", C.muted, 1, 0,
                         "Clearspace boundary");
                    var corners = [[fit.x - xu, fit.y - xu],
                        [fit.x + fit.w, fit.y - xu],
                        [fit.x - xu, fit.y + fit.h],
                        [fit.x + fit.w, fit.y + fit.h]];
                    for (k = 0; k < corners.length; k++) {
                        rect(bg2, corners[k][0], corners[k][1], xu, xu,
                             "", C.accent, 1, 0, "Clearspace x square");
                        text(bg2, "x", corners[k][0] + xu / 2,
                             corners[k][1] + xu * 0.22,
                             Math.max(9, xu * 0.55), C.muted, "centre",
                             0, false, "Clearspace x label");
                    }
                    placeLogo(bg2, workItems, bounds, fit, "", b.fill,
                              "Clearspace artwork");
                } else if (b.kind === "construction") {
                    blockLabel(bg2, b);
                    fit = emBentoFit(b, aspect, plan, 0);
                    var art = placeLogo(bg2, workItems, bounds, fit,
                                        "", b.fill, "Construction artwork");
                    emBentoOutline(art, C.muted,
                                   Math.max(0.7, 1.1 * plan.scale));
                    rect(bg2, fit.x, fit.y, fit.w, fit.h, "",
                         C.hairline, 1, 0, "Construction bounds");
                    line(bg2, fit.x + fit.w / 2, b.y + 34 * plan.scale,
                         fit.x + fit.w / 2, b.y + b.h - pad * 0.6,
                         C.hairline, 1, true, "Centre line V");
                    line(bg2, b.x + pad * 0.6, fit.y + fit.h / 2,
                         b.x + b.w - pad * 0.6, fit.y + fit.h / 2,
                         C.hairline, 1, true, "Centre line H");
                    circle(bg2, fit.x + fit.w / 2, fit.y + fit.h / 2,
                           fit.h * 0.52, "", C.muted, 1,
                           "Construction circle");
                    circle(bg2, fit.x + fit.w / 2, fit.y + fit.h / 2,
                           fit.h * 0.30, "", C.hairline, 1,
                           "Construction circle inner");
                    var anchors = [];
                    for (k = 0; k < workItems.length; k++)
                        emBentoAnchors(workItems[k], anchors, 64);
                    var sx = fit.w / bounds.width;
                    var sy = fit.h / bounds.height;
                    for (k = 0; k < anchors.length; k++) {
                        circle(bg2,
                            fit.x + (anchors[k][0] - bounds.left) * sx,
                            fit.y + (bounds.top - anchors[k][1]) * sy,
                            1.8 * plan.scale, C.accent, "", 0,
                            "Anchor point");
                    }
                } else if (b.kind === "typography") {
                    blockLabel(bg2, b);
                    var ty = b.y + 30 * plan.scale + pad * 0.55;
                    var aaSize = Math.min(b.h * 0.34, b.w * 0.26);
                    text(bg2, "Aa", b.x + pad, ty, aaSize, C.ink,
                         "left", 0, true, "Type Aa");
                    var tx2 = b.x + pad + aaSize * 1.40;
                    var tw = b.x + b.w - pad - tx2;
                    var alphaBottom = ty + aaSize;
                    if (tw > 90) {
                        var brandSize = Math.min(28 * plan.scale,
                            tw / Math.max(1, brand.length * 0.60));
                        text(bg2, brand, tx2, ty + aaSize * 0.04,
                             Math.max(13, brandSize), C.ink, "left", 0,
                             true, "Type brand");
                        var alphaLines = ["ABCDEFGHIJKLM",
                                          "NOPQRSTUVWXYZ",
                                          "abcdefghijklm 0123456789"];
                        var lineH = 18 * plan.scale;
                        var room = (b.y + b.h - pad * 0.75 -
                                    3 * 17 * plan.scale) -
                                   (ty + aaSize * 0.04 + brandSize + 12);
                        var maxLines = Math.max(1, Math.min(3,
                            Math.floor(room / lineH)));
                        for (k = 0; k < maxLines; k++) {
                            text(bg2, alphaLines[k], tx2,
                                 ty + aaSize * 0.04 + brandSize + 12 +
                                 k * lineH,
                                 Math.max(10, 12.5 * plan.scale), C.muted,
                                 "left", k < 2 ? 110 : 50, false,
                                 "Type alphabet " + (k + 1));
                        }
                        alphaBottom = ty + aaSize * 0.04 + brandSize +
                                      12 + maxLines * lineH;
                    }
                    var wy = Math.max(alphaBottom + 8 * plan.scale,
                        b.y + b.h - pad * 0.75 - 3 * 17 * plan.scale);
                    var weights = [["Regular", false], ["Medium", false],
                                   ["Bold", true]];
                    for (k = 0; k < weights.length; k++) {
                        text(bg2, brand + " " + weights[k][0], b.x + pad,
                             wy + k * 17 * plan.scale,
                             Math.max(11, 14 * plan.scale),
                             k === 2 ? C.ink : C.muted, "left", 0,
                             weights[k][1], "Type weight " + weights[k][0]);
                    }
                } else if (b.kind === "palette") {
                    blockLabel(bg2, b);
                    var swatches = [["PRIMARY", C.primary],
                                    ["SECONDARY", C.secondary],
                                    ["BACKGROUND", C.bg],
                                    ["INK", C.ink]];
                    var topY = b.y + 30 * plan.scale + pad * 0.55;
                    var availW2 = b.w - pad * 2;
                    var availH2 = b.y + b.h - pad * 0.75 - topY;
                    if (preset === "minimal") {
                        var dotR = Math.min(availH2 * 0.30,
                                            availW2 / 9);
                        for (k = 0; k < swatches.length; k++) {
                            var cx = b.x + pad + dotR +
                                     k * (availW2 / 4);
                            circle(bg2, cx, topY + dotR, dotR,
                                   swatches[k][1],
                                   swatches[k][1] === C.bg ?
                                       C.hairline : "", 1,
                                   "Palette dot " + swatches[k][0]);
                            text(bg2, swatches[k][0], cx - dotR,
                                 topY + dotR * 2 + 8,
                                 Math.max(9, 10.5 * plan.scale),
                                 C.muted, "left", 180, true,
                                 "Palette name");
                            text(bg2, swatches[k][1], cx - dotR,
                                 topY + dotR * 2 + 24,
                                 Math.max(9, 11 * plan.scale),
                                 C.ink, "left", 40, false,
                                 "Palette hex");
                        }
                    } else {
                        var barW = availW2 / swatches.length;
                        var barH = Math.max(24, availH2 - 40 * plan.scale);
                        for (k = 0; k < swatches.length; k++) {
                            var bx = b.x + pad + k * barW;
                            rect(bg2, bx, topY, barW - 3, barH,
                                 swatches[k][1],
                                 swatches[k][1] === b.fill ?
                                     C.hairline : "", 1, 0,
                                 "Palette bar " + swatches[k][0]);
                            text(bg2, swatches[k][0], bx,
                                 topY + barH + 7,
                                 Math.max(9, 10.5 * plan.scale),
                                 C.muted, "left", 160, true,
                                 "Palette name");
                            text(bg2, swatches[k][1], bx,
                                 topY + barH + 23,
                                 Math.max(9, 11.5 * plan.scale),
                                 C.ink, "left", 40, false,
                                 "Palette hex");
                        }
                    }
                } else if (b.kind === "scale") {
                    blockLabel(bg2, b);
                    var fracs = [0.40, 0.27, 0.18, 0.115];
                    var totalFrac = 0;
                    for (k = 0; k < fracs.length; k++) totalFrac += fracs[k];
                    var scaleGap = Math.max(14 * plan.scale, pad * 0.9);
                    var availW3 = b.w - pad * 2 -
                                  scaleGap * (fracs.length - 1);
                    var firstH = (availW3 * fracs[0] / totalFrac) / aspect;
                    var baseline = Math.max(
                        b.y + 44 * plan.scale + firstH,
                        Math.min(b.y + b.h - pad * 0.8 - 20 * plan.scale,
                                 b.y + (b.h + firstH) / 2 +
                                 8 * plan.scale));
                    line(bg2, b.x + pad, baseline, b.x + b.w - pad,
                         baseline, C.hairline, 1, false, "Scale baseline");
                    var cxp = b.x + pad;
                    for (k = 0; k < fracs.length; k++) {
                        var cw2 = availW3 * fracs[k] / totalFrac;
                        var ch2 = cw2 / aspect;
                        var maxCh = baseline - (b.y + 36 * plan.scale);
                        if (ch2 > maxCh) { ch2 = maxCh; cw2 = ch2 * aspect; }
                        placeLogo(bg2, workItems, bounds,
                            { x: cxp, y: baseline - ch2, w: cw2, h: ch2 },
                            "", b.fill, "Scale artwork " + (k + 1));
                        text(bg2, Math.round(cw2) + " pt", cxp,
                             baseline + 6,
                             Math.max(9, 10.5 * plan.scale), C.muted,
                             "left", 60, false, "Scale label");
                        cxp += cw2 + scaleGap;
                    }
                } else if (b.kind === "pattern") {
                    blockLabel(bg2, b);
                    var cols = b.tileCols, rows = b.tileRows;
                    var cellW = b.w / cols;
                    var cellH = (b.h - 26 * plan.scale) / rows;
                    var tileColour = b.logoColour || C.primary;
                    for (var ry = 0; ry < rows; ry++) {
                        for (var rx = 0; rx < cols; rx++) {
                            var cellX = b.x + rx * cellW;
                            var cellY = b.y + 26 * plan.scale +
                                        ry * cellH;
                            var tw2 = cellW * 0.52, th2 = tw2 / monoAspect;
                            if (th2 > cellH * 0.62) {
                                th2 = cellH * 0.62; tw2 = th2 * monoAspect;
                            }
                            placeLogo(bg2, mono.items, monoBounds,
                                { x: cellX + (cellW - tw2) / 2,
                                  y: cellY + (cellH - th2) / 2,
                                  w: tw2, h: th2 },
                                tileColour, b.fill,
                                "Pattern tile " + (ry * cols + rx + 1),
                                (rx + ry) % 2 === 0 ? 100 : 48);
                        }
                    }
                }
            }
            if (recolourStats.knockouts > 0)
                notes.push(recolourStats.knockouts + " white counter/" +
                    "knockout path(s) set to each block colour so " +
                    "counters stay open in recoloured copies.");
            if (previous > 0)
                notes.push(previous + " earlier Bento board(s) kept; this " +
                    "one is on its own artboard to the right.");
            notes.push("Every block is an editable named group on layer \"" +
                layerName + "\" - move, resize or delete blocks freely. " +
                "Text uses Arial as a placeholder; change the font to " +
                "the brand font. Original logo untouched.");
            app.redraw();
            return emOk("Bento board created: " + presets[preset] + ", " +
                ratio + " (" + plan.boardW + "x" + plan.boardH + " pt), " +
                mode + " mode, 11 blocks (primary, inverted, monogram, " +
                "app icon, clearspace, typography, palette, construction, " +
                "scale, pattern + header)" +
                (madeArtboard ? " on new artboard \"" + artboardName +
                                "\"" : " as a group (no artboard)") +
                ". Pattern " + tiles + " tiles, about " + estimate +
                " elements. Original untouched." +
                (notes.length ? "\n" + notes.join("\n") : ""));
        } catch (e) { return emErr("Bento Grid failed: " + e.message); }
    },

    gridMaker: function (style, count, gap, subline, fitArtboard, output, colourHex) {
        try {
            var doc = emDoc();
            if (!doc) return emErr("Open a document first.");
            var styles = ["square", "dotted", "graph", "diagonal30",
                          "diagonal45", "diagonal60", "circleCross",
                          "golden", "editorial", "isometric", "hex", "radial"];
            var styleOk = false, si;
            for (si = 0; si < styles.length; si++)
                if (styles[si] === style) styleOk = true;
            if (!styleOk)
                return emErr("Unknown grid style \"" + style + "\". Nothing was made.");
            var notes = [];
            count = parseInt(count, 10);
            if (isNaN(count)) count = 8;
            if (count < 1 || count > 100) {
                count = Math.max(1, Math.min(100, count));
                notes.push("Count was clamped to " + count + " (allowed 1-100).");
            }
            gap = parseFloat(gap);
            if (isNaN(gap) || gap < 0) gap = 0;
            var gapApplies = (style === "square" || style === "graph");
            if (gap > 0 && !gapApplies)
                notes.push("Gap only applies to Square/Graph, so " + gap +
                           " pt was ignored for " + style + ".");
            var rect, source;
            var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
            if (fitArtboard) {
                rect = { left: ab[0], top: ab[1], right: ab[2], bottom: ab[3] };
                source = "fit to artboard";
            } else {
                var sel = emAppIconSelection(doc);
                var items = [], ii;
                for (ii = 0; ii < sel.items.length; ii++)
                    if (!sel.items[ii].guides) items.push(sel.items[ii]);
                if (items.length === 0) {
                    if (sel.generated > 0)
                        return emErr("That selection is on a generated Ememty layer (grid, app icon, scale test or construction sheet), so nothing was made. Select the original logo, or tick Fit to artboard.");
                    return emErr("Select the logo, or tick Fit to artboard.");
                }
                var b = emUnionBounds(items);
                if (!b || (b.width < 0.01 && b.height < 0.01))
                    return emErr("The selection has no size, so no grid was made. Select the logo artwork.");
                var padG = Math.max(20, Math.max(b.width, b.height) * 0.2);
                rect = { left: b.left - padG, top: b.top + padG,
                         right: b.right + padG, bottom: b.bottom - padG };
                source = "logo grid around selection (+" +
                         Math.round(padG) + " pt)";
                if (rect.left < ab[0] || rect.top > ab[1] ||
                    rect.right > ab[2] || rect.bottom < ab[3])
                    notes.push("Note: the grid extends beyond the active artboard because the selection is near its edge.");
            }
            if (rect.right - rect.left < 1 || rect.top - rect.bottom < 1)
                return emErr("The grid area is too small. Nothing was made.");
            var built = emGridSegments(style, rect, count, gapApplies ? gap : 0, !!subline);
            if (built.error) return emErr(built.error + " Nothing was made.");
            var segments = built.segments;
            if (built.detail) notes.push(built.detail);
            if (built.dense)
                notes.push("Warning: spacing is under 2 pt, so the grid will look like a solid wash at normal zoom. Lower the count if that was not intended.");
            var colourValid = /^[0-9a-fA-F]{6}$/.test(String(colourHex || "").replace(/^#/, ""));
            var colour = emHexColour(colourValid ? colourHex : "#9A9A9A");
            if (output !== "guide" && colourValid) {
                var lum = (0.299 * colour.red + 0.587 * colour.green +
                           0.114 * colour.blue) / 255;
                if (lum > 0.92)
                    notes.push("Warning: that grid colour is near-white and will be almost invisible on a white artboard.");
            }
            /* Repeat runs: grid must stay aligned, so it cannot offset like
               scale test. Name each layer by style/count, number repeats,
               and say the old layer is still there instead of stacking
               identical unnamed layers silently. */
            var baseName = "Grid Maker - Ememty Studio (" + style + " " + count + ")";
            var layerName = baseName, suffix = 2, previous = 0, li, taken;
            for (li = 0; li < doc.layers.length; li++)
                if (doc.layers[li].name.indexOf("Grid Maker - Ememty Studio") === 0)
                    previous++;
            do {
                taken = false;
                for (li = 0; li < doc.layers.length; li++)
                    if (doc.layers[li].name === layerName) taken = true;
                if (taken) layerName = baseName + " " + (suffix++);
            } while (taken);
            if (previous > 0)
                notes.push(previous + " earlier grid layer(s) kept underneath. Hide or delete them in the Layers panel if you only want this one.");
            var layer = doc.layers.add();
            layer.name = layerName;
            var group = layer.groupItems.add();
            group.name = "Grid (" + style + " " + count +
                         (output === "guide" ? ", guides" : ", editable") + ")";
            var guideFailures = 0, i;
            for (i = 0; i < segments.length; i++) {
                var seg = segments[i];
                var p;
                if (seg.type === "dot") {
                    p = group.pathItems.ellipse(seg.y + seg.r, seg.x - seg.r,
                                                seg.r * 2, seg.r * 2);
                    p.stroked = false; p.filled = true; p.fillColor = colour;
                } else if (seg.type === "circle") {
                    p = group.pathItems.ellipse(seg.cy + seg.r, seg.cx - seg.r,
                                                seg.r * 2, seg.r * 2);
                    p.filled = false; p.stroked = true;
                    p.strokeColor = colour; p.strokeWidth = 0.5;
                } else {
                    p = group.pathItems.add();
                    p.setEntirePath([[seg.x1, seg.y1], [seg.x2, seg.y2]]);
                    p.filled = false; p.stroked = true;
                    p.strokeColor = colour; p.strokeWidth = 0.5;
                }
                if (output === "guide") {
                    try { p.guides = true; } catch (e) {}
                    if (!p.guides) guideFailures++;
                }
            }
            if (output === "guide") {
                if (guideFailures > 0)
                    notes.push("Warning: " + guideFailures + " element(s) could not be turned into guides and are normal editable paths that WILL print. Check the layer before exporting.");
                else
                    notes.push("Guides do not print or export. Their colour comes from Illustrator guide preferences, not the colour picker.");
            } else {
                notes.push("Builder paths are grouped on their own layer and WILL print/export. Hide or delete the layer before final export.");
            }
            app.redraw();
            return emOk("Grid created (" + style + ", " + segments.length +
                " elements, " + source + " " +
                Math.round(rect.right - rect.left) + "x" +
                Math.round(rect.top - rect.bottom) + " pt) on layer \"" +
                layerName + "\"" +
                (output === "guide" ? " as guides." : ", fully editable.") +
                (notes.length ? "\n" + notes.join("\n") : ""));
        } catch (e) { return emErr("Grid maker failed: " + e.message); }
    },

    /* 12. Mockup Board: selected mockups on ONE new page/artboard.
       Each top-level selected item is one mockup; copies are fitted
       (contain, never cropped/distorted) into grid cells. */
    mockupBoard: function (colsOpt, ratio, bgHex, title) {
        try {
            var doc = emDoc();
            if (!doc) return emErr("Open a document first.");
            var items = [], i;
            if (doc.selection) {
                for (i = 0; i < doc.selection.length; i++) {
                    var it = doc.selection[i];
                    try { if (it.guides) continue; } catch (e) {}
                    items.push(it);
                }
            }
            if (items.length === 1 && items[0].typename === "GroupItem" &&
                items[0].pageItems.length > 1) {
                var children = [];
                for (i = 0; i < items[0].pageItems.length; i++)
                    children.push(items[0].pageItems[i]);
                items = children;
            }
            if (items.length === 0)
                return emErr("Select the mockups first (each mockup one object/group), then click Make 1-Page Mockup Board.");
            if (items.length > 24)
                return emErr(items.length + " mockups selected, max 24 on one page so each stays readable. Select fewer.");
            var boundsList = [];
            for (i = 0; i < items.length; i++) {
                var b = emBounds(items[i]);
                if (!b || b.width < 0.01 || b.height < 0.01)
                    return emErr("One selected mockup has no size, so nothing was made.");
                boundsList.push(b);
            }
            /* Reading order: top row first, then left to right. */
            var order = [];
            for (i = 0; i < items.length; i++) order.push(i);
            order.sort(function (a, b2) {
                var dy = boundsList[b2].cy - boundsList[a].cy;
                var rowTol = Math.min(boundsList[a].height,
                                      boundsList[b2].height) * 0.5;
                if (Math.abs(dy) > rowTol) return dy;
                return boundsList[a].cx - boundsList[b2].cx;
            });
            var plan = emMockupPlan(items.length, colsOpt, ratio);
            var maxRight = null, activeTop = null;
            for (i = 0; i < doc.artboards.length; i++) {
                var r = doc.artboards[i].artboardRect;
                if (maxRight === null || r[2] > maxRight) maxRight = r[2];
            }
            var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
            activeTop = ab[1];
            if (maxRight === null) maxRight = ab[2];
            var ox = maxRight + 80, oy = activeTop;
            var madeArtboard = false, notes = [];
            try {
                var nab = doc.artboards.add([ox, oy, ox + plan.boardW,
                                             oy - plan.boardH]);
                try { nab.name = "Mockup Board " + ratio; } catch (e) {}
                madeArtboard = true;
            } catch (e) {
                notes.push("Note: a new artboard could not be added, so the board was built to the right instead.");
            }
            var layer = doc.layers.add();
            layer.name = "Mockup Board - Ememty Studio";
            var board = layer.groupItems.add();
            board.name = "Mockup board (" + items.length + " mockups, " + ratio + ")";
            var bg = board.pathItems.rectangle(oy, ox, plan.boardW, plan.boardH);
            bg.name = "Background"; bg.stroked = false; bg.filled = true;
            bg.fillColor = emHexColour(bgHex || "#111111");
            var dark = emBentoOnColour(bgHex || "#111111") === "#FFFFFF";
            var inkHex = dark ? "#F5F3EC" : "#141414";
            var titleTf = board.textFrames.add();
            titleTf.name = "Title";
            titleTf.contents = String(title || "MOCKUPS");
            titleTf.position = [ox + plan.margin, oy - plan.margin - 34];
            try {
                var ca = titleTf.textRange.characterAttributes;
                ca.size = 34; ca.fillColor = emHexColour(inkHex);
                try { ca.textFont = app.textFonts.getByName("Arial-BoldMT"); } catch (e) {}
            } catch (e) {}
            for (i = 0; i < order.length; i++) {
                var idx = order[i];
                var col = i % plan.cols, row = Math.floor(i / plan.cols);
                var cellX = ox + plan.margin + col * (plan.cellW + plan.gap);
                var cellTop = oy - plan.margin - plan.titleH -
                              row * (plan.cellH + plan.gap);
                var src = boundsList[idx];
                var scale = Math.min(plan.cellW / src.width,
                                     plan.cellH / src.height);
                var g = board.groupItems.add();
                g.name = "Mockup " + (i + 1);
                var dup = items[idx].duplicate(g, ElementPlacement.PLACEATEND);
                try { dup.hidden = false; } catch (e) {}
                var pct = scale * 100;
                g.resize(pct, pct, true, true, true, true, pct,
                         Transformation.TOPLEFT);
                var gb = emBounds(g);
                var targetCx = cellX + plan.cellW / 2;
                var targetCy = cellTop - plan.cellH / 2;
                g.translate(targetCx - gb.cx, targetCy - gb.cy);
                var lab = board.textFrames.add();
                lab.name = "Label " + (i + 1);
                lab.contents = (i + 1 < 10 ? "0" : "") + (i + 1);
                lab.position = [cellX, cellTop - 18];
                try {
                    var la = lab.textRange.characterAttributes;
                    la.size = 15; la.fillColor = emHexColour(inkHex);
                    try { la.textFont = app.textFonts.getByName("Arial-BoldMT"); } catch (e) {}
                } catch (e) {}
            }
            app.redraw();
            return emOk("Mockup board created: " + items.length +
                " mockups on one " + ratio + " page (" + plan.cols +
                " column x " + plan.rows + " row)" +
                (madeArtboard ? ", new artboard" : "") +
                ". Originals untouched, nothing cropped." +
                (notes.length ? "\n" + notes.join("\n") : ""));
        } catch (e) { return emErr("Mockup board failed: " + e.message); }
    },
    logoExportPack: function (brand, formatsCsv, coloursCsv) {
        try {
            if (!app.documents.length) return emErr("Age document khulo.");
            var doc = app.activeDocument;
            var sel = doc.selection;
            if (!sel || !sel.length) return emErr("Logo variation gula select koro age.");
            if (sel.length > 10) return emErr(sel.length + " ta select hoise, max 10 variation.");
            var formats = formatsCsv.split(","), colours = coloursCsv.split(",");
            if (!formats[0]) return emErr("Ekta format choose koro.");
            if (!colours[0]) return emErr("Ekta colour version choose koro.");
            var base = Folder.selectDialog("Logo pack kothay save hobe?");
            if (!base) return emErr("Folder choose kora hoi nai, export bondho.");
            var safeBrand = brand.replace(/[^A-Za-z0-9_-]+/g, "-");
            var root = new Folder(base.fsName + "/" + safeBrand + "-Logo-Pack");
            if (!root.exists) root.create();
            var count = 0;
            for (var v = 0; v < sel.length; v++) {
                for (var c = 0; c < colours.length; c++) {
                    var tmp = app.documents.add(DocumentColorSpace.RGB, 1000, 1000);
                    var copy = sel[v].duplicate(tmp, ElementPlacement.PLACEATBEGINNING);
                    if (colours[c] !== "original") {
                        var col = emHexColour(colours[c] === "black" ? "#111111" : "#FFFFFF");
                        emRecolour(copy, col, null, null);
                    }
                    var b = copy.visibleBounds;
                    var w = b[2] - b[0], ht = b[1] - b[3];
                    tmp.artboards[0].artboardRect = [b[0] - 20, b[1] + 20, b[2] + 20, b[3] - 20];
                    for (var f = 0; f < formats.length; f++) {
                        var dir = new Folder(root.fsName + "/" + formats[f].toUpperCase() + "/" + colours[c]);
                        if (!dir.exists) { dir.parent.create(); dir.create(); }
                        var name = safeBrand + "-logo-" + (v + 1) + "-" + colours[c];
                        var file = new File(dir.fsName + "/" + name + "." + formats[f]);
                        if (formats[f] === "png") {
                            var po = new ExportOptionsPNG24();
                            po.transparency = true; po.artBoardClipping = true;
                            po.horizontalScale = 300; po.verticalScale = 300;
                            tmp.exportFile(file, ExportType.PNG24, po);
                        } else if (formats[f] === "svg") {
                            var so = new ExportOptionsSVG();
                            so.embedRasterImages = true; so.fontSubsetting = SVGFontSubsetting.None;
                            tmp.exportFile(file, ExportType.SVG, so);
                        } else if (formats[f] === "pdf") {
                            tmp.saveAs(file, new PDFSaveOptions());
                        } else if (formats[f] === "eps") {
                            tmp.saveAs(file, new EPSSaveOptions());
                        }
                        count++;
                    }
                    tmp.close(SaveOptions.DONOTSAVECHANGES);
                }
            }
            app.activeDocument = doc;
            return emOk("Logo pack ready: " + count + " file export hoise. Folder: " + root.fsName);
        } catch (e) { return emErr("Export failed: " + e.message); }
    }
};

/* Recolour to the icon colour, except near-white knockout/counter
   paths which take the BG colour (Day 4: the Tutor o counter filled
   in solid before). Gradient fills are counted so the panel can say
   they were flattened instead of doing it silently. */
function emRecolour(item, colour, bgColour, stats) {
    var k;
    try {
        if (item.typename === "PathItem") {
            if (!item.guides && !item.clipping) {
                if (item.filled) {
                    if (bgColour && emIsKnockoutColour(item.fillColor)) {
                        item.fillColor = bgColour;
                        if (stats) stats.knockouts++;
                    } else {
                        if (stats && item.fillColor &&
                            item.fillColor.typename === "GradientColor")
                            stats.gradients++;
                        item.fillColor = colour;
                    }
                }
                if (item.stroked) {
                    if (bgColour && emIsKnockoutColour(item.strokeColor)) {
                        item.strokeColor = bgColour;
                        if (stats) stats.knockouts++;
                    } else {
                        if (stats && item.strokeColor &&
                            item.strokeColor.typename === "GradientColor")
                            stats.gradients++;
                        item.strokeColor = colour;
                    }
                }
            }
        } else if (item.typename === "CompoundPathItem") {
            try { item.fillColor = colour; } catch (eC) {}
            for (k = 0; k < item.pathItems.length; k++)
                emRecolour(item.pathItems[k], colour, bgColour, stats);
            if (item.pathItems.length > 0)
                emRecolour(item.pathItems[0], colour, bgColour, stats);
        } else if (item.typename === "GroupItem") {
            for (k = 0; k < item.pageItems.length; k++)
                emRecolour(item.pageItems[k], colour, bgColour, stats);
        }
    } catch (e) {}
}

/* Pure grid geometry (Day 6). Returns {segments, error, detail, dense}:
   {type:"line",x1,y1,x2,y2} | {type:"dot",x,y,r} | {type:"circle",cx,cy,r}
   Count meaning: columns (square/graph/dotted, rows derived so cells stay
   near-square), perpendicular spacing = width/count (diagonal), rings
   (circleCross). Old code: dotted used count on BOTH axes (135x168.8pt
   step on a 1080x1350 artboard, 100x43.6 around the Tutor logo),
   diagonals were 17 unclipped lines of diagonal length with 10 of 17
   fully outside the rect, graph missed its centre line, gap 200 made
   negative cells, and dotted count 100 + subline made 20,201 paths. */
function emGridClipLine(x1, y1, x2, y2, rect) {
    var dx = x2 - x1, dy = y2 - y1, t0 = 0, t1 = 1, i, p, q, t;
    var ps = [-dx, dx, -dy, dy];
    var qs = [x1 - rect.left, rect.right - x1, y1 - rect.bottom, rect.top - y1];
    for (i = 0; i < 4; i++) {
        p = ps[i]; q = qs[i];
        if (p === 0) { if (q < 0) return null; }
        else {
            t = q / p;
            if (p < 0) { if (t > t0) t0 = t; }
            else { if (t < t1) t1 = t; }
            if (t0 > t1) return null;
        }
    }
    return { type: "line", x1: x1 + dx * t0, y1: y1 + dy * t0,
             x2: x1 + dx * t1, y2: y1 + dy * t1 };
}

function emGridSegments(style, rect, count, gap, subline) {
    var CAP = 2500;
    var segs = [];
    var w = rect.right - rect.left, h = rect.top - rect.bottom;
    var i, j;
    function fmt1(v) { return Math.round(v * 10) / 10; }
    function capError(n, what) {
        return { segments: [], error: "That would create " + n + " " + what +
                 ", over the " + CAP + " element safety cap (Illustrator " +
                 "would crawl and the file would bloat). Lower the count" +
                 (subline ? " or turn Subline off" : "") + "." };
    }

    if (style === "dotted") {
        var stepX = w / count;
        var rowsD = Math.max(1, Math.round(h / stepX));
        var stepY = h / rowsD;
        var div = subline ? 2 : 1;
        var est = (count * div + 1) * (rowsD * div + 1);
        if (est > CAP) return capError(est, "dot paths");
        var r = Math.max(0.35, Math.min(1, Math.min(stepX, stepY) / div / 12));
        for (i = 0; i <= count * div; i++)
            for (j = 0; j <= rowsD * div; j++)
                segs.push({ type: "dot", x: rect.left + i * stepX / div,
                            y: rect.bottom + j * stepY / div, r: r });
        return { segments: segs,
                 detail: "Dots " + (count * div + 1) + " x " + (rowsD * div + 1) +
                         ", step " + fmt1(stepX / div) + " x " + fmt1(stepY / div) + " pt.",
                 dense: Math.min(stepX, stepY) / div < 2 };
    }
    if (style === "circleCross") {
        var cx = (rect.left + rect.right) / 2, cy = (rect.top + rect.bottom) / 2;
        var maxR = Math.min(w, h) / 2;
        for (i = 1; i <= count; i++) {
            segs.push({ type: "circle", cx: cx, cy: cy, r: maxR * i / count });
            if (subline && i < count)
                segs.push({ type: "circle", cx: cx, cy: cy, r: maxR * (i + 0.5) / count });
        }
        /* Cross runs to the rect edges (centre lines), not just the
           outer circle diameter as before. */
        segs.push({ type: "line", x1: rect.left, y1: cy, x2: rect.right, y2: cy });
        segs.push({ type: "line", x1: cx, y1: rect.bottom, x2: cx, y2: rect.top });
        return { segments: segs,
                 detail: count + " rings, ring spacing " + fmt1(maxR / count) +
                         " pt, cross through the centre to the edges.",
                 dense: maxR / count < 2 };
    }
    if (style.indexOf("diagonal") === 0) {
        var angle = parseFloat(style.replace("diagonal", "")) || 45;
        var rad = angle * Math.PI / 180;
        var dx = Math.cos(rad), dy = Math.sin(rad);
        var nx = -dy, ny = dx;
        var spacing = w / count;
        var cx2 = (rect.left + rect.right) / 2, cy2 = (rect.top + rect.bottom) / 2;
        var maxOff = (Math.abs(w * nx) + Math.abs(h * ny)) / 2;
        var diag = Math.sqrt(w * w + h * h);
        var offsets = [], k = 0;
        while (k * spacing <= maxOff + 0.001) {
            offsets.push(k * spacing);
            if (k > 0) offsets.push(-k * spacing);
            k++;
        }
        if (subline) {
            var base = offsets.slice();
            for (i = 0; i < base.length; i++)
                if (base[i] + spacing / 2 <= maxOff + 0.001)
                    offsets.push(base[i] + spacing / 2);
        }
        if (offsets.length > CAP) return capError(offsets.length, "lines");
        for (i = 0; i < offsets.length; i++) {
            var bx = cx2 + nx * offsets[i], by = cy2 + ny * offsets[i];
            var clipped = emGridClipLine(bx - dx * diag / 2, by - dy * diag / 2,
                                         bx + dx * diag / 2, by + dy * diag / 2, rect);
            if (clipped) {
                var len = Math.sqrt(Math.pow(clipped.x2 - clipped.x1, 2) +
                                    Math.pow(clipped.y2 - clipped.y1, 2));
                if (len > 0.01) segs.push(clipped);
            }
        }
        return { segments: segs,
                 detail: "Diagonal " + angle + " degrees, line spacing " +
                         fmt1(spacing / (subline ? 2 : 1)) +
                         " pt, clipped to the grid area.",
                 dense: spacing / (subline ? 2 : 1) < 2 };
    }

    /* Unique grids (v2.7.1): original Ememty presets, not copied from
       any plugin. Golden = phi divisions from both edges, Editorial =
       unequal Swiss-style columns/rows, Isometric = 30/90/150 lattice,
       Hex = tiled hexagon outlines, Radial = rings + sunburst rays. */
    if (style === "golden" || style === "editorial" ||
        style === "isometric" || style === "hex" || style === "radial") {
        function uV(x) { segs.push({type:"line",x1:x,y1:rect.bottom,x2:x,y2:rect.top}); }
        function uH(y) { segs.push({type:"line",x1:rect.left,y1:y,x2:rect.right,y2:y}); }
        function uClip(x1,y1,x2,y2) {
            var c = emGridClipLine(x1,y1,x2,y2,rect);
            if (c) {
                var len = Math.sqrt(Math.pow(c.x2-c.x1,2)+Math.pow(c.y2-c.y1,2));
                if (len > 0.01) segs.push(c);
            }
        }
        if (style === "golden") {
            var phi = 1.6180339887, fracsG = [0,1], gi, gf, seenG = {};
            for (gi = 1; gi <= count; gi++) {
                gf = 1 - Math.pow(phi, -gi);
                fracsG.push(gf); fracsG.push(1-gf);
            }
            if (subline) fracsG.push(0.5);
            fracsG.sort(function(a,b){ return a-b; });
            var uniqG = [];
            for (gi = 0; gi < fracsG.length; gi++) {
                var keyG = Math.round(fracsG[gi]*100000);
                if (!seenG[keyG]) { seenG[keyG]=1; uniqG.push(fracsG[gi]); }
            }
            if (uniqG.length*2 > CAP) return capError(uniqG.length*2,"lines");
            for (gi = 0; gi < uniqG.length; gi++) {
                uV(rect.left + w*uniqG[gi]);
                uH(rect.bottom + h*uniqG[gi]);
            }
            return {segments:segs, detail:"Golden ratio grid, "+uniqG.length+
                    " divisions each way (phi 1.618).", dense:false};
        }
        if (style === "editorial") {
            var wPat=[2,1,3,1,2,4,1,2], hPat=[1,2,1,3,1,2];
            var rowsE=Math.max(2,Math.min(24,Math.round(count*h/Math.max(w,1)*0.6)));
            var sumW=0,sumH=0,ei;
            for(ei=0;ei<count;ei++) sumW+=wPat[ei%wPat.length];
            for(ei=0;ei<rowsE;ei++) sumH+=hPat[ei%hPat.length];
            if(count+rowsE+2>CAP) return capError(count+rowsE+2,"lines");
            var acc=0; uV(rect.left);
            for(ei=0;ei<count;ei++){ acc+=wPat[ei%wPat.length]; uV(rect.left+w*acc/sumW); }
            acc=0; uH(rect.bottom);
            for(ei=0;ei<rowsE;ei++){ acc+=hPat[ei%hPat.length]; uH(rect.bottom+h*acc/sumH); }
            if(subline){ uV((rect.left+rect.right)/2); uH((rect.bottom+rect.top)/2); }
            return {segments:segs, detail:"Editorial asymmetric grid, "+count+
                    " unequal columns x "+rowsE+" unequal rows.", dense:false};
        }
        if (style === "isometric") {
            var angles=[30,90,150], spacingI=w/count, ai,oi;
            var cxI=(rect.left+rect.right)/2, cyI=(rect.top+rect.bottom)/2;
            var diagI=Math.sqrt(w*w+h*h);
            for(ai=0;ai<angles.length;ai++){
                var radI=angles[ai]*Math.PI/180;
                var dxI=Math.cos(radI), dyI=Math.sin(radI);
                var nxI=-dyI, nyI=dxI;
                var maxOffI=(Math.abs(w*nxI)+Math.abs(h*nyI))/2;
                var stepsI=Math.floor(maxOffI/spacingI);
                if(segs.length+(stepsI*2+1)>CAP) return capError(segs.length+stepsI*2+1,"lines");
                for(oi=-stepsI;oi<=stepsI;oi++){
                    var bxI=cxI+nxI*oi*spacingI, byI=cyI+nyI*oi*spacingI;
                    uClip(bxI-dxI*diagI/2,byI-dyI*diagI/2,bxI+dxI*diagI/2,byI+dyI*diagI/2);
                    if(subline && oi<stepsI){
                        var bxS=cxI+nxI*(oi+0.5)*spacingI, byS=cyI+nyI*(oi+0.5)*spacingI;
                        uClip(bxS-dxI*diagI/2,byS-dyI*diagI/2,bxS+dxI*diagI/2,byS+dyI*diagI/2);
                    }
                }
            }
            return {segments:segs, detail:"Isometric grid 30/90/150 degrees, spacing "+
                    fmt1(spacingI/(subline?2:1))+" pt.", dense:spacingI/(subline?2:1)<2};
        }
        if (style === "hex") {
            var rHex=w/(count*1.5+0.5);
            var stepHX=1.5*rHex, stepHY=Math.sqrt(3)*rHex;
            var colsH=Math.ceil(w/stepHX)+2, rowsH=Math.ceil(h/stepHY)+2;
            var estH=colsH*rowsH*6;
            if(estH>CAP) return capError(estH,"hex edge paths");
            var hx,hy,hi;
            for(hx=-1;hx<colsH;hx++){
                for(hy=-1;hy<rowsH;hy++){
                    var ccx=rect.left+hx*stepHX;
                    var ccy=rect.bottom+hy*stepHY+((hx%2!==0)?stepHY/2:0);
                    for(hi=0;hi<6;hi++){
                        var a1=hi*Math.PI/3, a2=(hi+1)*Math.PI/3;
                        uClip(ccx+rHex*Math.cos(a1),ccy+rHex*Math.sin(a1),
                              ccx+rHex*Math.cos(a2),ccy+rHex*Math.sin(a2));
                    }
                }
            }
            return {segments:segs, detail:"Hex lattice, hex radius "+fmt1(rHex)+
                    " pt, clipped to the grid area.", dense:rHex<2};
        }
        /* radial */
        var cxR=(rect.left+rect.right)/2, cyR=(rect.top+rect.bottom)/2;
        var maxRR=Math.min(w,h)/2;
        var rays=Math.max(8,Math.min(72,count*3));
        var estR=count+rays+(subline?count+rays:0);
        if(estR>CAP) return capError(estR,"elements");
        var ri;
        for(ri=1;ri<=count;ri++){
            segs.push({type:"circle",cx:cxR,cy:cyR,r:maxRR*ri/count});
            if(subline && ri<count)
                segs.push({type:"circle",cx:cxR,cy:cyR,r:maxRR*(ri+0.5)/count});
        }
        var diagR=Math.sqrt(w*w+h*h);
        for(ri=0;ri<rays;ri++){
            var angR=ri*2*Math.PI/rays;
            uClip(cxR,cyR,cxR+Math.cos(angR)*diagR,cyR+Math.sin(angR)*diagR);
            if(subline){
                var angS=(ri+0.5)*2*Math.PI/rays;
                uClip(cxR,cyR,cxR+Math.cos(angS)*diagR,cyR+Math.sin(angS)*diagR);
            }
        }
        return {segments:segs, detail:"Radial sunburst, "+count+" rings x "+
                rays+" rays.", dense:maxRR/count<2};
    }

    // square / graph: count columns, optional gutter gap, rows derived
    if (gap > 0 && count > 1) {
        var maxGap = Math.floor((w - count * 4) / (count - 1));
        if (gap > maxGap)
            return { segments: [], error: "Gap " + gap + " pt is too large for " +
                     count + " columns in " + Math.round(w) + " pt (cells would " +
                     "vanish). Use gap " + Math.max(0, maxGap) + " pt or less, " +
                     "or fewer columns." };
    }
    var cellW = (w - gap * (count - 1)) / count;
    var rows = Math.max(1, Math.round(h / (cellW + gap)));
    if (gap > 0 && rows > 1) {
        var maxGapY = Math.floor((h - rows * 4) / (rows - 1));
        if (gap > maxGapY)
            return { segments: [], error: "Gap " + gap + " pt is too large for " +
                     rows + " rows in " + Math.round(h) + " pt. Use gap " +
                     Math.max(0, maxGapY) + " pt or less." };
    }
    var cellH = (h - gap * (rows - 1)) / rows;
    /* Graph = quarter divisions INCLUDING the centre (old code skipped
       it, leaving a double-width gap mid-cell); subline on graph adds
       eighths, on square adds the centre line. */
    var fracs = [];
    if (style === "graph") {
        fracs = [0.25, 0.5, 0.75];
        if (subline) fracs = fracs.concat([0.125, 0.375, 0.625, 0.875]);
    } else if (subline) fracs = [0.5];
    var estLines = (count + 1) + (gap > 0 ? Math.max(0, count - 1) : 0) +
                   count * fracs.length +
                   (rows + 1) + (gap > 0 ? Math.max(0, rows - 1) : 0) +
                   rows * fracs.length;
    if (estLines > CAP) return capError(estLines, "lines");
    function vLine(x) { segs.push({ type: "line", x1: x, y1: rect.bottom, x2: x, y2: rect.top }); }
    function hLine(y) { segs.push({ type: "line", x1: rect.left, y1: y, x2: rect.right, y2: y }); }
    for (i = 0; i <= count; i++) {
        var x = rect.left + i * (cellW + gap) - (i > 0 ? gap : 0);
        if (i === count) x = rect.right;
        vLine(x);
        if (gap > 0 && i > 0 && i < count) vLine(x - gap);
        if (i < count)
            for (j = 0; j < fracs.length; j++)
                vLine(rect.left + i * (cellW + gap) + cellW * fracs[j]);
    }
    for (j = 0; j <= rows; j++) {
        var y = rect.bottom + j * (cellH + gap) - (j > 0 ? gap : 0);
        if (j === rows) y = rect.top;
        hLine(y);
        if (gap > 0 && j > 0 && j < rows) hLine(y - gap);
        if (j < rows)
            for (i = 0; i < fracs.length; i++)
                hLine(rect.bottom + j * (cellH + gap) + cellH * fracs[i]);
    }
    var minDiv = Math.min(cellW, cellH) / (fracs.length ? (style === "graph" ? (subline ? 8 : 4) : 2) : 1);
    return { segments: segs,
             detail: count + " columns x " + rows + " rows, cell " +
                     fmt1(cellW) + " x " + fmt1(cellH) + " pt" +
                     (gap > 0 ? ", gutter gap " + gap + " pt" : "") + ".",
             dense: minDiv < 2 };
}


/* Pure mockup-board layout: one page, grid cells, title band. */
function emMockupPlan(count, colsOpt, ratio) {
    var sizes = { "4:5": [1400, 1750], "1:1": [1600, 1600],
                  "16:9": [1920, 1080], "a4": [1754, 1240] };
    var size = sizes[ratio] || sizes["4:5"];
    var cols = parseInt(colsOpt, 10);
    if (!cols || cols < 1) {
        if (count <= 2) cols = count;
        else if (count <= 4) cols = 2;
        else if (count <= 9) cols = 3;
        else cols = 4;
    }
    cols = Math.min(cols, count);
    var rows = Math.ceil(count / cols);
    var margin = 70, titleH = 110, gap = 28;
    var cellW = (size[0] - margin * 2 - gap * (cols - 1)) / cols;
    var cellH = (size[1] - margin * 2 - titleH - gap * (rows - 1)) / rows;
    return { boardW: size[0], boardH: size[1], cols: cols, rows: rows,
             margin: margin, titleH: titleH, gap: gap,
             cellW: cellW, cellH: cellH };
}
