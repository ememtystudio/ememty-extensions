/* Ememty Moodboard - standalone personal extension.
   Select reference images, one page moodboard with brand name,
   keywords and colour palette. Originals untouched. */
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

function emBounds(item) {
    var b = item.geometricBounds; // [left, top, right, bottom]
    return { left: b[0], top: b[1], right: b[2], bottom: b[3],
             width: b[2] - b[0], height: b[1] - b[3],
             cx: (b[0] + b[2]) / 2, cy: (b[1] + b[3]) / 2 };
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

function emBentoOnColour(bgHex) {
    return emContrastRatio(bgHex, "#FFFFFF") >=
           emContrastRatio(bgHex, "#111111") ? "#FFFFFF" : "#111111";
}


/* Raku Minimal plan: hero / solid About / concept / mockup sections
   stacked on one page. Coordinates are x from left, y from top. */
function emRakuPlan(count, ratio) {
    var sizes = { "4:5": [1400, 1750], "1:1": [1600, 1600],
                  "16:9": [1920, 1080] };
    var size = sizes[ratio] || sizes["4:5"];
    var W = size[0], H = size[1], margin = 64, gap = 18;
    var heroH = Math.round(H * 0.36);
    var aboutH = Math.round(H * 0.17);
    var conceptH = Math.round(H * 0.24);
    var mockH = H - heroH - aboutH - conceptH;
    var rest = count - 1;
    var conceptCount = Math.min(3, Math.ceil(rest / 2));
    if (conceptCount < 0) conceptCount = 0;
    var mockCount = rest - conceptCount;
    var i, cells = [];
    cells.push({ x: 0, y: 0, w: W, h: heroH, role: "hero" });
    var cAreaY = heroH + aboutH + 54;
    var cAreaH = conceptH - 54 - 24;
    var cImgW = (W - margin * 2) * 0.54;
    if (conceptCount > 0) {
        var cw = (cImgW - gap * (conceptCount - 1)) / conceptCount;
        for (i = 0; i < conceptCount; i++)
            cells.push({ x: margin + i * (cw + gap), y: cAreaY,
                         w: cw, h: cAreaH, role: "concept" });
    }
    var mAreaY = heroH + aboutH + conceptH + 54;
    var mAreaH = mockH - 54 - 28;
    if (mockCount > 0) {
        var mw = (W - margin * 2 - gap * (mockCount - 1)) / mockCount;
        for (i = 0; i < mockCount; i++)
            cells.push({ x: margin + i * (mw + gap), y: mAreaY,
                         w: mw, h: mAreaH, role: "mockup" });
    }
    return { boardW: W, boardH: H, margin: margin, gap: gap,
             heroH: heroH, aboutH: aboutH, conceptH: conceptH,
             mockH: mockH, conceptCount: conceptCount,
             mockCount: mockCount, cells: cells,
             scale: Math.max(0.55, Math.min(1, H / 1750)) };
}

/* Moodboard Maker: selected reference images on one page,
   brand name + keywords + colour palette, images cover-cropped
   with clipping masks (originals untouched). */
function moodboardBoard (layout, ratio, bgHex, brand, keywords,
                          c1, c2, c3) {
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
            return emErr("Select the reference images first, then click Make Moodboard.");
        if (items.length > 16)
            return emErr(items.length + " images selected, max 16 on one moodboard.");
        var boundsList = [];
        for (i = 0; i < items.length; i++) {
            var b = emBounds(items[i]);
            if (!b || b.width < 0.01 || b.height < 0.01)
                return emErr("One selected image has no size, so nothing was made.");
            boundsList.push(b);
        }
        var plan = layout === "raku" ?
            emRakuPlan(items.length, ratio) :
            emMoodPlan(items.length, layout, ratio);
        var maxRight = null;
        for (i = 0; i < doc.artboards.length; i++) {
            var r = doc.artboards[i].artboardRect;
            if (maxRight === null || r[2] > maxRight) maxRight = r[2];
        }
        var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
        if (maxRight === null) maxRight = ab[2];
        var ox = maxRight + 80, oy = ab[1];
        var madeArtboard = false, notes = [];
        try {
            var nab = doc.artboards.add([ox, oy, ox + plan.boardW,
                                         oy - plan.boardH]);
            try { nab.name = "Moodboard " + ratio; } catch (e) {}
            madeArtboard = true;
        } catch (e) {
            notes.push("Note: a new artboard could not be added, so the moodboard was built to the right instead.");
        }
        var layer = doc.layers.add();
        layer.name = "Moodboard - Ememty Studio";
        var board = layer.groupItems.add();
        board.name = "Moodboard (" + items.length + " images, " + layout + ")";
        var bg = board.pathItems.rectangle(oy, ox, plan.boardW, plan.boardH);
        bg.name = "Background"; bg.stroked = false; bg.filled = true;
        bg.fillColor = emHexColour(bgHex || "#F4F2EC");
        var dark = emBentoOnColour(bgHex || "#F4F2EC") === "#FFFFFF";
        var inkHex = dark ? "#F5F3EC" : "#141414";
        function moodText(str, x, y, size, bold, name) {
            var tf = board.textFrames.add();
            tf.name = name; tf.contents = String(str);
            tf.position = [ox + x, oy - y];
            try {
                var ca = tf.textRange.characterAttributes;
                ca.size = size; ca.fillColor = emHexColour(inkHex);
                try { ca.textFont = app.textFonts.getByName(
                    bold ? "Arial-BoldMT" : "ArialMT"); } catch (e) {}
            } catch (e) {}
            return tf;
        }
        function moodTextC(str, x, y, size, bold, name, hex) {
            var tf = board.textFrames.add();
            tf.name = name; tf.contents = String(str);
            tf.position = [ox + x, oy - y];
            try {
                var ca = tf.textRange.characterAttributes;
                ca.size = size; ca.fillColor = emHexColour(hex);
                try { ca.textFont = app.textFonts.getByName(
                    bold ? "Arial-BoldMT" : "ArialMT"); } catch (e) {}
            } catch (e) {}
            return tf;
        }
        function rect(x, y, w, h, hex, name, opacity) {
            var r = board.pathItems.rectangle(oy - y, ox + x, w, h);
            r.name = name; r.stroked = false; r.filled = true;
            r.fillColor = emHexColour(hex);
            if (typeof opacity === "number") {
                try { r.opacity = opacity; } catch (e) {}
            }
            return r;
        }
        function placeImage(idx, cell, label) {
            var cellX = ox + cell.x, cellTop = oy - cell.y;
            var src = boundsList[idx];
            var scale = Math.max(cell.w / src.width,
                                 cell.h / src.height);
            var g = board.groupItems.add();
            g.name = label + " image " + (idx + 1);
            var dup = items[idx].duplicate(g, ElementPlacement.PLACEATEND);
            try { dup.hidden = false; } catch (e) {}
            var pct = scale * 100;
            dup.resize(pct, pct, true, true, true, true, pct,
                       Transformation.TOPLEFT);
            var db = emBounds(dup);
            dup.translate((cellX + cell.w / 2) - db.cx,
                          (cellTop - cell.h / 2) - db.cy);
            var mask = g.pathItems.rectangle(cellTop, cellX,
                                             cell.w, cell.h);
            mask.name = "Crop mask " + (idx + 1);
            mask.filled = false; mask.stroked = false;
            try { mask.clipping = true; } catch (e) {}
            try { g.clipped = true; } catch (e) {
                notes.push("Note: image " + (idx + 1) +
                           " could not be crop-masked, it sits uncropped.");
            }
        }
        if (layout === "raku") {
            var brandName = brand || "MOODBOARD";
            var s = plan.scale, m = plan.margin;
            var brandHex = c1 || "#CCFD0E";
            var aboutInk = emBentoOnColour(brandHex);
            /* 1 Hero: first image cover, brand name large over it */
            placeImage(0, plan.cells[0], "Hero");
            rect(0, plan.heroH * 0.55, plan.boardW, plan.heroH * 0.45,
                 "#111111", "Hero shade", 32);
            moodTextC("BRAND PRESENTATION", m, plan.heroH - 118 * s,
                      20 * s + 6, true, "Hero label", "#FFFFFF");
            moodTextC(brandName, m, plan.heroH - 34 * s,
                      84 * s + 14, true, "Hero brand name", "#FFFFFF");
            /* 2 About: solid brand colour, name + keywords */
            rect(0, plan.heroH, plan.boardW, plan.aboutH,
                 brandHex, "About solid colour");
            moodTextC("ABOUT", m, plan.heroH + 58 * s, 20 * s + 6,
                      true, "About label", aboutInk);
            moodTextC(brandName, m, plan.heroH + 118 * s, 52 * s + 10,
                      true, "About brand name", aboutInk);
            if (keywords)
                moodTextC(keywords, m, plan.heroH + plan.aboutH - 30 * s,
                          24 * s + 6, false, "About keywords", aboutInk);
            var paletteR = [c1, c2, c3];
            for (i = 0; i < paletteR.length; i++) {
                if (!paletteR[i]) continue;
                var swR = board.pathItems.ellipse(
                    oy - plan.heroH - plan.aboutH + 74 * s,
                    ox + plan.boardW - m - (3 - i) * 76, 56, 56);
                swR.name = "Palette " + (i + 1);
                swR.stroked = false; swR.filled = true;
                swR.fillColor = emHexColour(paletteR[i]);
            }
            /* 3 Concept: images + logo variation placeholder tiles */
            var conceptY = plan.heroH + plan.aboutH;
            moodTextC("CONCEPT", m, conceptY + 40, 20 * s + 6, true,
                      "Concept label", inkHex);
            for (i = 0; i < plan.conceptCount; i++)
                placeImage(1 + i, plan.cells[1 + i], "Concept");
            if (plan.conceptCount === 0)
                moodTextC("Concept images ekhane bosbe", m,
                          conceptY + 110, 24, false,
                          "Concept placeholder", inkHex);
            var tileX = m + (plan.boardW - m * 2) * 0.54 + plan.gap;
            var tileW = (plan.boardW - m - tileX - plan.gap) / 2;
            var tileAreaH = plan.conceptH - 54 - 24;
            var tileH = (tileAreaH - plan.gap) / 2;
            var tileHex = [bgHex || "#F4F2EC", brandHex,
                           c2 || "#111111", c3 || "#F4F2EC"];
            var tileText = [brandName, brandName.toUpperCase(),
                            brandName.toLowerCase(), brandName + "."];
            var t;
            for (t = 0; t < 4; t++) {
                var tx = tileX + (t % 2) * (tileW + plan.gap);
                var ty = conceptY + 54 +
                         Math.floor(t / 2) * (tileH + plan.gap);
                rect(tx, ty, tileW, tileH, tileHex[t],
                     "Logo variation tile " + (t + 1));
                moodTextC(tileText[t], tx + 22, ty + tileH / 2 + 12,
                          30 * s + 8, true,
                          "Logo variation " + (t + 1),
                          emBentoOnColour(tileHex[t]));
            }
            /* 4 Mockup / lifestyle: remaining images */
            var mockY = conceptY + plan.conceptH;
            moodTextC("IN USE / MOCKUP", m, mockY + 40, 20 * s + 6,
                      true, "Mockup label", inkHex);
            for (i = 0; i < plan.mockCount; i++)
                placeImage(1 + plan.conceptCount + i,
                           plan.cells[1 + plan.conceptCount + i],
                           "Mockup");
            if (plan.mockCount === 0)
                moodTextC("Mockup / lifestyle images ekhane bosbe", m,
                          mockY + 110, 24, false,
                          "Mockup placeholder", inkHex);
            app.redraw();
            return emOk("Raku Minimal board created: hero, About, " +
                "concept, mockup sections, " + items.length +
                " images, one " + ratio + " page" +
                (madeArtboard ? ", new artboard" : "") +
                ". Originals untouched." +
                (notes.length ? "\n" + notes.join("\n") : ""));
        }
        moodText(brand || "MOODBOARD", plan.margin, plan.margin + 36,
                 40, true, "Brand name");
        if (keywords)
            moodText(keywords, plan.margin, plan.margin + 72, 20,
                     false, "Keywords");
        for (i = 0; i < items.length; i++) {
            var cell = plan.cells[i];
            var cellX = ox + cell.x, cellTop = oy - cell.y;
            var src = boundsList[i];
            var scale = Math.max(cell.w / src.width,
                                 cell.h / src.height);
            var g = board.groupItems.add();
            g.name = "Mood image " + (i + 1);
            var dup = items[i].duplicate(g, ElementPlacement.PLACEATEND);
            try { dup.hidden = false; } catch (e) {}
            var pct = scale * 100;
            dup.resize(pct, pct, true, true, true, true, pct,
                       Transformation.TOPLEFT);
            var db = emBounds(dup);
            dup.translate((cellX + cell.w / 2) - db.cx,
                          (cellTop - cell.h / 2) - db.cy);
            var mask = g.pathItems.rectangle(cellTop, cellX,
                                             cell.w, cell.h);
            mask.name = "Crop mask " + (i + 1);
            mask.filled = false; mask.stroked = false;
            try { mask.clipping = true; } catch (e) {}
            try { g.clipped = true; } catch (e) {
                notes.push("Note: image " + (i + 1) +
                           " could not be crop-masked, it sits uncropped.");
            }
        }
        var palette = [c1, c2, c3];
        for (i = 0; i < palette.length; i++) {
            if (!palette[i]) continue;
            var sw = board.pathItems.ellipse(
                oy - plan.boardH + plan.margin + 56,
                ox + plan.margin + i * 72, 56, 56);
            sw.name = "Palette " + (i + 1);
            sw.stroked = false; sw.filled = true;
            sw.fillColor = emHexColour(palette[i]);
            moodText(String(palette[i]).toUpperCase(),
                     plan.margin + i * 72 + 64,
                     plan.boardH - plan.margin - 18, 13, false,
                     "Palette hex " + (i + 1));
        }
        app.redraw();
        return emOk("Moodboard created: " + items.length +
            " images, " + layout + " layout, one " + ratio + " page" +
            (madeArtboard ? ", new artboard" : "") +
            ". Originals untouched." +
            (notes.length ? "\n" + notes.join("\n") : ""));
    } catch (e) { return emErr("Moodboard failed: " + e.message); }
}

function emMoodPlan(count, layout, ratio) {
    var sizes = { "4:5": [1400, 1750], "1:1": [1600, 1600],
                  "16:9": [1920, 1080] };
    var size = sizes[ratio] || sizes["4:5"];
    var margin = 70, titleH = 130, paletteH = 110, gap = 20;
    var areaX = margin, areaY = margin + titleH;
    var areaW = size[0] - margin * 2;
    var areaH = size[1] - margin * 2 - titleH - paletteH;
    var cells = [], i;
    if (layout === "editorial" && count > 1) {
        var bigW = areaW * 0.55;
        cells.push({ x: areaX, y: areaY, w: bigW, h: areaH });
        var rest = count - 1;
        var smallW = areaW - bigW - gap;
        var smallH = (areaH - gap * (rest - 1)) / rest;
        for (i = 0; i < rest; i++)
            cells.push({ x: areaX + bigW + gap,
                         y: areaY + i * (smallH + gap),
                         w: smallW, h: smallH });
    } else {
        var cols = Math.ceil(Math.sqrt(count * areaW / areaH));
        if (cols < 1) cols = 1;
        if (cols > count) cols = count;
        var rows = Math.ceil(count / cols);
        var cellW = (areaW - gap * (cols - 1)) / cols;
        var cellH = (areaH - gap * (rows - 1)) / rows;
        for (i = 0; i < count; i++)
            cells.push({ x: areaX + (i % cols) * (cellW + gap),
                         y: areaY + Math.floor(i / cols) * (cellH + gap),
                         w: cellW, h: cellH });
    }
    return { boardW: size[0], boardH: size[1], margin: margin,
             titleH: titleH, paletteH: paletteH, gap: gap, cells: cells };
}
