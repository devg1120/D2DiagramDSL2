import PptxGenJS from "pptxgenjs";

type ParsedBox = {
  x: number;
  y: number;
  w: number;
  h: number;
  shapeType: "rect" | "roundRect" | "ellipse" | "diamond";
  fill: string;
  stroke: string;
  strokeWidth: number;
  text: string;
  fontSize: number;
  textColor: string;
  bold: boolean;
  isContainer: boolean;
};

type ParsedLabel = {
  x: number;
  y: number;
  text: string;
  fontSize: number;
  color: string;
  bold: boolean;
  hasWhiteBg: boolean;
};

type ParsedArrow = {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  stroke: string;
  strokeWidth: number;
  dashed: boolean;
};


// 図形のスライド上サイズ(インチ)とテキスト内容から、枠内に確実に収まるフォントサイズ(pt)を逆算する
function fitFontSizeToBox(
  text: string,
  boxWInch: number,
  boxHInch: number,
  baseFontSizePt: number
): number {
  const lines = text.split("\n").filter(Boolean);
  if (lines.length === 0) return baseFontSizePt;

  // 1インチ = 72pt。上下のわずかな余裕を考慮して利用可能高さを 86% とする
  const availHeightPt = boxHInch * 72 * 0.86;
  const availWidthPt = boxWInch * 72 * 0.9;

  // 高さ方向の限界フォントサイズ（行間 1.05倍 想定）
  const maxByHeight = availHeightPt / (lines.length * 1.05);

  // 横幅方向の限界フォントサイズ（半角1文字 ≒ フォントサイズの 0.56倍、全角 ≒ 1.0倍）
  let maxLineUnits = 1;
  for (const line of lines) {
    let units = 0;
    for (const ch of line) {
      units += ch.charCodeAt(0) > 0xff ? 1.05 : 0.58;
    }
    if (units > maxLineUnits) maxLineUnits = units;
  }
  const maxByWidth = availWidthPt / maxLineUnits;

  const fitted = Math.min(baseFontSizePt, maxByHeight, maxByWidth);
  return Math.max(4.5, Math.round(fitted * 10) / 10);
}

function getSvgProp(el: Element | null, propName: string): string | null {
  if (!el) return null;
  const attr = el.getAttribute(propName);
  if (attr) return attr;
  const style = el.getAttribute("style");
  if (style) {
    const match = style.match(new RegExp(`(?:^|;)\\s*${propName}\\s*:\\s*([^;]+)`, "i"));
    if (match) return match[1].trim();
  }
  return null;
}

function toPptxHex(rawColor: string | null | undefined, fallback = "FFFFFF"): string {
  if (!rawColor || rawColor === "none" || rawColor === "transparent") return fallback;
  const c = rawColor.trim();
  if (c.startsWith("#")) {
    const hex = c.slice(1);
    if (hex.length === 3) return hex.split("").map((ch) => ch + ch).join("").toUpperCase();
    if (hex.length >= 6) return hex.slice(0, 6).toUpperCase();
  }
  const rgbMatch = c.match(/^rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
  if (rgbMatch) {
    const toHex = (n: string) => Number(n).toString(16).padStart(2, "0");
    return `${toHex(rgbMatch[1])}${toHex(rgbMatch[2])}${toHex(rgbMatch[3])}`.toUpperCase();
  }
  return fallback;
}

function extractRichLabel(container: Element) {
  const textEls = Array.from(container.querySelectorAll(":scope > text"));
  if (textEls.length === 0) return null;

  const lines: string[] = [];
  for (const t of textEls) {
    const tspans = Array.from(t.querySelectorAll("tspan"));
    if (tspans.length > 0) {
      const spanText = tspans.map((s) => s.textContent ?? "").join("\n").trim();
      if (spanText) lines.push(spanText);
    } else {
      const raw = t.textContent?.trim() ?? "";
      if (raw) lines.push(raw);
    }
  }
  if (lines.length === 0) return null;

  const first = textEls[0];
  const sizeRaw = getSvgProp(first, "font-size") ?? "14";
  const weightRaw = getSvgProp(first, "font-weight") ?? "";
  return {
    text: lines.join("\n"),
    fontSize: parseFloat(sizeRaw) || 14,
    color: toPptxHex(getSvgProp(first, "fill"), "1E293B"),
    bold: weightRaw === "bold" || Number(weightRaw) >= 600,
    x: Number(first.getAttribute("x") ?? 0),
    y: Number(first.getAttribute("y") ?? 0),
  };
}

function extractPathEndpoints(d: string) {
  const nums = d.match(/-?\d+(?:\.\d+)?/g)?.map(Number);
  if (!nums || nums.length < 4) return null;
  return {
    x1: nums[0],
    y1: nums[1],
    x2: nums[nums.length - 2],
    y2: nums[nums.length - 1],
  };
}

export async function exportEditableD2ToPptx(
  svgString: string,
  title: string,
  fileName: string
): Promise<void> {
  const parser = new DOMParser();
  const doc = parser.parseFromString(svgString, "image/svg+xml");
  const svgEl = doc.querySelector("svg");
  if (!svgEl) return;

  const viewBox = svgEl.getAttribute("viewBox")?.split(/\s+/).map(Number);
  const svgX = viewBox?.[0] ?? 0;
  const svgY = viewBox?.[1] ?? 0;
  const svgW = viewBox?.[2] || Number(svgEl.getAttribute("width")) || 800;
  const svgH = viewBox?.[3] || Number(svgEl.getAttribute("height")) || 600;

  const boxes: ParsedBox[] = [];
  const labelBgCenters: { cx: number; cy: number }[] = [];
  const rawTexts: {
    x: number;
    y: number;
    text: string;
    fontSize: number;
    color: string;
    bold: boolean;
    inConnection: boolean;
  }[] = [];
  const arrows: ParsedArrow[] = [];

  // 1. すべての図形（rect / ellipse / polygon）を抽出
  const shapeEls = Array.from(svgEl.querySelectorAll("rect, ellipse, circle, polygon"));
  for (const el of shapeEls) {
    const parentG = el.parentElement;
    const className = (el.getAttribute("class") ?? "") + " " + (parentG?.getAttribute("class") ?? "");

    let x = 0, y = 0, w = 0, h = 0;
    let shapeType: ParsedBox["shapeType"] = "rect";
    const tag = el.tagName.toLowerCase();

    if (tag === "rect") {
      x = Number(el.getAttribute("x") ?? 0);
      y = Number(el.getAttribute("y") ?? 0);
      w = Number(el.getAttribute("width") ?? 0);
      h = Number(el.getAttribute("height") ?? 0);
      const rx = Number(el.getAttribute("rx") ?? 0);
      shapeType = rx > 4 ? "roundRect" : "rect";
    } else if (tag === "ellipse" || tag === "circle") {
      const cx = Number(el.getAttribute("cx") ?? 0);
      const cy = Number(el.getAttribute("cy") ?? 0);
      const rx = Number(el.getAttribute("rx") ?? el.getAttribute("r") ?? 0);
      const ry = Number(el.getAttribute("ry") ?? el.getAttribute("r") ?? 0);
      x = cx - rx;
      y = cy - ry;
      w = rx * 2;
      h = ry * 2;
      shapeType = "ellipse";
    } else if (tag === "polygon") {
      const pts = (el.getAttribute("points") ?? "")
        .trim()
        .split(/\s+/)
        .map((pair) => pair.split(",").map(Number));
      if (pts.length >= 3) {
        const xs = pts.map((p) => p[0]);
        const ys = pts.map((p) => p[1]);
        x = Math.min(...xs);
        y = Math.min(...ys);
        w = Math.max(...xs) - x;
        h = Math.max(...ys) - y;
        shapeType = pts.length === 4 ? "diamond" : "rect";
      }
    }

    if (w >= svgW * 0.98 && h >= svgH * 0.98) continue;

    // エッジラベル用の小さな白背景rectは中心座標を記録して箱から除外
    if (w < 65 || h < 26 || className.includes("label") || el.closest(".connection")) {
      if (w >= 8 && h >= 8) {
        labelBgCenters.push({ cx: x + w / 2, cy: y + h / 2 });
      }
      continue;
    }

    const isDuplicate = boxes.some(
      (b) => Math.abs(b.x - x) < 2 && Math.abs(b.y - y) < 2 && Math.abs(b.w - w) < 2 && Math.abs(b.h - h) < 2
    );
    if (isDuplicate) continue;

    boxes.push({
      x,
      y,
      w,
      h,
      shapeType,
      fill: toPptxHex(getSvgProp(el, "fill"), "FFFFFF"),
      stroke: toPptxHex(getSvgProp(el, "stroke"), "64748B"),
      strokeWidth: Number(getSvgProp(el, "stroke-width") ?? 1.5),
      text: "",
      fontSize: 8,
      textColor: "1E293B",
      bold: false,
      isContainer: false,
    });
  }

  // 他の箱を内包する外枠コンテナを特定
  for (const outer of boxes) {
    outer.isContainer = boxes.some(
      (inner) =>
        inner !== outer &&
        inner.x >= outer.x - 2 &&
        inner.y >= outer.y - 2 &&
        inner.x + inner.w <= outer.x + outer.w + 2 &&
        inner.y + inner.h <= outer.y + outer.h + 2
    );
  }

  // 2. すべての <text> を収集
  const textEls = Array.from(svgEl.querySelectorAll("text"));
  for (const t of textEls) {
    const tspans = Array.from(t.querySelectorAll("tspan"));
    const content =
      tspans.length > 0
        ? tspans.map((s) => s.textContent ?? "").join("\n").trim()
        : t.textContent?.trim() ?? "";
    if (!content) continue;

    const sizeRaw = getSvgProp(t, "font-size") ?? "13";
    const weightRaw = getSvgProp(t, "font-weight") ?? "";
    const inConnection = Boolean(t.closest(".connection"));

    rawTexts.push({
      x: Number(t.getAttribute("x") ?? 0),
      y: Number(t.getAttribute("y") ?? 0),
      text: content,
      fontSize: parseFloat(sizeRaw) || 13,
      color: toPptxHex(getSvgProp(t, "fill"), "1E293B"),
      bold: weightRaw === "bold" || Number(weightRaw) >= 600,
      inConnection,
    });
  }

  // 3. 座標判定：末端ノード（!isContainer）の内部テキストだけを箱に統合する
  const floatingLabels: ParsedLabel[] = [];
  rawTexts.sort((a, b) => (Math.abs(a.y - b.y) < 4 ? a.x - b.x : a.y - b.y));

  // コンテナ以外の「末端ノード箱」だけをターゲットにする
  const leafBoxes = boxes.filter((b) => !b.isContainer);

  for (const rt of rawTexts) {
    // 近くにエッジラベル用白背景rectがあるかチェック
    const isNearLabelBg = labelBgCenters.some(
      (bg) => Math.hypot(bg.cx - rt.x, bg.cy - rt.y) < 28
    );

    if (rt.inConnection || isNearLabelBg) {
      floatingLabels.push({
        x: rt.x,
        y: rt.y,
        text: rt.text.replace(/\n+/g, " "),
        fontSize: Math.max(7, Math.round(rt.fontSize * 0.65)),
        color: rt.color,
        bold: rt.bold,
        hasWhiteBg: true,
      });
      continue;
    }

    // 末端ノード（leafBoxes）の内側にあるテキストだけを箱の内部テキストとして統合
    const targetBox = leafBoxes.find(
      (b) => rt.x >= b.x - 2 && rt.x <= b.x + b.w + 2 && rt.y >= b.y - 2 && rt.y <= b.y + b.h + 2
    );

    if (targetBox) {
      if (!targetBox.text) {
        targetBox.text = rt.text;
        //targetBox.fontSize = Math.max(6.5, Math.round(rt.fontSize * 0.52 * 10) / 10);
	/* FONT */
        targetBox.fontSize = Math.max(5, Math.round(rt.fontSize * 0.42 * 10) / 10);
        targetBox.textColor = rt.color;
        targetBox.bold = rt.bold;
      } else if (targetBox.text.endsWith(":")) {
        // "tco:" と "700,000" を同じ行に結合して行数を節約
        targetBox.text += ` ${rt.text}`;
      } else {
        targetBox.text += `\n${rt.text}`;
      }
    } else {
      // コンテナ見出し（bank / Finance / Equities 等）は枠の上に独立ラベルとして残す
      floatingLabels.push({
        x: rt.x,
        y: rt.y,
        text: rt.text.replace(/\n+/g, " "),
        //fontSize: Math.max(8, Math.round(rt.fontSize * 0.68)),
	/* FONT */
        fontSize: Math.max(7, Math.round(rt.fontSize * 0.55)),
        color: rt.color,
        bold: rt.bold,
        hasWhiteBg: false,
      });
    }
  }

  // 4. 矢印パス（fill="none"）の抽出
  const allPaths = Array.from(svgEl.querySelectorAll("path"));
  for (const pathEl of allPaths) {
    const fill = getSvgProp(pathEl, "fill");
    const stroke = getSvgProp(pathEl, "stroke");
    if ((fill && fill !== "none" && fill !== "transparent") || !stroke || stroke === "none") continue;

    const d = pathEl.getAttribute("d") ?? "";
    const pts = extractPathEndpoints(d);
    if (!pts || Math.hypot(pts.x2 - pts.x1, pts.y2 - pts.y1) < 12) continue;

    arrows.push({
      ...pts,
      stroke: toPptxHex(stroke, "64748B"),
      strokeWidth: Number(getSvgProp(pathEl, "stroke-width") ?? 1.5),
      dashed: Boolean(getSvgProp(pathEl, "stroke-dasharray")),
    });
  }

  // 5. PowerPoint スライド生成
  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";
  const slide = pptx.addSlide();

  slide.addText(title, {
    x: 0.4,
    y: 0.2,
    w: 12.5,
    h: 0.4,
    fontSize: 14,
    bold: true,
    color: "475569",
  });

  const areaX = 0.5;
  const areaY = 0.75;
  const areaW = 12.3;
  const areaH = 6.4;

  const scale = Math.min(areaW / svgW, areaH / svgH);
  const offsetX = areaX + (areaW - svgW * scale) / 2;
  const offsetY = areaY + (areaH - svgH * scale) / 2;

  const toSlideX = (val: number) => offsetX + (val - svgX) * scale;
  const toSlideY = (val: number) => offsetY + (val - svgY) * scale;

  boxes.sort((a, b) => b.w * b.h - a.w * a.h);


  for (const b of boxes) {
    const shapeMap: Record<ParsedBox["shapeType"], PptxGenJS.ShapeType> = {
      rect: pptx.ShapeType.rect,
      roundRect: pptx.ShapeType.roundRect,
      ellipse: pptx.ShapeType.ellipse,
      diamond: pptx.ShapeType.diamond,
    };

    const slideW = b.w * scale;
    const slideH = b.h * scale;
    const adjustedFontSize = fitFontSizeToBox(b.text, slideW, slideH, b.fontSize);

    slide.addText(b.text, {
      shape: shapeMap[b.shapeType],
      rectRadius: b.shapeType === "roundRect" ? 0.05 : undefined,
      x: toSlideX(b.x),
      y: toSlideY(b.y),
      w: slideW,
      h: slideH,
      fill: { color: b.fill },
      line: { color: b.stroke, width: Math.max(1, b.strokeWidth) },
      fontSize: adjustedFontSize,
      lineSpacingMultiple: 0.95, // PowerPoint標準の広い行間をタイトに引き締める
      bold: b.bold,
      color: b.textColor,
      align: "center",
      valign: "middle",
      margin: 0,
    });
  }

  for (const a of arrows) {
    const x1 = toSlideX(a.x1);
    const y1 = toSlideY(a.y1);
    const x2 = toSlideX(a.x2);
    const y2 = toSlideY(a.y2);

    slide.addShape(pptx.ShapeType.line, {
      x: Math.min(x1, x2),
      y: Math.min(y1, y2),
      w: Math.max(0.01, Math.abs(x2 - x1)),
      h: Math.max(0.01, Math.abs(y2 - y1)),
      flipH: x2 < x1,
      flipV: y2 < y1,
      line: {
        color: a.stroke,
        width: Math.max(1, a.strokeWidth),
        dashType: a.dashed ? "dash" : "solid",
        endArrowType: "triangle",
      },
    });
  }

  // 見出しタイトルと横書きエッジラベルを最前面に配置
  for (const lbl of floatingLabels) {
    const finalFontSize = lbl.hasWhiteBg
      ? Math.max(5.5, Math.round(lbl.fontSize * 0.85))
      : lbl.fontSize;

    // 文字列の視覚的な文字幅ユニットを計算（半角: 0.56, 全角: 1.0）
    let textUnits = 0;
    for (const ch of lbl.text) {
      textUnits += ch.charCodeAt(0) > 0xff ? 1.0 : 0.56;
    }

    // フォントサイズ(pt)からインチ単位の実幅を算出し、左右にわずかな余白(+0.06インチ)を足す
    const exactTextWInch = (textUnits * finalFontSize) / 72;
    const estW = lbl.hasWhiteBg
      ? Math.max(0.28, exactTextWInch + 0.06)
      : Math.max(0.8, exactTextWInch + 0.16);

    // 高さもフォントサイズ(pt)に合わせてタイトに設定
    const estH = lbl.hasWhiteBg
      ? Math.max(0.13, (finalFontSize * 1.35) / 72)
      : Math.max(0.2, (finalFontSize * 1.45) / 72);

    slide.addText(lbl.text, {
      x: toSlideX(lbl.x) - estW / 2,
      y: toSlideY(lbl.y) - estH / 2 - (lbl.hasWhiteBg ? 0 : 0.08),
      w: estW,
      h: estH,
      fontSize: finalFontSize,
      bold: lbl.bold,
      color: lbl.color,
      fill: lbl.hasWhiteBg ? { color: "FFFFFF" } : undefined,
      align: "center",
      valign: "middle",
      margin: 0,
    });
  }


  await pptx.writeFile({ fileName });
}

