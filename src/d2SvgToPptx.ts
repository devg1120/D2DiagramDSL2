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
/*
type ParsedLabel = {
  x: number;
  y: number;
  text: string;
  fontSize: number;
  color: string;
  bold: boolean;
  hasWhiteBg: boolean;
};
*/
type ParsedLabel = {
  x: number;
  y: number;
  text: string;
  fontSize: number;
  color: string;
  bold: boolean;
  hasWhiteBg: boolean;
  anchor: "start" | "middle" | "end"; // 追加
};

type ParsedArrow = {
  commands: PathCommand[];
  stroke: string;
  strokeWidth: number;
  dashed: boolean;
};

type PathCommand =
  | { type: "M"; x: number; y: number }
  | { type: "L"; x: number; y: number }
  | { type: "C"; x1: number; y1: number; x2: number; y2: number; x: number; y: number };



function getAccumulatedTranslate(el: Element | null, rootSvg: Element): { tx: number; ty: number } {
  let tx = 0;
  let ty = 0;
  let curr: Element | null = el;
  while (curr && curr !== rootSvg) {
    // 1. transform="translate(x, y)" の合算
    const transform = curr.getAttribute("transform");
    if (transform) {
      const match = transform.match(/translate\(\s*([-+]?\d*\.?\d+)(?:[\s,]+([-+]?\d*\.?\d+))?\s*\)/i);
      if (match) {
        tx += Number(match[1]) || 0;
        ty += Number(match[2]) || 0;
      }
    }
    // 2. ネストされた <svg x="..." y="..."> のオフセット合算
    if (curr.tagName.toLowerCase() === "svg") {
      tx += Number(curr.getAttribute("x") ?? 0);
      ty += Number(curr.getAttribute("y") ?? 0);
    }
    curr = curr.parentElement;
  }
  return { tx, ty };
}



function parseSvgPathCommands(d: string): PathCommand[] {
  const commands: PathCommand[] = [];
  const tokens = d.match(/[MLCmlc][^MLCmlc]*/g);
  if (!tokens) return commands;

  for (const token of tokens) {
    const cmd = token[0];
    const nums = token
      .slice(1)
      .trim()
      .match(/-?\d+(?:\.\d+)?/g)
      ?.map(Number);
    if (!nums) continue;

    if ((cmd === "M" || cmd === "m") && nums.length >= 2) {
      commands.push({ type: "M", x: nums[0], y: nums[1] });
    } else if ((cmd === "L" || cmd === "l") && nums.length >= 2) {
      for (let i = 0; i + 1 < nums.length; i += 2) {
        commands.push({ type: "L", x: nums[i], y: nums[i + 1] });
      }
    } else if ((cmd === "C" || cmd === "c") && nums.length >= 6) {
      for (let i = 0; i + 5 < nums.length; i += 6) {
        commands.push({
          type: "C",
          x1: nums[i],
          y1: nums[i + 1],
          x2: nums[i + 2],
          y2: nums[i + 3],
          x: nums[i + 4],
          y: nums[i + 5],
        });
      }
    }
  }
  return commands;
}

function fitFontSizeToBox(
  text: string,
  boxWInch: number,
  boxHInch: number,
  baseFontSizePt: number
): number {
  const lines = text.split("\n").filter(Boolean);
  if (lines.length === 0) return baseFontSizePt;

  const availHeightPt = boxHInch * 72 * 0.86;
  const availWidthPt = boxWInch * 72 * 0.9;
  const maxByHeight = availHeightPt / (lines.length * 1.05);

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

  const ctx = document.createElement("canvas").getContext("2d");
  if (ctx) {
    ctx.fillStyle = "#000000";
    ctx.fillStyle = c;
    const normalized = ctx.fillStyle;
    if (
      normalized.startsWith("#") &&
      normalized.length >= 7 &&
      (normalized !== "#000000" || c.toLowerCase() === "black" || c === "#000" || c === "#000000")
    ) {
      return normalized.slice(1, 7).toUpperCase();
    }
  }

  return fallback;
}

function resolveSvgPaint(
  el: Element,
  propName: "fill" | "stroke",
  svgEl: Element
): string | null {
  let curr: Element | null = el;
  while (curr && curr !== svgEl.parentElement) {
    const val = getSvgProp(curr, propName);
    if (val) return val;
    curr = curr.parentElement;
  }

  const classAttr = el.getAttribute("class") ?? "";
  const classes = classAttr.split(/\s+/).filter(Boolean);
  if (classes.length > 0) {
    const styleText = Array.from(svgEl.querySelectorAll("style"))
      .map((s) => s.textContent ?? "")
      .join("\n");
    for (const cls of classes) {
      const escaped = cls.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      const ruleRegex = new RegExp(`\\.${escaped}\\b[^}]*${propName}\\s*:\\s*([^;}\\s]+)`, "i");
      const m = styleText.match(ruleRegex);
      if (m) return m[1].trim();
    }
  }

  return null;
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
    // <defs>, <marker>, <symbol>, <clipPath>, <mask>, <pattern> 内の定義用図形を完全に除外
    if (el.closest("defs, marker, symbol, clipPath, mask, pattern")) continue;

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

    const isConnectionLabel =
      Boolean(el.closest(".connection")) ||
      className.includes("label") ||
      className.includes("fill-N7") ||
      (h < 26 && Number(el.getAttribute("rx") ?? 0) <= 2);


    // 幅または高さが 30px 未満の小さな図形（タイトル横の装飾アイコンや極小パーツ）は箱から除外する
    // ※ "job" などの通常ノードは D2 の仕様上、最小でも高さ 36px 以上あるため除外されません
    if (isConnectionLabel || w < 42 || h < 34) {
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
      fill: toPptxHex(resolveSvgPaint(el, "fill", svgEl), "FFFFFF"),
      stroke: toPptxHex(resolveSvgPaint(el, "stroke", svgEl), "64748B"),
      strokeWidth: Number(getSvgProp(el, "stroke-width") ?? 1.5),
      text: "",
      fontSize: 8,
      textColor: "1E293B",
      bold: false,
      isContainer: false,
    });
  }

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
    


    const { tx, ty } = getAccumulatedTranslate(t, svgEl);
    const firstSpan = tspans[0];
    const rawX = Number(t.getAttribute("x") ?? firstSpan?.getAttribute("x") ?? 0);
    const rawY = Number(t.getAttribute("y") ?? firstSpan?.getAttribute("y") ?? 0);

    // 親<g>の text-anchor も確認する
    const rawAnchor =
      getSvgProp(t, "text-anchor") ??
      getSvgProp(t.parentElement, "text-anchor") ??
      "start";
    const anchor =
      rawAnchor === "middle" || rawAnchor === "end" ? rawAnchor : "start";

    rawTexts.push({
      x: rawX + tx,
      y: rawY + ty,
      text: content,
      fontSize: parseFloat(sizeRaw) || 13,
      color: toPptxHex(getSvgProp(t, "fill"), "1E293B"),
      bold: weightRaw === "bold" || Number(weightRaw) >= 600,
      inConnection,
      anchor,
    });



  }


  // 3. 座標判定：末端ノード（!isContainer）の内部テキストだけを箱に統合する
  const floatingLabels: ParsedLabel[] = [];
  rawTexts.sort((a, b) => (Math.abs(a.y - b.y) < 4 ? a.x - b.x : a.y - b.y));

  const leafBoxes = boxes.filter((b) => !b.isContainer);

  for (const rt of rawTexts) {
    const targetBox = [...leafBoxes]
      .reverse()
      .find(
        (b) => rt.x >= b.x - 2 && rt.x <= b.x + b.w + 2 && rt.y >= b.y - 2 && rt.y <= b.y + b.h + 2
      );

    const isNearLabelBg =
      !targetBox &&
      labelBgCenters.some((bg) => Math.hypot(bg.cx - rt.x, bg.cy - rt.y) < 12);

    if (rt.inConnection || isNearLabelBg) {
      floatingLabels.push({
        x: rt.x,
        y: rt.y,
        //text: rt.text.replace(/\n+/g, " "),
        text: rt.text,
        fontSize: rt.fontSize,
        color: rt.color,
        bold: rt.bold,
        hasWhiteBg: true,
	anchor: rt.anchor, // 追加
      });
      continue;
    }

    if (targetBox) {
      if (!targetBox.text) {
        targetBox.text = rt.text;
        targetBox.fontSize = Math.max(5, Math.round(rt.fontSize * 0.42 * 10) / 10);
        targetBox.textColor = rt.color;
        targetBox.bold = rt.bold;
      } else if (targetBox.text.endsWith(":")) {
        targetBox.text += ` ${rt.text}`;
      } else {
        targetBox.text += `\n${rt.text}`;
      }
    } else {
      floatingLabels.push({
        x: rt.x,
        y: rt.y,
        //text: rt.text.replace(/\n+/g, " "),
        text: rt.text,
        fontSize: rt.fontSize,
        color: rt.color,
        bold: rt.bold,
        hasWhiteBg: false,
	anchor: rt.anchor, // 追加
      });
    }
  }

  // 4. 矢印パス（fill="none"）の抽出

  // 4. 矢印パス（fill="none"）の抽出
  const allPaths = Array.from(svgEl.querySelectorAll("path"));
  for (const pathEl of allPaths) {
    // 1. <defs>, <marker>, <symbol>, <clipPath> 内の定義用パスは除外
    if (pathEl.closest("defs, marker, symbol, clipPath")) continue;

    const fill = getSvgProp(pathEl, "fill");
    const stroke =
      getSvgProp(pathEl, "stroke") ??
      getSvgProp(pathEl.parentElement, "stroke") ??
      getSvgProp(pathEl.parentElement?.parentElement ?? null, "stroke");

    if ((fill && fill !== "none" && fill !== "transparent") || !stroke || stroke === "none") continue;

    const d = pathEl.getAttribute("d") ?? "";
    const commands = parseSvgPathCommands(d);
    if (commands.length < 2) continue;

    // 2. パスの座標範囲を計算し、極小のアイコン用パス（幅・高さともに 25px 未満）を除外
    const pts = commands.map((c) => ({ x: c.x, y: c.y }));
    const spanX = Math.max(...pts.map((p) => p.x)) - Math.min(...pts.map((p) => p.x));
    const spanY = Math.max(...pts.map((p) => p.y)) - Math.min(...pts.map((p) => p.y));
    if (spanX < 25 && spanY < 25) continue;

    const dash =
      getSvgProp(pathEl, "stroke-dasharray") ??
      getSvgProp(pathEl.parentElement, "stroke-dasharray");
    const width =
      getSvgProp(pathEl, "stroke-width") ??
      getSvgProp(pathEl.parentElement, "stroke-width") ??
      "1.5";

    arrows.push({
      commands,
      stroke: toPptxHex(stroke, "64748B"),
      strokeWidth: Number(width) || 1.5,
      dashed: Boolean(dash),
    });
  }

  // 5. PowerPoint スライド生成
  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";
  const slide = pptx.addSlide();
/*
  slide.addText(title, {
    x: 0.4,
    y: 0.2,
    w: 12.5,
    h: 0.4,
    fontSize: 14,
    bold: true,
    color: "475569",
  });
*/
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
      lineSpacingMultiple: 0.95,
      bold: b.bold,
      color: b.textColor,
      align: "center",
      valign: "middle",
      margin: 0,
    });
  }

  for (const a of arrows) {
    const allPts: { x: number; y: number }[] = [];
    for (const cmd of a.commands) {
      if (cmd.type === "M" || cmd.type === "L") {
        allPts.push({ x: toSlideX(cmd.x), y: toSlideY(cmd.y) });
      } else if (cmd.type === "C") {
        allPts.push({ x: toSlideX(cmd.x1), y: toSlideY(cmd.y1) });
        allPts.push({ x: toSlideX(cmd.x2), y: toSlideY(cmd.y2) });
        allPts.push({ x: toSlideX(cmd.x), y: toSlideY(cmd.y) });
      }
    }
    if (allPts.length < 2) continue;

    const minX = Math.min(...allPts.map((p) => p.x));
    const minY = Math.min(...allPts.map((p) => p.y));
    const maxX = Math.max(...allPts.map((p) => p.x));
    const maxY = Math.max(...allPts.map((p) => p.y));

    const boxW = Math.max(0.02, maxX - minX);
    const boxH = Math.max(0.02, maxY - minY);

    const custPoints: PptxGenJS.ShapeProps["points"] = [];
    for (const cmd of a.commands) {
      if (cmd.type === "M") {
        custPoints.push({
          x: toSlideX(cmd.x) - minX,
          y: toSlideY(cmd.y) - minY,
          moveTo: true,
        });
      } else if (cmd.type === "L") {
        custPoints.push({
          x: toSlideX(cmd.x) - minX,
          y: toSlideY(cmd.y) - minY,
        });
      } else if (cmd.type === "C") {
        custPoints.push({
          x: toSlideX(cmd.x) - minX,
          y: toSlideY(cmd.y) - minY,
          curve: {
            type: "cubic",
            x1: toSlideX(cmd.x1) - minX,
            y1: toSlideY(cmd.y1) - minY,
            x2: toSlideX(cmd.x2) - minX,
            y2: toSlideY(cmd.y2) - minY,
          },
        });
      }
    }

    slide.addShape(pptx.ShapeType.custGeom, {
      x: minX,
      y: minY,
      w: boxW,
      h: boxH,
      points: custPoints,
      line: {
        color: a.stroke,
        width: Math.max(1, a.strokeWidth),
        dashType: a.dashed ? "dash" : "solid",
        endArrowType: "triangle",
      },
    });
  }


  // すべての図形（boxes）の最も高い位置（最小Y座標）を取得
  const minBoxY = boxes.length > 0 ? Math.min(...boxes.map((b) => b.y)) : svgY + 100;

  // 図全体のタイトル候補（箱の最上端より上にあるラベル）のうち、最も高い位置にある「1つだけ」を特定する
  const topCandidates = floatingLabels.filter((l) => !l.hasWhiteBg && l.y < minBoxY - 15);
  const diagramTitleLabel =
    topCandidates.length > 0
      ? topCandidates.reduce((min, cur) => (cur.y < min.y ? cur : min))
      : null;


  for (const lbl of floatingLabels) {
    const scaledPt = lbl.fontSize * scale * 72;
    const finalFontSize = lbl.hasWhiteBg
      ? Math.max(5.5, Math.min(11, Math.round(scaledPt * 0.95 * 10) / 10))
      : Math.max(6.5, Math.min(14, Math.round(scaledPt * 0.9 * 10) / 10));

    let textUnits = 0;
    for (const ch of lbl.text) {
      textUnits += ch.charCodeAt(0) > 0xff ? 1.0 : 0.56;
    }

    const exactTextWInch = (textUnits * finalFontSize) / 72;
    const estW = lbl.hasWhiteBg
      ? Math.max(0.28, exactTextWInch + 0.06)
      : Math.max(0.6, exactTextWInch + 0.12);

    const estH = lbl.hasWhiteBg
      ? Math.max(0.13, (finalFontSize * 1.35) / 72)
      : Math.max(0.16, (finalFontSize * 1.35) / 72);

    // 図形の最上端よりさらに上にあるラベルは「図全体のタイトル」とみなしてスライド中央に配置
    //const isDiagramTitle = !lbl.hasWhiteBg && lbl.y < minBoxY - 15;
    const isDiagramTitle = lbl === diagramTitleLabel;

    let boxX = toSlideX(lbl.x);
    let textAlign: "left" | "center" | "right" = "left";

    if (isDiagramTitle) {
      // スライドの図表エリア（areaX 〜 areaX + areaW）のど真ん中に配置
      boxX = areaX + (areaW - estW) / 2;
      textAlign = "center";
    } else if (lbl.anchor === "middle") {
      boxX = toSlideX(lbl.x) - estW / 2;
      textAlign = "center";
    } else if (lbl.anchor === "end") {
      boxX = toSlideX(lbl.x) - estW;
      textAlign = "right";
    }

    slide.addText(lbl.text, {
      x: boxX,
      y: isDiagramTitle ? 0.25 : toSlideY(lbl.y) - estH / 2 - (lbl.hasWhiteBg ? 0 : 0.04),
      w: estW,
      h: estH,
      fontSize: isDiagramTitle ? Math.max(12, finalFontSize) : finalFontSize,
      bold: isDiagramTitle ? true : lbl.bold,
      color: lbl.color,
      fill: lbl.hasWhiteBg ? { color: "FFFFFF" } : undefined,
      align: textAlign,
      valign: "middle",
      margin: 0,
      fit: "resize",
      wrap: false,
    });
  }


  await pptx.writeFile({ fileName });
}
