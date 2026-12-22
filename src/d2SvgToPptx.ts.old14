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
  commands: PathCommand[];
  stroke: string;
  strokeWidth: number;
  dashed: boolean;
};


type PathCommand =
  | { type: "M"; x: number; y: number }
  | { type: "L"; x: number; y: number }
  | { type: "C"; x1: number; y1: number; x2: number; y2: number; x: number; y: number };

// SVG の <path d="M ... C ... L ..."> からベジェ曲線・直線の制御点列を抽出
function parseSvgPathCommands(d: string): PathCommand[] {
  const commands: PathCommand[] = [];
  // コマンド文字 (M, L, C) とそれに続く数値列をトークン化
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
      // 3次ベジェ曲線は (x1, y1, x2, y2, x, y) の6数値が1セット（連続記述にも対応）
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

// CSSカラー文字列（#rgb, #rrggbb, rgb(...), および "red" / "green" 等の名前付きカラー）を 6桁HEX（#なし）に変換
function toPptxHex(rawColor: string | null | undefined, fallback = "FFFFFF"): string {
  if (!rawColor || rawColor === "none" || rawColor === "transparent") return fallback;
  const c = rawColor.trim();

  // 1. HEX形式 (#rgb, #rrggbb)
  if (c.startsWith("#")) {
    const hex = c.slice(1);
    if (hex.length === 3) return hex.split("").map((ch) => ch + ch).join("").toUpperCase();
    if (hex.length >= 6) return hex.slice(0, 6).toUpperCase();
  }

  // 2. rgb(...) / rgba(...) 形式
  const rgbMatch = c.match(/^rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
  if (rgbMatch) {
    const toHex = (n: string) => Number(n).toString(16).padStart(2, "0");
    return `${toHex(rgbMatch[1])}${toHex(rgbMatch[2])}${toHex(rgbMatch[3])}`.toUpperCase();
  }

  // 3. CSS 名前付きカラー ("red", "brown", "blue", "green", "white" 等) をブラウザ標準機能でHEX変換
  const ctx = document.createElement("canvas").getContext("2d");
  if (ctx) {
    ctx.fillStyle = "#000000";
    ctx.fillStyle = c;
    const normalized = ctx.fillStyle; // ブラウザが "#ff0000" や "#a52a2a" に自動正規化してくれる
    if (normalized.startsWith("#") && normalized.length >= 7) {
      return normalized.slice(1, 7).toUpperCase();
    }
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
    /*
    const targetBox = leafBoxes.find(
      (b) => rt.x >= b.x - 2 && rt.x <= b.x + b.w + 2 && rt.y >= b.y - 2 && rt.y <= b.y + b.h + 2
    );
*/
    const targetBox = [...leafBoxes]
      .reverse()
      .find(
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
    // 4. 矢印パス（fill="none"）の抽出（ベジェ曲線コマンドを保持）
  const allPaths = Array.from(svgEl.querySelectorAll("path"));
  for (const pathEl of allPaths) {
    const fill = getSvgProp(pathEl, "fill");
    const stroke =
      getSvgProp(pathEl, "stroke") ??
      getSvgProp(pathEl.parentElement, "stroke") ??
      getSvgProp(pathEl.parentElement?.parentElement ?? null, "stroke");

    if ((fill && fill !== "none" && fill !== "transparent") || !stroke || stroke === "none") continue;

    const d = pathEl.getAttribute("d") ?? "";
    const commands = parseSvgPathCommands(d);
    if (commands.length < 2) continue;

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


  // 矢印線（ベジェ曲線 custGeom）を描画
  for (const a of arrows) {
    // 曲線上の全座標（始点・制御点・終点）をスライド座標に変換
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

    // custGeom 用の相対座標ポイント配列を構築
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

  /*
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
*/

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

    const exactTextWInch = (textUnits * finalFontSize) / 72;
    const estW = lbl.hasWhiteBg
      ? Math.max(0.28, exactTextWInch + 0.06)
      : Math.max(0.8, exactTextWInch + 0.16);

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
      fit: "resize", // 「テキストに合わせて図形のサイズを調整する」を有効化
      wrap: false,   // 「図形内でテキストを折り返す」を OFF に設定
    });
  }


  await pptx.writeFile({ fileName });
}

