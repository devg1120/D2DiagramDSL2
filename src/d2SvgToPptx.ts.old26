import PptxGenJS from "pptxgenjs";

type ParsedBox = {
  x: number;
  y: number;
  w: number;
  h: number;
  shapeType:
    | "rect"
    | "roundRect"
    | "ellipse"
    | "diamond"
    | "can"
    | "hexagon"
    | "parallelogram"
    | "cloud"
    | "foldedCorner";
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
  anchor: "start" | "middle" | "end";
};

type ParsedArrow = {
  commands: PathCommand[];
  stroke: string;
  strokeWidth: number;
  dashed: boolean;
  hasEndArrow: boolean;
};

type PathCommand =
  | { type: "M"; x: number; y: number }
  | { type: "L"; x: number; y: number }
  | { type: "C"; x1: number; y1: number; x2: number; y2: number; x: number; y: number };

type ParsedBadge = {
  cx: number;
  cy: number;
  r: number;
  fill: string;
  text: string;
  textColor: string;
};

function getAccumulatedTranslate(el: Element | null, rootSvg: Element): { tx: number; ty: number } {
  let tx = 0;
  let ty = 0;
  let curr: Element | null = el;
  while (curr && curr !== rootSvg) {
    const transform = curr.getAttribute("transform");
    if (transform) {
      const match = transform.match(/translate\(\s*([-+]?\d*\.?\d+)(?:[\s,]+([-+]?\d*\.?\d+))?\s*\)/i);
      if (match) {
        tx += Number(match[1]) || 0;
        ty += Number(match[2]) || 0;
      }
    }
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
  const tokens = d.match(/[MLCHVmlchv][^MLCHVmlchvZz]*/g);
  if (!tokens) return commands;

  let curX = 0;
  let curY = 0;

  for (const token of tokens) {
    const cmd = token[0];
    const nums = token
      .slice(1)
      .trim()
      .match(/-?\d+(?:\.\d+)?(?:e[-+]?\d+)?/gi)
      ?.map(Number);
    if (!nums || nums.length === 0) continue;

    if (cmd === "M" && nums.length >= 2) {
      curX = nums[0];
      curY = nums[1];
      commands.push({ type: "M", x: curX, y: curY });
      for (let i = 2; i + 1 < nums.length; i += 2) {
        curX = nums[i];
        curY = nums[i + 1];
        commands.push({ type: "L", x: curX, y: curY });
      }
    } else if (cmd === "m" && nums.length >= 2) {
      curX += nums[0];
      curY += nums[1];
      commands.push({ type: "M", x: curX, y: curY });
      for (let i = 2; i + 1 < nums.length; i += 2) {
        curX += nums[i];
        curY += nums[i + 1];
        commands.push({ type: "L", x: curX, y: curY });
      }
    } else if (cmd === "L" && nums.length >= 2) {
      for (let i = 0; i + 1 < nums.length; i += 2) {
        curX = nums[i];
        curY = nums[i + 1];
        commands.push({ type: "L", x: curX, y: curY });
      }
    } else if (cmd === "l" && nums.length >= 2) {
      for (let i = 0; i + 1 < nums.length; i += 2) {
        curX += nums[i];
        curY += nums[i + 1];
        commands.push({ type: "L", x: curX, y: curY });
      }
    } else if (cmd === "H") {
      for (const n of nums) {
        curX = n;
        commands.push({ type: "L", x: curX, y: curY });
      }
    } else if (cmd === "h") {
      for (const n of nums) {
        curX += n;
        commands.push({ type: "L", x: curX, y: curY });
      }
    } else if (cmd === "V") {
      for (const n of nums) {
        curY = n;
        commands.push({ type: "L", x: curX, y: curY });
      }
    } else if (cmd === "v") {
      for (const n of nums) {
        curY += n;
        commands.push({ type: "L", x: curX, y: curY });
      }
    } else if (cmd === "C" && nums.length >= 6) {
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
        curX = nums[i + 4];
        curY = nums[i + 5];
      }
    } else if (cmd === "c" && nums.length >= 6) {
      for (let i = 0; i + 5 < nums.length; i += 6) {
        const x1 = curX + nums[i];
        const y1 = curY + nums[i + 1];
        const x2 = curX + nums[i + 2];
        const y2 = curY + nums[i + 3];
        curX += nums[i + 4];
        curY += nums[i + 5];
        commands.push({
          type: "C",
          x1,
          y1,
          x2,
          y2,
          x: curX,
          y: curY,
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
export async function buildEditableD2PptxBlob(
  svgString: string,
  _title: string
): Promise<Blob | null> {
  const parser = new DOMParser();
  const doc = parser.parseFromString(svgString, "image/svg+xml");
  const svgEl = doc.querySelector("svg");
  if (!svgEl) return null;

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
    anchor: "start" | "middle" | "end";
  }[] = [];
  const arrows: ParsedArrow[] = [];
  const badges: ParsedBadge[] = [];

  // 1. すべての図形（rect / ellipse / circle / polygon / 閉じられた path）を抽出
  const shapeEls = Array.from(svgEl.querySelectorAll("rect, ellipse, circle, polygon, path"));
  for (const el of shapeEls) {
    if (el.closest("defs, marker, symbol, clipPath, mask, pattern")) continue;

    const parentG = el.parentElement;
    const grandParentG = parentG?.parentElement;
    const className =
      (el.getAttribute("class") ?? "") +
      " " +
      (parentG?.getAttribute("class") ?? "") +
      " " +
      (grandParentG?.getAttribute("class") ?? "");

    let x = 0,
      y = 0,
      w = 0,
      h = 0;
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
        if (pts.length === 4) shapeType = "diamond";
        else if (pts.length === 5) shapeType = "foldedCorner";
        else if (pts.length === 6) shapeType = "hexagon";
        else shapeType = "rect";
      }
    } else if (tag === "path") {
      if (el.closest(".connection")) continue;


      const d = el.getAttribute("d") ?? "";
      const commands = parseSvgPathCommands(d);
      if (commands.length < 2) continue;

      const firstCmd = commands[0];
      const lastCmd = commands[commands.length - 1];
      const isClosedPath =
        /[Zz]\s*$/.test(d.trim()) ||
        (Math.hypot(firstCmd.x - lastCmd.x, firstCmd.y - lastCmd.y) < 2);

      const rawFill = resolveSvgPaint(el, "fill", svgEl);
      if ((!rawFill || rawFill === "none" || rawFill === "transparent") && !isClosedPath) {
        continue;
      }



      const allX: number[] = [];
      const allY: number[] = [];
      for (const c of commands) {
        allX.push(c.x);
        allY.push(c.y);
        if (c.type === "C") {
          allX.push(c.x1, c.x2);
          allY.push(c.y1, c.y2);
        }
      }
      x = Math.min(...allX);
      y = Math.min(...allY);
      w = Math.max(...allX) - x;
      h = Math.max(...allY) - y;

      const hasCurves = commands.some((c) => c.type === "C");
      const lineCommands = commands.filter((c) => c.type === "L");
      const curveCommands = commands.filter((c) => c.type === "C");

      const midX = x + w / 2;
      const midY = y + h / 2;
      const hasDiamondApex =
        commands.some(
          (c) =>
            (Math.abs(c.x - midX) < w * 0.1 && (Math.abs(c.y - y) < 4 || Math.abs(c.y - (y + h)) < 4)) ||
            (Math.abs(c.y - midY) < h * 0.1 && (Math.abs(c.x - x) < 4 || Math.abs(c.x - (x + w)) < 4))
        );

      if (className.includes("cylinder") || (curveCommands.length >= 2 && lineCommands.length <= 2)) {
        shapeType = "can";
      } else if (className.includes("diamond") || (lineCommands.length >= 3 && lineCommands.length <= 4 && hasDiamondApex)) {
        shapeType = "diamond";
      } else if (className.includes("cloud") || (curveCommands.length >= 6 && lineCommands.length <= 1)) {
        shapeType = "cloud";


      } else if (!hasCurves && (lineCommands.length === 3 || lineCommands.length === 4)) {
        const totalVertices = commands.filter((c) => c.type === "M" || c.type === "L").length;
        shapeType = totalVertices === 5 ? "foldedCorner" : "parallelogram";
      } else if (!hasCurves && lineCommands.length === 5) {
        shapeType = "foldedCorner";
      } else if (!hasCurves && lineCommands.length === 6) {
        shapeType = "hexagon";
      } else {

        shapeType = "rect";
      }
    }

    // 親<g>やネスト<svg>の transform="translate(tx, ty)" を図形座標にも合算する
    const { tx, ty } = getAccumulatedTranslate(el, svgEl);
    x += tx;
    y += ty;

    if (w >= svgW * 0.98 && h >= svgH * 0.98) continue;

    // シーケンス図の連番バッジ（直径 12〜38px 程度の塗りつぶし円）を専用配列に確保
    if ((tag === "circle" || tag === "ellipse") && w >= 12 && w <= 38 && Math.abs(w - h) < 3) {
      const rawFill = resolveSvgPaint(el, "fill", svgEl);
      if (rawFill && rawFill !== "none" && rawFill !== "transparent" && rawFill !== "#ffffff" && rawFill !== "white") {
        badges.push({
          cx: x + w / 2,
          cy: y + h / 2,
          r: w / 2,
          fill: toPptxHex(rawFill, "0D32B2"),
          text: "",
          textColor: "FFFFFF",
        });
        continue;
      }
    }

    const isConnectionLabel =
      Boolean(el.closest(".connection")) ||
      //className.includes("label") ||
      className.includes("fill-N7") ||
      (h < 26 && Number(el.getAttribute("rx") ?? 0) <= 2);
/*
    if (isConnectionLabel || w < 42 || h < 34) {
      if (w >= 8 && h >= 8) {
        labelBgCenters.push({ cx: x + w / 2, cy: y + h / 2 });
      }
      continue;
    }
*/
    // シーケンス図のアクティベーションベルト（ライフライン上の縦長バー：幅 6〜28px, 高さ 36px 以上）を判定
    const isActivationBelt =
      tag === "rect" && !isConnectionLabel && w >= 6 && w <= 28 && h >= 36;

    if (!isActivationBelt && (isConnectionLabel || w < 42 || h < 34)) {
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

  // 3. 座標判定：バッジ数字・箱の内部テキスト・独立ラベルへ振り分け
  const floatingLabels: ParsedLabel[] = [];
  rawTexts.sort((a, b) => (Math.abs(a.y - b.y) < 4 ? a.x - b.x : a.y - b.y));

  const leafBoxes = boxes.filter((b) => !b.isContainer);

  for (const rt of rawTexts) {
    // 1. 既存の badges 円にヒットするかチェック
    const hitBadge = badges.find(
      (bg) => Math.hypot(bg.cx - rt.x, bg.cy - rt.y) <= bg.r + 6
    );
    if (hitBadge) {
      hitBadge.text = rt.text.trim();
      hitBadge.textColor = "FFFFFF";
      continue;
    }

    const targetBox = [...leafBoxes]
      .reverse()
      .find(
        (b) => rt.x >= b.x - 2 && rt.x <= b.x + b.w + 2 && rt.y >= b.y - 2 && rt.y <= b.y + b.h + 2
      );

    // 2. 箱の外側にある「1〜2桁の数字だけのテキスト（"1", "2", "3", "4" 等）」は
    //    所属クラスに関わらずすべてシーケンス番号バッジとして生成する
     // 2. 箱の外側にある「1〜2桁の数字だけのテキスト（"1", "2", "3", "4" 等）」は
    //    シーケンス番号バッジとして生成する
    const trimmed = rt.text.trim();
    if (!targetBox && /^\d{1,2}$/.test(trimmed)) {
      // D2の数字<text>は左端(start)かつベースライン基準で配置されているため、
      // 文字幅の半分だけ右へ、フォント高さの約35%だけ上へ補正して円の中心を合わせる
      const charHalfW = rt.anchor === "middle" ? 0 : rt.fontSize * 0.3 * trimmed.length;
      const baselineOffsetY = rt.fontSize * 0.35;

      badges.push({
        cx: rt.x + charHalfW,
        cy: rt.y - baselineOffsetY,
        r: Math.max(8.5, rt.fontSize * 0.68), // 一回りスリムな半径に調整
        fill: "0D32B2",
        text: trimmed,
        textColor: "FFFFFF",
      });
      continue;
    }


    const isNearLabelBg =
      !targetBox &&
      labelBgCenters.some((bg) => Math.hypot(bg.cx - rt.x, bg.cy - rt.y) < 12);

    if (rt.inConnection || isNearLabelBg) {
      floatingLabels.push({
        x: rt.x,
        y: rt.y,
        text: rt.text,
        fontSize: rt.fontSize,
        color: rt.color,
        bold: rt.bold,
        hasWhiteBg: true,
        anchor: rt.anchor,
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
        text: rt.text,
        fontSize: rt.fontSize,
        color: rt.color,
        bold: rt.bold,
        hasWhiteBg: false,
        anchor: rt.anchor,
      });
    }
  }

  // 4. 矢印パス（fill="none"）の抽出
 const allPaths = Array.from(svgEl.querySelectorAll("path"));
  for (const pathEl of allPaths) {
    if (pathEl.closest("defs, marker, symbol, clipPath")) continue;
    // コネクタ（.connection）以外のパス（ノートの折り返し線や図形パーツ）は矢印として描画しない
    if (!pathEl.closest(".connection")) continue;


    const fill = getSvgProp(pathEl, "fill");
    const stroke =
      getSvgProp(pathEl, "stroke") ??
      getSvgProp(pathEl.parentElement, "stroke") ??
      getSvgProp(pathEl.parentElement?.parentElement ?? null, "stroke");

    if ((fill && fill !== "none" && fill !== "transparent") || !stroke || stroke === "none") continue;

    const d = pathEl.getAttribute("d") ?? "";

    const rawCommands = parseSvgPathCommands(d);
    if (rawCommands.length < 2) continue;

    // 親<g>の transform="translate(tx, ty)" をパス座標にも合算する
    const { tx, ty } = getAccumulatedTranslate(pathEl, svgEl);
    const commands: PathCommand[] = rawCommands.map((cmd) => {
      if (cmd.type === "C") {
        return {
          type: "C",
          x1: cmd.x1 + tx,
          y1: cmd.y1 + ty,
          x2: cmd.x2 + tx,
          y2: cmd.y2 + ty,
          x: cmd.x + tx,
          y: cmd.y + ty,
        };
      }
      return { type: cmd.type, x: cmd.x + tx, y: cmd.y + ty };
    });

    const pts = commands.map((c) => ({ x: c.x, y: c.y }));
    const minPx = Math.min(...pts.map((p) => p.x));
    const maxPx = Math.max(...pts.map((p) => p.x));
    const minPy = Math.min(...pts.map((p) => p.y));
    const maxPy = Math.max(...pts.map((p) => p.y));
    const spanX = maxPx - minPx;
    const spanY = maxPy - minPy;

    // 1. 極小のアイコン・装飾パス（縦横ともに 35px 未満）を除外
    if (spanX < 35 && spanY < 35) continue;

    // 2. すでに抽出したボックス（Init / Repeat ノート等）の内部に収まっている折り返し線を除外
    const isInsideBoxDecoration = boxes.some(
      (b) =>
        !b.isContainer &&
        minPx >= b.x - 4 &&
        maxPx <= b.x + b.w + 4 &&
        minPy >= b.y - 4 &&
        maxPy <= b.y + b.h + 4
    );
    if (isInsideBoxDecoration) continue;

    //const pts = commands.map((c) => ({ x: c.x, y: c.y }));
    //const spanX = Math.max(...pts.map((p) => p.x)) - Math.min(...pts.map((p) => p.x));
    //const spanY = Math.max(...pts.map((p) => p.y)) - Math.min(...pts.map((p) => p.y));
    //if (spanX < 25 && spanY < 25) continue;
/*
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

*/
    const dash =
      getSvgProp(pathEl, "stroke-dasharray") ??
      getSvgProp(pathEl.parentElement, "stroke-dasharray");
    const width =
      getSvgProp(pathEl, "stroke-width") ??
      getSvgProp(pathEl.parentElement, "stroke-width") ??
      "1.5";

    // SVGの marker-end 属性から終点矢印の有無を判定（シーケンス図の縦ライフラインは marker-end が無い）
    const markerEnd =
      getSvgProp(pathEl, "marker-end") ??
      getSvgProp(pathEl.parentElement, "marker-end");
    const p0 = commands[0];
    const pLast = commands[commands.length - 1];
    const isVerticalLifeline =
      Boolean(dash) && Math.abs(p0.x - pLast.x) < 2 && Math.abs(pLast.y - p0.y) >= 120;

    const hasEndArrow =
      markerEnd && markerEnd !== "none"
        ? true
        : markerEnd === "none"
          ? false
          : !isVerticalLifeline;

    arrows.push({
      commands,
      stroke: toPptxHex(stroke, "64748B"),
      strokeWidth: Number(width) || 1.5,
      dashed: Boolean(dash),
      hasEndArrow, // 追加
    });



  }
  // 5. PowerPoint スライド生成
  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";
  const slide = pptx.addSlide();

  const areaX = 0.5;
  const areaY = 0.75;
  const areaW = 12.3;
  const areaH = 6.4;

  const scale = Math.min(areaW / svgW, areaH / svgH);
  const offsetX = areaX + (areaW - svgW * scale) / 2;
  const offsetY = areaY + (areaH - svgH * scale) / 2;

  const toSlideX = (val: number) => offsetX + (val - svgX) * scale;
  const toSlideY = (val: number) => offsetY + (val - svgY) * scale;


  // 矢印描画の共通ヘルパー関数
  const drawArrowList = (targetArrows: ParsedArrow[]) => {
    for (const a of targetArrows) {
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
          endArrowType: a.hasEndArrow ? "triangle" : "none",
        },
      });
    }
  };

  // 1. まずシーケンス図の縦ライフライン（破線）だけを最背面に描画（ベルトで上から隠せるようにする）
  const lifelineArrows = arrows.filter((a) => a.dashed && !a.hasEndArrow);
  const normalArrows = arrows.filter((a) => !(a.dashed && !a.hasEndArrow));
  drawArrowList(lifelineArrows);

  // 2. 次に図形・コンテナ・アクティベーションベルトを描画（縦ライフラインの上に重なる）
  boxes.sort((a, b) => b.w * b.h - a.w * a.h);

  for (const b of boxes) {
    const shapeMap: Record<ParsedBox["shapeType"], PptxGenJS.ShapeType> = {
      rect: pptx.ShapeType.rect,
      roundRect: pptx.ShapeType.roundRect,
      ellipse: pptx.ShapeType.ellipse,
      diamond: pptx.ShapeType.diamond,
      can: pptx.ShapeType.can,
      hexagon: pptx.ShapeType.hexagon,
      parallelogram: pptx.ShapeType.parallelogram,
      cloud: pptx.ShapeType.cloud,
      foldedCorner: pptx.ShapeType.foldedCorner,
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

  // 3. 最後に通常の矢印（横向き矢印やフロー矢印）を最前面に描画
  drawArrowList(normalArrows);

/*
  boxes.sort((a, b) => b.w * b.h - a.w * a.h);

  for (const b of boxes) {
    const shapeMap: Record<ParsedBox["shapeType"], PptxGenJS.ShapeType> = {
      rect: pptx.ShapeType.rect,
      roundRect: pptx.ShapeType.roundRect,
      ellipse: pptx.ShapeType.ellipse,
      diamond: pptx.ShapeType.diamond,
      can: pptx.ShapeType.can,
      hexagon: pptx.ShapeType.hexagon,
      parallelogram: pptx.ShapeType.parallelogram,
      cloud: pptx.ShapeType.cloud,
      foldedCorner: pptx.ShapeType.foldedCorner,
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
        endArrowType: a.hasEndArrow ? "triangle" : "none", // a.dashed ではなく a.hasEndArrow で判定
      },
    });


  }
*/

  // すべての図形（boxes）の最も高い位置（最小Y座標）を取得
  const minBoxY = boxes.length > 0 ? Math.min(...boxes.map((b) => b.y)) : svgY + 100;

  // 図全体のタイトル候補（箱の最上端より上にあるラベル）のうち、最も高い位置にある「1つだけ」を特定する
  const topCandidates = floatingLabels.filter((l) => !l.hasWhiteBg && l.y < minBoxY - 15);
  const diagramTitleLabel =
    topCandidates.length > 0
      ? topCandidates.reduce((min, cur) => (cur.y < min.y ? cur : min))
      : null;

  // 描画済みラベルのスライド座標を記録（シーケンス図の丸数字の位置合わせ用）
  const placedLabels: { leftX: number; centerY: number }[] = [];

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

    const isDiagramTitle = lbl === diagramTitleLabel;

    let boxX = toSlideX(lbl.x);
    let textAlign: "left" | "center" | "right" = "left";

    if (isDiagramTitle) {
      boxX = areaX + (areaW - estW) / 2;
      textAlign = "center";
    } else if (lbl.anchor === "middle") {
      boxX = toSlideX(lbl.x) - estW / 2;
      textAlign = "center";
    } else if (lbl.anchor === "end") {
      boxX = toSlideX(lbl.x) - estW;
      textAlign = "right";
    }


    const boxY = isDiagramTitle
      ? 0.25
      : toSlideY(lbl.y) - estH / 2 - (lbl.hasWhiteBg ? 0 : 0.04);

    // シーケンス図のノート（Init / Repeat 等）：
    // 白背景エッジラベルでも図全体タイトルでもなく、かつ下にライフライン（縦線）が通っている独立ラベルは


    // シーケンス図のノート（Init / Repeat 等）：
    // ライフライン（縦の破線）の真上にある独立ラベルをメモ用紙シェイプ（foldedCorner）として描画する


    // シーケンス図のノート（Init / Repeat 等）：
    // 1) シーケンス図であること（丸数字バッジ badges が存在し、矢印ラベルではない !lbl.inConnection）
    // 2) アクター（上部の箱）の下端から伸びる「長い垂直のライフライン破線（高さ 120px 以上）」の真上にあること
    const isSequenceNote =
      !isDiagramTitle &&
      badges.length > 0 &&
      arrows.some((a) => {
        if (!a.dashed || a.commands.length < 2) return false;
        const p0 = a.commands[0];
        const p1 = a.commands[a.commands.length - 1];
        const isVertical = Math.abs(p0.x - p1.x) < 2;
        const lineSpanY = Math.abs(p1.y - p0.y);
        const onLifelineX = Math.abs(toSlideX(p0.x) - (boxX + estW / 2)) < 0.35;
        return isVertical && lineSpanY >= 120 && onLifelineX;
      });

    if (isSequenceNote) {
      const noteW = Math.max(estW + 0.3, 0.74);
      const noteH = Math.max(estH + 0.18, 0.36);
      const noteX = boxX + estW / 2 - noteW / 2;
      const noteY = boxY + estH / 2 - noteH / 2;
      // 右上の折れ目サイズ（インチ）
      const fold = Math.min(0.11, noteW * 0.22, noteH * 0.32);

      // 1. 右上が切り欠かれた5角形のメモ用紙本体（白塗りつぶし＋青枠線）
      slide.addShape(pptx.ShapeType.custGeom, {
        x: noteX,
        y: noteY,
        w: noteW,
        h: noteH,
        fill: { color: "FFFFFF" },
        line: { color: "0D32B2", width: 1.5 },
        points: [
          { x: 0, y: 0, moveTo: true },
          { x: noteW - fold, y: 0 },
          { x: noteW, y: fold },
          { x: noteW, y: noteH },
          { x: 0, y: noteH },
          { x: 0, y: 0 },
        ],
      });

      // 2. 右上の折り返し三角形（薄い青グレー塗りつぶし＋青枠線）
      slide.addShape(pptx.ShapeType.custGeom, {
        x: noteX + noteW - fold,
        y: noteY,
        w: fold,
        h: fold,
        fill: { color: "EFF6FF" },
        line: { color: "0D32B2", width: 1.5 },
        points: [
          { x: 0, y: 0, moveTo: true },
          { x: 0, y: fold },
          { x: fold, y: fold },
          { x: 0, y: 0 },
        ],
      });

      // 3. 中央のテキスト（Init / Repeat）
      slide.addText(lbl.text, {
        x: noteX,
        y: noteY,
        w: noteW,
        h: noteH,
        fontSize: finalFontSize,
        bold: lbl.bold,
        color: lbl.color,
        align: "center",
        valign: "middle",
        margin: 0,
      });
      continue;
    }

/*
    if (isSequenceNote) {
      const noteW = Math.max(estW + 0.28, 0.72);
      const noteH = Math.max(estH + 0.18, 0.36);
      slide.addText(lbl.text, {
        shape: pptx.ShapeType.foldedCorner,
        x: boxX + estW / 2 - noteW / 2,
        y: boxY + estH / 2 - noteH / 2,
        w: noteW,
        h: noteH,
        fill: { color: "FFFFFF" },
        line: { color: "0D32B2", width: 1.5 },
        fontSize: finalFontSize,
        bold: lbl.bold,
        color: lbl.color,
        align: "center",
        valign: "middle",
        margin: 0,
      });
      continue;
    }
*/


    if (!isDiagramTitle) {
      placedLabels.push({
        leftX: boxX,
        centerY: boxY + estH / 2,
      });
    }

    slide.addText(lbl.text, {
      x: boxX,
      y: boxY,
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

/*
    slide.addText(lbl.text, {
      x: boxX,
      y: boxY,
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
*/
  }

  // シーケンス図の丸数字バッジ（青い円＋白数字）を、同じ高さにあるラベルのすぐ左隣に配置
  for (const bg of badges) {
    if (!bg.text) continue;
    const diaInch = Math.max(0.14, bg.r * 2 * scale);
    const rawCenterY = toSlideY(bg.cy);

    // 同じY座標（±0.18インチ以内）にあるメッセージラベルを検索
    const matchedLabel = placedLabels.find(
      (pl) => Math.abs(pl.centerY - rawCenterY) < 0.18
    );

    // ラベルが見つかった場合は、その左端のすぐ隣（余白 0.03インチ）にピタッと揃える
    const badgeX = matchedLabel
      ? matchedLabel.leftX - diaInch - 0.03
      : toSlideX(bg.cx) - diaInch / 2;

    const badgeY = matchedLabel
      ? matchedLabel.centerY - diaInch / 2
      : rawCenterY - diaInch / 2;

    slide.addText(bg.text, {
      shape: pptx.ShapeType.ellipse,
      x: badgeX,
      y: badgeY,
      w: diaInch,
      h: diaInch,
      fill: { color: bg.fill },
      line: { color: bg.fill, width: 0.5 },
      fontSize: Math.max(5.5, Math.round(diaInch * 72 * 0.58)),
      bold: true,
      color: "FFFFFF",
      align: "center",
      valign: "middle",
      margin: 0,
    });
  }

  const output = await pptx.write({ outputType: "blob" });
  return output as Blob;
}

export async function exportEditableD2ToPptx(
  svgString: string,
  title: string,
  fileName: string
): Promise<void> {
  const blob = await buildEditableD2PptxBlob(svgString, title);
  if (!blob) return;

  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
