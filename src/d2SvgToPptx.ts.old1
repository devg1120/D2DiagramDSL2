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
};

type ParsedArrow = {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  stroke: string;
  strokeWidth: number;
  dashed: boolean;
  label?: string;
};

// CSSカラー文字列（#rgb, #rrggbb, rgb(...)）を PptxGenJS 用の 6桁HEX（#なし）に変換
function toPptxHex(rawColor: string | null | undefined, fallback = "FFFFFF"): string {
  if (!rawColor || rawColor === "none" || rawColor === "transparent") return fallback;
  const c = rawColor.trim();
  if (c.startsWith("#")) {
    const hex = c.slice(1);
    if (hex.length === 3) {
      return hex.split("").map((ch) => ch + ch).join("").toUpperCase();
    }
    if (hex.length >= 6) {
      return hex.slice(0, 6).toUpperCase();
    }
  }
  const rgbMatch = c.match(/^rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
  if (rgbMatch) {
    const toHex = (n: string) => Number(n).toString(16).padStart(2, "0");
    return `${toHex(rgbMatch[1])}${toHex(rgbMatch[2])}${toHex(rgbMatch[3])}`.toUpperCase();
  }
  return fallback;
}

// <path d="M x1 y1 ... x2 y2"> から始点と終点の座標を簡易抽出
function extractPathEndpoints(d: string): { x1: number; y1: number; x2: number; y2: number } | null {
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

  // 全体の viewBox 寸法を取得
  const viewBox = svgEl.getAttribute("viewBox")?.split(/\s+/).map(Number);
  const svgX = viewBox?.[0] ?? 0;
  const svgY = viewBox?.[1] ?? 0;
  const svgW = viewBox?.[2] || Number(svgEl.getAttribute("width")) || 800;
  const svgH = viewBox?.[3] || Number(svgEl.getAttribute("height")) || 600;

  const boxes: ParsedBox[] = [];
  const arrows: ParsedArrow[] = [];

  // D2が出力する各グループ要素（ノードや接続線）を走査
  const groups = Array.from(svgEl.querySelectorAll("g"));

  for (const g of groups) {
    // 1. 図形ノードの抽出（rect / ellipse / circle / polygon を直接の子に持つグループ）
    const rect = g.querySelector(":scope > rect");
    const ellipse = g.querySelector(":scope > ellipse, :scope > circle");
    const polygon = g.querySelector(":scope > polygon");
    const textEls = Array.from(g.querySelectorAll(":scope > text"));

    if (rect || ellipse || polygon) {
      let x = 0, y = 0, w = 0, h = 0;
      let shapeType: ParsedBox["shapeType"] = "rect";
      let targetEl: Element = (rect || ellipse || polygon)!;

      if (rect) {
        x = Number(rect.getAttribute("x") ?? 0);
        y = Number(rect.getAttribute("y") ?? 0);
        w = Number(rect.getAttribute("width") ?? 0);
        h = Number(rect.getAttribute("height") ?? 0);
        const rx = Number(rect.getAttribute("rx") ?? 0);
        shapeType = rx > 4 ? "roundRect" : "rect";
      } else if (ellipse) {
        const cx = Number(ellipse.getAttribute("cx") ?? 0);
        const cy = Number(ellipse.getAttribute("cy") ?? 0);
        const rx = Number(ellipse.getAttribute("rx") ?? ellipse.getAttribute("r") ?? 0);
        const ry = Number(ellipse.getAttribute("ry") ?? ellipse.getAttribute("r") ?? 0);
        x = cx - rx;
        y = cy - ry;
        w = rx * 2;
        h = ry * 2;
        shapeType = "ellipse";
      } else if (polygon) {
        const pts = (polygon.getAttribute("points") ?? "")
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

      // 極端に小さい装飾パーツや背景全体を覆う巨大枠を除外
      if (w < 10 || h < 10 || (w >= svgW * 0.98 && h >= svgH * 0.98)) continue;

      const labelText = textEls
        .map((t) => t.textContent?.trim() ?? "")
        .filter(Boolean)
        .join("\n");

      const firstText = textEls[0];
      const fontSizePx = Number(firstText?.getAttribute("font-size") ?? 14);

      boxes.push({
        x,
        y,
        w,
        h,
        shapeType,
        fill: toPptxHex(targetEl.getAttribute("fill"), "FFFFFF"),
        stroke: toPptxHex(targetEl.getAttribute("stroke"), "64748B"),
        strokeWidth: Number(targetEl.getAttribute("stroke-width") ?? 1.5),
        text: labelText,
        fontSize: Math.max(9, Math.round(fontSizePx * 0.75)),
        textColor: toPptxHex(firstText?.getAttribute("fill"), "1E293B"),
      });
      continue;
    }

    // 2. 接続線（矢印パス）の抽出
    const pathEl = g.querySelector(":scope > path[marker-end], :scope > path[stroke]");
    if (pathEl && !rect && !ellipse && !polygon) {
      const d = pathEl.getAttribute("d") ?? "";
      const pts = extractPathEndpoints(d);
      if (pts && (Math.hypot(pts.x2 - pts.x1, pts.y2 - pts.y1) > 15)) {
        const labelText = textEls
          .map((t) => t.textContent?.trim() ?? "")
          .filter(Boolean)
          .join(" ");

        arrows.push({
          ...pts,
          stroke: toPptxHex(pathEl.getAttribute("stroke"), "64748B"),
          strokeWidth: Number(pathEl.getAttribute("stroke-width") ?? 1.5),
          dashed: Boolean(pathEl.getAttribute("stroke-dasharray")),
          label: labelText || undefined,
        });
      }
    }
  }

  // PowerPoint スライド生成（16:9 ワイド）
  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 inches
  const slide = pptx.addSlide();

  slide.addText(title, {
    x: 0.5,
    y: 0.25,
    w: 12.33,
    h: 0.45,
    fontSize: 16,
    bold: true,
    color: "1E293B",
  });

  // スライド内の描画エリア（インチ）に合わせてスケーリング比率を計算
  const areaX = 0.6;
  const areaY = 0.9;
  const areaW = 12.1;
  const areaH = 6.2;

  const scale = Math.min(areaW / svgW, areaH / svgH);
  const offsetX = areaX + (areaW - svgW * scale) / 2;
  const offsetY = areaY + (areaH - svgH * scale) / 2;

  const toSlideX = (val: number) => offsetX + (val - svgX) * scale;
  const toSlideY = (val: number) => offsetY + (val - svgY) * scale;

  // 大きい箱（コンテナ）が後ろになるよう面積順にソートして図形を追加
  boxes.sort((a, b) => b.w * b.h - a.w * a.h);

  for (const b of boxes) {
    const shapeMap: Record<ParsedBox["shapeType"], PptxGenJS.ShapeType> = {
      rect: pptx.ShapeType.rect,
      roundRect: pptx.ShapeType.roundRect,
      ellipse: pptx.ShapeType.ellipse,
      diamond: pptx.ShapeType.diamond,
    };

    const isContainer = b.w * b.h > (svgW * svgH) * 0.15;

    slide.addText(b.text, {
      shape: shapeMap[b.shapeType],
      x: toSlideX(b.x),
      y: toSlideY(b.y),
      w: b.w * scale,
      h: b.h * scale,
      fill: { color: b.fill },
      line: { color: b.stroke, width: Math.max(1, b.strokeWidth) },
      fontSize: b.fontSize,
      color: b.textColor,
      align: "center",
      valign: isContainer ? "top" : "middle",
      margin: 4,
    });
  }

  // 矢印線とエッジラベルを追加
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

    if (a.label) {
      slide.addText(a.label, {
        x: (x1 + x2) / 2 - 0.6,
        y: (y1 + y2) / 2 - 0.18,
        w: 1.2,
        h: 0.3,
        fontSize: 9,
        color: a.stroke,
        align: "center",
      });
    }
  }

  await pptx.writeFile({ fileName });
}
