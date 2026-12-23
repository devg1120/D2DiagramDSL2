import {
  createSignal,
  createMemo,
  onCleanup,
  isPending,
  latest,
  untrack,
  Loading,
  Errored,
  For,
  Show,
} from "solid-js";


import { D2 } from "@d2lang/d2";
//import { D2_EXAMPLES, D2_THEMES } from "./d2Examples";
import { D2_EXAMPLES, D2_THEMES, type D2Example } from "./d2Examples";

import { D2CodeMirrorEditor } from "./D2CodeMirrorEditor";
import PptxGenJS from "pptxgenjs";
//import { exportEditableD2ToPptx } from "./d2SvgToPptx";
import { exportEditableD2ToPptx, buildEditableD2PptxBlob } from "./d2SvgToPptx";
import { PptxPreviewModal } from "./PptxPreviewModal";

type LayoutEngine = "dagre" | "elk" | "tala";


export default function D2FlowchartApp() {
  //const [selectedId, setSelectedId] = createSignal(D2_EXAMPLES[0].id);
  //const [code, setCode] = createSignal(D2_EXAMPLES[0].code);

  const [selectedId, setSelectedId] = createSignal(D2_EXAMPLES[0].id);
  const [code, setCode] = createSignal(D2_EXAMPLES[0].code);
  const [renderError, setRenderError] = createSignal<string | null>(null);

  const [previewPptxBlob, setPreviewPptxBlob] = createSignal<Blob | null>(null);

  // カテゴリごとにグループ化したサンプル一覧（<optgroup>用）
  const groupedExamples = createMemo(() => {
    const map = new Map<string, D2Example[]>();
    for (const ex of D2_EXAMPLES) {
      const list = map.get(ex.category) ?? [];
      list.push(ex);
      map.set(ex.category, list);
    }
    return Array.from(map.entries());
  });


  // 現在選択中のサンプル（インポート時は null）
  const currentExample = createMemo(() =>
    D2_EXAMPLES.find((ex) => ex.id === selectedId())
  );

  // 表示用の現在カテゴリ名
  const currentCategoryLabel = createMemo(() => {
    if (selectedId() === "imported") {
      return `インポートファイル (${importedFileName() ?? ""})`;
    }
    return currentExample()?.category ?? "未選択";
  });

  // 現在のインデックスと前後移動ハンドラ
  const currentExampleIndex = createMemo(() =>
    D2_EXAMPLES.findIndex((ex) => ex.id === selectedId())
  );

  const navigateExample = (offset: number) => {
    const idx = currentExampleIndex();
    if (idx === -1) {
      handleSelectExample(D2_EXAMPLES[0].id);
      return;
    }
    const nextIdx = (idx + offset + D2_EXAMPLES.length) % D2_EXAMPLES.length;
    handleSelectExample(D2_EXAMPLES[nextIdx].id);
  };

  // 描画オプション（レイアウト・テーマ・手書き風）
  //const [layout, setLayout] = createSignal<LayoutEngine>("dagre");
  // 初期コードに layout: orthogonal / tala が含まれていれば最初から "tala" にする
  const initialLayout: LayoutEngine = /^\s*layout\s*:\s*(orthogonal|tala)\b/m.test(
    D2_EXAMPLES[0].code
  )
    ? "tala"
    : "dagre";

  const [layout, setLayout] = createSignal<LayoutEngine>(initialLayout);

  const [themeID, setThemeID] = createSignal<number>(0);
  const [sketchMode, setSketchMode] = createSignal(false);

  // フォーマット処理中・メッセージ状態
  const [isFormatting, setIsFormatting] = createSignal(false);
  const [statusNotice, setStatusNotice] = createSignal<string | null>(null);

  // ファイルインポート・ドラッグ＆ドロップ用の状態
  const [importedFileName, setImportedFileName] = createSignal<string | null>(null);
  const [importedContent, setImportedContent] = createSignal<string | null>(null);
  const [isDragging, setIsDragging] = createSignal(false);

  // プレビューのズーム・パン状態
  const [zoom, setZoom] = createSignal(1);
  const [pan, setPan] = createSignal({ x: 0, y: 0 });
  const [isPanning, setIsPanning] = createSignal(false);
  let panStart = { x: 0, y: 0 };

  // 最新コンパイル済みSVG文字列の保持（エクスポート用）
  //const [latestSvg, setLatestSvg] = createSignal<string>("");

  let fileInputRef: HTMLInputElement | undefined;

  // D2インスタンス（WebWorker）の初期化とクリーンアップ
  const d2 = new D2();
  onCleanup(() => {
    d2.dispose();
  });

  // 通知メッセージを数秒表示するヘルパー
  const showNotice = (msg: string) => {
    setStatusNotice(msg);
    setTimeout(() => {
      if (statusNotice() === msg) setStatusNotice(null);
    }, 3500);
  };

  // コード内の layout 設定を自動検出して配置エンジンを切り替える

  // コード内の layout 設定を自動検出して配置エンジンを切り替える
  // コード内の layout / layout-engine / sketch 設定を自動検出して反映
  const autoDetectLayoutFromCode = (source: string) => {
    const currentLayout = untrack(() => layout());
    const lines = source.split("\n");
    for (const rawLine of lines) {
      const line = rawLine.replace(/#.*$/, "").trim();
      const match = line.match(/\b(?:layout|layout-engine)\s*:\s*([a-zA-Z0-9_-]+)/i);
      if (match) {
        const value = match[1].toLowerCase();
        if (value === "orthogonal" || value === "tala") {
          if (currentLayout !== "tala") {
            setLayout("tala");
            showNotice(`"${match[0]}" を検出し、配置エンジンを TALA に切り替えました`);
          }
          break;
        }
        if (value === "elk") {
          if (currentLayout !== "elk") {
            setLayout("elk");
            showNotice(`"layout: elk" を検出し、配置エンジンを ELK に切り替えました`);
          }
          break;
        }
        if (value === "dagre") {
          if (currentLayout !== "dagre") {
            setLayout("dagre");
            showNotice(`"layout: dagre" を検出し、配置エンジンを Dagre に切り替えました`);
          }
          break;
        }
      }
    }
  };
/*
  const autoDetectLayoutFromCode = (source: string) => {
    const currentLayout = untrack(() => layout());
    const lines = source.split("\n");
    for (const rawLine of lines) {
      const line = rawLine.replace(/#.*$/, "").trim();
      const match = line.match(/^layout\s*:\s*([a-zA-Z0-9_-]+)/i);
      if (match) {
        const value = match[1].toLowerCase();
        if (value === "orthogonal" || value === "tala") {
          if (currentLayout !== "tala") {
            setLayout("tala");
            showNotice(`コード内の "layout: ${match[1]}" を検出し、配置エンジンを TALA に自動切り替えしました`);
          }
          return;
        }
        if (value === "elk") {
          if (currentLayout !== "elk") {
            setLayout("elk");
            showNotice(`コード内の "layout: elk" を検出し、配置エンジンを ELK に自動切り替えしました`);
          }
          return;
        }
        if (value === "dagre") {
          if (currentLayout !== "dagre") {
            setLayout("dagre");
            showNotice(`コード内の "layout: dagre" を検出し、配置エンジンを Dagre に自動切り替えしました`);
          }
          return;
        }
      }
    }
  };
*/

  // コード反映＋レイアウト自動検出
  const applyCode = (nextCode: string) => {
    setCode(nextCode);
    autoDetectLayoutFromCode(nextCode);
  };

  // セレクトボックス変更時のハンドラ
  const handleSelectExample = (id: string) => {
    setSelectedId(id);
    resetView();
    if (id === "imported" && importedContent() !== null) {
      applyCode(importedContent()!);
      return;
    }
    const found = D2_EXAMPLES.find((ex) => ex.id === id);
    if (found) {
      applyCode(found.code);
    }
  };

  const handleReset = () => {
    handleSelectExample(selectedId());
  };

  // d2.format() によるコード自動整形
  const handleFormatCode = async () => {
    if (isFormatting()) return;
    setIsFormatting(true);
    try {
      const formatted = await d2.format(code());
      setCode(formatted);
      showNotice("D2 コードを自動整形しました");
    } catch (err) {
      showNotice(`整形エラー: 構文を確認してください`);
    } finally {
      setIsFormatting(false);
    }
  };

  // ファイル読み込み共通処理
  const loadD2File = async (file: File) => {
    const text = await file.text();
    setImportedFileName(file.name);
    setImportedContent(text);
    setSelectedId("imported");
    resetView();
    applyCode(text);
  };

  const handleFileInputChange = (e: Event) => {
    const input = e.currentTarget as HTMLInputElement;
    const file = input.files?.[0];
    if (file) loadD2File(file);
    input.value = "";
  };

  const handleDragOver = (e: DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const handleDragLeave = (e: DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
  };

  const handleDrop = (e: DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer?.files?.[0];
    if (file) loadD2File(file);
  };

  // プレビューのズーム・パン操作ハンドラ
  const resetView = () => {
    setZoom(1);
    setPan({ x: 0, y: 0 });
  };

  const adjustZoom = (delta: number) => {
    setZoom((z) => Math.min(4, Math.max(0.2, Number((z + delta).toFixed(2)))));
  };

  const handlePreviewWheel = (e: WheelEvent) => {
    e.preventDefault();
    const factor = e.deltaY < 0 ? 0.1 : -0.1;
    adjustZoom(factor);
  };

  const handlePreviewMouseDown = (e: MouseEvent) => {
    if (e.button !== 0) return; // 左クリックのみ
    setIsPanning(true);
    panStart = { x: e.clientX - pan().x, y: e.clientY - pan().y };
  };

  const handlePreviewMouseMove = (e: MouseEvent) => {
    if (!isPanning()) return;
    setPan({
      x: e.clientX - panStart.x,
      y: e.clientY - panStart.y,
    });
  };

  const handlePreviewMouseUp = () => {
    setIsPanning(false);
  };

/*
const renderedSvg = createMemo(async () => {
  const source = code();
  const currentLayout = layout();
  const currentTheme = themeID();
  const sketch = sketchMode();

  const hasInlineTheme = /d2-config[\s\S]*theme\s*:/.test(source);

  return await d2.renderSVG(source, {
    layout: currentLayout,
    themeID: hasInlineTheme ? undefined : currentTheme,
    sketch,
  });
});
*/
  const renderedSvg = createMemo(async () => {
    const source = code();
    const currentLayout = layout();
    const currentTheme = themeID();
    const sketch = sketchMode();

    const hasInlineTheme = /d2-config[\s\S]*theme\s*:/.test(source);
    const hasInlineSketch = /d2-config[\s\S]*sketch\s*:\s*true/.test(source);

    try {
      const svg = await d2.renderSVG(source, {
        layout: currentLayout,
        themeID: hasInlineTheme ? undefined : currentTheme,
        sketch: hasInlineSketch ? true : sketch,
      });
      setRenderError(null);
      return svg;
    } catch (err) {
      setRenderError(String(err));
      throw err;
    }
  });


  // ダウンロード用ベースファイル名の取得
  const getBaseFilename = () => {
    if (selectedId() === "imported" && importedFileName()) {
      return importedFileName()!.replace(/\.[^/.]+$/, "");
    }
    return selectedId() || "diagram";
  };

  const triggerDownload = (blob: Blob, filename: string) => {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const exportD2 = () => {
    const blob = new Blob([code()], { type: "text/plain;charset=utf-8" });
    triggerDownload(blob, `${getBaseFilename()}.d2`);
  };

  const exportSvg = () => {
    try {
      const svg = renderedSvg();
      if (!svg) return;
      const blob = new Blob([svg], { type: "image/svg+xml;charset=utf-8" });
      triggerDownload(blob, `${getBaseFilename()}.svg`);
    } catch {
      // 描画中や構文エラー時は無視
    }
  };

  const exportPng = () => {
    let svgText = "";
    try {
      svgText = renderedSvg();
    } catch {
      return;
    }
    if (!svgText) return;


    const parser = new DOMParser();
    const doc = parser.parseFromString(svgText, "image/svg+xml");
    const svgEl = doc.querySelector("svg");
    if (!svgEl) return;

    const viewBox = svgEl.getAttribute("viewBox")?.split(/\s+/).map(Number);
    const width = viewBox?.[2] || Number(svgEl.getAttribute("width")) || 800;
    const height = viewBox?.[3] || Number(svgEl.getAttribute("height")) || 600;

    const scale = 2;
    svgEl.setAttribute("width", String(width * scale));
    svgEl.setAttribute("height", String(height * scale));

    const serialized = new XMLSerializer().serializeToString(svgEl);
    const encoded = encodeURIComponent(serialized);
    const dataUrl = `data:image/svg+xml;charset=utf-8,${encoded}`;

    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement("canvas");
      canvas.width = width * scale;
      canvas.height = height * scale;
      const ctx = canvas.getContext("2d");
      if (!ctx) return;

      ctx.drawImage(img, 0, 0);
      canvas.toBlob((blob) => {
        if (blob) {
          triggerDownload(blob, `${getBaseFilename()}.png`);
        }
      }, "image/png");
    };
    img.src = dataUrl;
  };


  // SVG文字列を高解像度PNGのDataURLと寸法に変換する共通ヘルパー
  const renderSvgToPngDataUrl = (
    svgText: string,
    scale = 2
  ): Promise<{ dataUrl: string; width: number; height: number } | null> => {
    return new Promise((resolve) => {
      const parser = new DOMParser();
      const doc = parser.parseFromString(svgText, "image/svg+xml");
      const svgEl = doc.querySelector("svg");
      if (!svgEl) {
        resolve(null);
        return;
      }

      const viewBox = svgEl.getAttribute("viewBox")?.split(/\s+/).map(Number);
      const width = viewBox?.[2] || Number(svgEl.getAttribute("width")) || 800;
      const height = viewBox?.[3] || Number(svgEl.getAttribute("height")) || 600;

      svgEl.setAttribute("width", String(width * scale));
      svgEl.setAttribute("height", String(height * scale));

      const serialized = new XMLSerializer().serializeToString(svgEl);
      const encoded = encodeURIComponent(serialized);
      const dataUrl = `data:image/svg+xml;charset=utf-8,${encoded}`;

      const img = new Image();
      img.onload = () => {
        const canvas = document.createElement("canvas");
        canvas.width = width * scale;
        canvas.height = height * scale;
        const ctx = canvas.getContext("2d");
        if (!ctx) {
          resolve(null);
          return;
        }
        ctx.drawImage(img, 0, 0);
        resolve({
          dataUrl: canvas.toDataURL("image/png"),
          width,
          height,
        });
      };
      img.onerror = () => resolve(null);
      img.src = dataUrl;
    });
  };

  // 4. .pptx (PowerPoint) スライドの保存
  const exportPptx = async () => {
    let svgText = "";
    try {
      svgText = renderedSvg();
    } catch {
      return;
    }
    if (!svgText) return;

    const rendered = await renderSvgToPngDataUrl(svgText, 2);
    if (!rendered) return;

    const pptx = new PptxGenJS();
    pptx.layout = "LAYOUT_WIDE"; // 16:9 (13.333 x 7.5 inches)

    const slide = pptx.addSlide();

    // スライド左上にファイル名（またはサンプルタイトル）を見出しとして配置
    const currentTitle =
      selectedId() === "imported" && importedFileName()
        ? importedFileName()!
        : D2_EXAMPLES.find((ex) => ex.id === selectedId())?.title ?? getBaseFilename();

    slide.addText(currentTitle, {
      x: 0.5,
      y: 0.3,
      w: 12.33,
      h: 0.5,
      fontSize: 18,
      bold: true,
      color: "1E293B",
    });

    // 図表を配置できる最大エリア（インチ）
    const maxW = 12.33;
    const maxH = 6.1;
    const aspect = rendered.width / rendered.height;

    let imgW = maxW;
    let imgH = imgW / aspect;
    if (imgH > maxH) {
      imgH = maxH;
      imgW = imgH * aspect;
    }

    // エリア内の中央座標を計算
    const posX = 0.5 + (maxW - imgW) / 2;
    const posY = 1.0 + (maxH - imgH) / 2;

    slide.addImage({
      data: rendered.dataUrl,
      x: posX,
      y: posY,
      w: imgW,
      h: imgH,
    });

    await pptx.writeFile({ fileName: `${getBaseFilename()}.pptx` });
  };


// ハンドラ関数
const handleExportEditablePptx = async () => {
  try {
    const svg = renderedSvg();
    if (!svg) return;
    const title =
      selectedId() === "imported" && importedFileName()
        ? importedFileName()!
        : D2_EXAMPLES.find((ex) => ex.id === selectedId())?.title ?? getBaseFilename();

    await exportEditableD2ToPptx(svg, title, `${getBaseFilename()}_editable.pptx`);
  } catch {
    // 描画中やエラー時は無視
  }
};

const handlePreviewEditablePptx = async () => {
  try {
    const svg = renderedSvg();
    if (!svg) return;
    const title =
      selectedId() === "imported" && importedFileName()
        ? importedFileName()!
        : D2_EXAMPLES.find((ex) => ex.id === selectedId())?.title ?? getBaseFilename();

    const blob = await buildEditableD2PptxBlob(svg, title);
    if (blob) {
      setPreviewPptxBlob(blob);
    }
  } catch {
    showNotice("PPTX プレビューの生成に失敗しました");
  }
};

  return (
    <div
      style={{
        display: "grid",
        "grid-template-columns": "1fr 1fr",
        gap: "16px",
        padding: "16px",
        "font-family": "sans-serif",
        height: "calc(100vh - 32px)",
        "box-sizing": "border-box",
      }}
    >
      {/* 左ペイン：サンプル選択・ファイル読込 ＆ D2 DSL エディタ */}
      <div
        onDragOver={handleDragOver}
        onDragLeave={handleDragLeave}
        onDrop={handleDrop}
        style={{
          display: "flex",
          "flex-direction": "column",
          gap: "8px",
          padding: "10px",
          "border-radius": "10px",
          border: isDragging() ? "2px dashed #2563eb" : "2px solid transparent",
          background: isDragging() ? "#eff6ff" : "transparent",
          transition: "all 0.15s ease",
          "min-height": "0",
        }}
      >
        <input
          ref={fileInputRef}
          type="file"
          accept=".d2,.txt,text/plain"
          onChange={handleFileInputChange}
          style={{ display: "none" }}
        />

      {/* 上段ツールバー */}
        <div
          style={{
            display: "flex",
            gap: "6px",
            "align-items": "center",
            background: "#f1f5f9",
            padding: "8px 10px",
            "border-radius": "8px",
            "flex-wrap": "wrap",
          }}
        >


        {/* 現在のカテゴリ表示バー */}
        <div
          style={{
            display: "flex",
            "align-items": "center",
            "justify-content": "space-between",
            "font-size": "12px",
            color: "#334155",
            padding: "2px 4px",
          }}
        >
          <div style={{ display: "flex", 
	          "align-items": "center", gap: "6px" }}>
            <span
              style={{
                color: "#1e293b",
		/* "background-color": "yellow", */
                margin: "0px 10px 0px 2px",
                /*padding: "4px 12px",*/
		  width:"200px", 
                "white-space": "nowrap",   /* 改行させない */
                "overflow": "hidden",      /* はみ出した部分を隠す */
                "vertical-align": "bottom", /* 行内の縦位置ズレ防止 */
                "font-size": "13px",
                "font-weight": "600",
                "font-family": "monospace",
              }}
            >
               {currentCategoryLabel()}
            </span>
          </div>

          <Show when={currentExampleIndex() !== -1}>
            <span style={{ color: "#64748b", "font-size": "11px" }}>
              {currentExampleIndex() + 1} / {D2_EXAMPLES.length}
            </span>
          </Show>
        </div>




          <button
            type="button"
            onClick={() => navigateExample(-1)}
            title="前のサンプルへ"
            style={btnSecondaryStyle}
          >
            ◀
          </button>

          <select
            value={latest(selectedId)}
            onChange={(e) => handleSelectExample(e.currentTarget.value)}
            style={{
              flex: 1,
              "min-width": "180px",
              padding: "5px 8px",
              "border-radius": "6px",
              border: "1px solid #cbd5e1",
              background: "#ffffff",
              "font-size": "13px",
            }}
          >
            <Show when={latest(importedFileName)}>
              <option value="imported">📄 {latest(importedFileName)}</option>
            </Show>
            <For each={groupedExamples()}>
              {([category, items]) => (
                <optgroup label={category}>
                  <For each={items}>
                    {(item) => <option value={item.id}>{item.title}</option>}
                  </For>
                </optgroup>
              )}
            </For>
          </select>

          <button
            type="button"
            onClick={() => navigateExample(1)}
            title="次のサンプルへ"
            style={btnSecondaryStyle}
          >
            ▶
          </button>

          <button
            type="button"
            onClick={() => fileInputRef?.click()}
            style={btnPrimaryStyle}
          >
            .d2 開く
          </button>
          <button
            type="button"
            onClick={handleFormatCode}
            disabled={isFormatting()}
            title="d2.format() でコードを自動整形"
            style={btnSecondaryStyle}
          >
            {isFormatting() ? "整形中..." : "整形"}
          </button>

          <button
            type="button"
            onClick={exportD2}
            style={btnSecondaryStyle}
          >
            .d2 保存
          </button>

          <button
            type="button"
            onClick={handleReset}
            style={btnSecondaryStyle}
          >
            リセット
          </button>
        </div>

        {/* ステータス / 自動検出通知バナー */}
        <div style={{ "font-size": "12px", color: "#475569", padding: "0 4px", "min-height": "18px" }}>
          <Show
            when={statusNotice()}
            fallback={
              <span>
                {isDragging()
                  ? "ここに .d2 ファイルをドロップして読み込み"
                  : "D2 DSL コード（.d2 ファイルのドラッグ＆ドロップ対応）"}
              </span>
            }
          >
            <span style={{ color: "#1d4ed8", "font-weight": "600" }}>
              ℹ️ {statusNotice()}
            </span>
          </Show>
        </div>


        <D2CodeMirrorEditor
          value={latest(code)}
          onChange={(nextCode) => applyCode(nextCode)}
        />

      </div>

      {/* 右ペイン：レイアウト・テーマ設定 ＆ SVG プレビュー（ズーム・パン対応） */}
      <div style={{ display: "flex", "flex-direction": "column", gap: "8px", padding: "10px 0", "min-height": "0" }}>
        {/* 描画オプション＆画像エクスポートバー */}
        <div
          style={{
            display: "flex",
            gap: "8px",
            "align-items": "center",
            background: "#f1f5f9",
            padding: "8px 10px",
            "border-radius": "8px",
            "flex-wrap": "wrap",
          }}
        >
          <label style={{ display: "flex", "align-items": "center", gap: "4px", "font-size": "12px" }}>
            <span style={{ color: "#475569", "font-weight": "600" }}>配置:</span>
            <select
              value={latest(layout)}
              onChange={(e) => setLayout(e.currentTarget.value as LayoutEngine)}
              style={selectCompactStyle}
            >
              <option value="dagre">Dagre (標準)</option>
              <option value="elk">ELK (高機能)</option>
              <option value="tala">TALA</option>
            </select>
          </label>

          <label style={{ display: "flex", "align-items": "center", gap: "4px", "font-size": "12px" }}>
            <span style={{ color: "#475569", "font-weight": "600" }}>テーマ:</span>
            <select
              value={themeID()}
              onChange={(e) => setThemeID(Number(e.currentTarget.value))}
              style={selectCompactStyle}
            >
              <For each={D2_THEMES}>
                {(t) => <option value={t.id}>{t.name}</option>}
              </For>
            </select>
          </label>

          <label style={{ display: "flex", "align-items": "center", gap: "4px", "font-size": "12px", cursor: "pointer" }}>
            <input
              type="checkbox"
              checked={sketchMode()}
              onChange={(e) => setSketchMode(e.currentTarget.checked)}
            />
            手書き風
          </label>

          <div style={{ "margin-left": "auto", display: "flex", gap: "6px" }}>
            <button
              type="button"
              onClick={exportSvg}
              style={btnSecondaryStyle}
            >
              SVG 出力
            </button>
            <button
              type="button"
              onClick={exportPng}
              style={btnPrimaryStyle}
            >
              PNG 出力
            </button>
            <button
              type="button"
              onClick={handleExportEditablePptx }
              style={btnPrimaryStyle}
            >
              PPT 出力
            </button>

            <button
              type="button"
              onClick={handlePreviewEditablePptx}
              style={btnSecondaryStyle}
            >
              PPT プレビュー
            </button>
          </div>
        </div>

        {/* ズーム・パン操作用キャンバスエリア */}
        <div
          onWheel={handlePreviewWheel}
          onMouseDown={handlePreviewMouseDown}
          onMouseMove={handlePreviewMouseMove}
          onMouseUp={handlePreviewMouseUp}
          onMouseLeave={handlePreviewMouseUp}
          style={{
            position: "relative",
            flex: 1,
            border: "1px solid #cbd5e1",
            "border-radius": "8px",
            background: themeID() === 200 || themeID() >= 300 ? "#1e293b" : "#ffffff",
            overflow: "hidden",
            cursor: isPanning() ? "grabbing" : "grab",
            "user-select": "none",
            transition: "background 0.2s ease",
          }}
        >
          {/* 右下のフローティング・ズームコントロール */}
          <div
            onMouseDown={(e) => e.stopPropagation()}
            style={{
              position: "absolute",
              bottom: "12px",
              right: "12px",
              "z-index": 10,
              display: "flex",
              "align-items": "center",
              gap: "4px",
              background: "rgba(255, 255, 255, 0.92)",
              padding: "4px 8px",
              "border-radius": "6px",
              border: "1px solid #cbd5e1",
              "box-shadow": "0 2px 6px rgba(0,0,0,0.08)",
              "font-size": "12px",
            }}
          >
            <button type="button" onClick={() => adjustZoom(-0.15)} style={zoomBtnStyle}>
              −
            </button>
            <span style={{ "min-width": "44px", "text-align": "center", "font-weight": "600", color: "#334155" }}>
              {Math.round(zoom() * 100)}%
            </span>
            <button type="button" onClick={() => adjustZoom(0.15)} style={zoomBtnStyle}>
              ＋
            </button>
            <button type="button" onClick={resetView} style={{ ...zoomBtnStyle, "margin-left": "4px" }}>
              100%
            </button>
          </div>

{/* ズーム・パン変換を適用する内部コンテナ */}
<div
  style={{
    width: "100%",
    height: "100%",
    padding: "16px",
    "box-sizing": "border-box",
    transform: `translate(${pan().x}px, ${pan().y}px) scale(${zoom()})`,
    "transform-origin": "center center",
    transition: isPanning() ? "none" : "transform 0.08s ease-out",
  }}
>




            <Errored
              fallback={(err) => (
                <pre
                  onMouseDown={(e) => e.stopPropagation()}
                  style={{
                    color: "#dc2626",
                    "white-space": "pre-wrap",
                    padding: "16px",
                    cursor: "text",
                    "user-select": "text",
                  }}
                >
                  構文エラー: {String(err())}
                </pre>
              )}
            >
              {/* layout() やサンプル(selectedId())を切り替えたときは即座にフォールバックへ切り替え */}
              <Loading
                on={[layout(), selectedId()]}
                fallback={<p style={{ color: "#64748b" }}>D2 エンジン ({latest(layout).toUpperCase()}) でレイアウト計算中...</p>}
              >
                {/* コードの手動編集中は古い図を残しつつ右上にバッジ表示 */}
                <Show when={isPending(() => renderedSvg())}>
                  <div
                    style={{
                      position: "absolute",
                      top: "12px",
                      left: "12px",
                      "z-index": 10,
                      background: "rgba(37, 99, 235, 0.9)",
                      color: "#ffffff",
                      padding: "4px 10px",
                      "border-radius": "999px",
                      "font-size": "11px",
                      "font-weight": "600",
                    }}
                  >
                    再描画中...
                  </div>
                </Show>

                <div
                  innerHTML={renderedSvg()}
                  style={{ width: "100%", height: "100%", display: "grid", "place-items": "center" }}
                />
              </Loading>
            </Errored>

</div>

        </div>
      </div>


      <PptxPreviewModal
        pptxBlob={previewPptxBlob()}
        fileName={`${getBaseFilename()}_editable.pptx`}
        onClose={() => setPreviewPptxBlob(null)}
        onDownload={() => {
          const blob = previewPptxBlob();
          if (blob) triggerDownload(blob, `${getBaseFilename()}_editable.pptx`);
        }}
      />




    </div>
  );
}

// 共通インラインスタイル定数
const btnPrimaryStyle = {
  padding: "5px 10px",
  "font-size": "12px",
  "font-weight": "600",
  "border-radius": "6px",
  border: "1px solid #2563eb",
  background: "#2563eb",
  color: "#ffffff",
  cursor: "pointer",
  "white-space": "nowrap",
} as const;

const btnSecondaryStyle = {
  padding: "5px 10px",
  "font-size": "12px",
  "border-radius": "6px",
  border: "1px solid #cbd5e1",
  background: "#ffffff",
  color: "#1e293b",
  cursor: "pointer",
  "white-space": "nowrap",
} as const;

const selectCompactStyle = {
  padding: "4px 6px",
  "border-radius": "6px",
  border: "1px solid #cbd5e1",
  background: "#ffffff",
  "font-size": "12px",
} as const;

const zoomBtnStyle = {
  padding: "2px 6px",
  "font-size": "12px",
  "font-weight": "700",
  "border-radius": "4px",
  border: "1px solid #cbd5e1",
  background: "#f8fafc",
  color: "#1e293b",
  cursor: "pointer",
} as const;
