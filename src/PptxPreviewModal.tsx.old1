import { createSignal, onCleanup, Show } from "solid-js";
import { PPTXViewer } from "pptxviewjs";

export function PptxPreviewModal(props: {
  pptxBlob: Blob | null;
  fileName: string;
  onClose: () => void;
  onDownload: () => void;
}) {
  const [isLoading, setIsLoading] = createSignal(false);
  const [errorMsg, setErrorMsg] = createSignal<string | null>(null);
  const [zoom, setZoom] = createSignal(1.0);
  // 最初から大きく見やすい基準サイズ（1280 x 720）
  const BASE_W = 1280;
  const BASE_H = 720;

  const renderPptxToCanvas = async (canvasEl: HTMLCanvasElement, blob: Blob) => {
    setIsLoading(true);
    setErrorMsg(null);

    // 2倍以上の高DPI（Retina相当）で文字・線をくっきり描画させるため devicePixelRatio を一時的に引き上げる
    const originalDpr = window.devicePixelRatio;
    const targetDpr = Math.max(originalDpr || 1, 2.5);

    try {
      Object.defineProperty(window, "devicePixelRatio", {
        value: targetDpr,
        configurable: true,
      });

      // PPTXViewer が参照する論理サイズを大きく設定
      canvasEl.style.width = `${BASE_W}px`;
      canvasEl.style.height = `${BASE_H}px`;

      const viewer = new PPTXViewer({ canvas: canvasEl });
      const file = new File([blob], props.fileName, {
        type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      });
      await viewer.loadFile(file);
      await viewer.render();

      // render() 後も論理表示サイズを維持してにじみを防ぐ
      canvasEl.style.width = `${BASE_W}px`;
      canvasEl.style.height = `${BASE_H}px`;
    } catch (err) {
      setErrorMsg(`プレビュー描画エラー: ${String(err)}`);
    } finally {
      // devicePixelRatio を元に戻す
      Object.defineProperty(window, "devicePixelRatio", {
        value: originalDpr,
        configurable: true,
      });
      setIsLoading(false);
    }
  };

  const adjustZoom = (delta: number) => {
    setZoom((z) => Math.min(2.0, Math.max(0.6, Number((z + delta).toFixed(2)))));
  };

  // Esc キーでモーダルを閉じる
  const handleKeyDown = (e: KeyboardEvent) => {
    if (e.key === "Escape" && props.pptxBlob) {
      props.onClose();
    }
  };
  window.addEventListener("keydown", handleKeyDown);
  onCleanup(() => {
    window.removeEventListener("keydown", handleKeyDown);
  });

  return (
    <Show when={props.pptxBlob}>
      {(blobAccessor) => (
        <div
          onClick={props.onClose}
          style={{
            position: "fixed",
            inset: "0",
            "z-index": 1000,
            background: "rgba(15, 23, 42, 0.75)",
            display: "flex",
            "align-items": "center",
            "justify-content": "center",
            padding: "12px",
            "backdrop-filter": "blur(2px)",
          }}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{
              background: "#ffffff",
              "border-radius": "12px",
              width: "96vw",
              "max-width": "1600px",
              height: "94vh",
              "box-shadow": "0 20px 25px -5px rgba(0, 0, 0, 0.3)",
              display: "flex",
              "flex-direction": "column",
              overflow: "hidden",
            }}
          >
            {/* モーダルヘッダー */}
            <div
              style={{
                display: "flex",
                "align-items": "center",
                "justify-content": "space-between",
                padding: "10px 16px",
                background: "#f8fafc",
                "border-bottom": "1px solid #e2e8f0",
                "flex-shrink": 0,
              }}
            >
              <div style={{ display: "flex", "align-items": "center", gap: "8px" }}>
                <span style={{ "font-weight": "700", "font-size": "14px", color: "#1e293b" }}>
                  📊 PPTX プレビュー
                </span>
                <span style={{ "font-size": "12px", color: "#64748b", "font-family": "monospace" }}>
                  ({props.fileName})
                </span>
              </div>

              {/* ズームコントロール ＋ 保存・閉じるボタン */}
              <div style={{ display: "flex", "align-items": "center", gap: "8px" }}>
                <div
                  style={{
                    display: "flex",
                    "align-items": "center",
                    gap: "4px",
                    background: "#ffffff",
                    padding: "3px 8px",
                    "border-radius": "6px",
                    border: "1px solid #cbd5e1",
                    "font-size": "12px",
                  }}
                >
                  <button
                    type="button"
                    onClick={() => adjustZoom(-0.15)}
                    style={{ border: "none", background: "transparent", cursor: "pointer", "font-weight": "700" }}
                  >
                    −
                  </button>
                  <span style={{ "min-width": "44px", "text-align": "center", "font-weight": "600", color: "#334155" }}>
                    {Math.round(zoom() * 100)}%
                  </span>
                  <button
                    type="button"
                    onClick={() => adjustZoom(0.15)}
                    style={{ border: "none", background: "transparent", cursor: "pointer", "font-weight": "700" }}
                  >
                    ＋
                  </button>
                  <button
                    type="button"
                    onClick={() => setZoom(1.0)}
                    style={{
                      border: "none",
                      "border-left": "1px solid #e2e8f0",
                      "padding-left": "6px",
                      background: "transparent",
                      cursor: "pointer",
                      color: "#475569",
                      "font-size": "11px",
                    }}
                  >
                    100%
                  </button>
                </div>

                <button
                  type="button"
                  onClick={props.onDownload}
                  style={{
                    padding: "6px 12px",
                    "font-size": "12px",
                    "font-weight": "600",
                    "border-radius": "6px",
                    border: "1px solid #2563eb",
                    background: "#2563eb",
                    color: "#ffffff",
                    cursor: "pointer",
                  }}
                >
                  ⬇ この PPTX を保存
                </button>
                <button
                  type="button"
                  onClick={props.onClose}
                  style={{
                    padding: "6px 12px",
                    "font-size": "12px",
                    "font-weight": "600",
                    "border-radius": "6px",
                    border: "1px solid #cbd5e1",
                    background: "#ffffff",
                    color: "#334155",
                    cursor: "pointer",
                  }}
                >
                  ✕ 閉じる (Esc)
                </button>
              </div>
            </div>

            {/* スライド描画エリア */}
            <div
              style={{
                position: "relative",
                flex: 1,
                background: "#cbd5e1",
                padding: "20px",
                display: "grid",
                "place-items": "center",
                overflow: "auto",
              }}
            >
              <Show when={isLoading()}>
                <div
                  style={{
                    position: "absolute",
                    "z-index": 10,
                    background: "rgba(255,255,255,0.95)",
                    padding: "10px 18px",
                    "border-radius": "8px",
                    "font-size": "13px",
                    "font-weight": "600",
                    color: "#334155",
                    "box-shadow": "0 2px 8px rgba(0,0,0,0.1)",
                  }}
                >
                  PPTX を高精細レンダリング中...
                </div>
              </Show>

              <Show when={errorMsg()}>
                <div style={{ color: "#dc2626", "font-size": "13px", padding: "16px" }}>
                  {errorMsg()}
                </div>
              </Show>

              <div
                style={{
                  width: `${BASE_W * zoom()}px`,
                  height: `${BASE_H * zoom()}px`,
                  position: "relative",
                  "box-shadow": "0 10px 25px rgba(0, 0, 0, 0.2)",
                  "border-radius": "4px",
                  background: "#ffffff",
                  overflow: "hidden",
                }}
              >
                <div
                  style={{
                    "transform-origin": "top left",
                    transform: `scale(${zoom()})`,
                  }}
                >
                  <canvas
                    ref={(el) => {
                      queueMicrotask(() => renderPptxToCanvas(el, blobAccessor()));
                    }}
                  />
                </div>
              </div>
            </div>
          </div>
        </div>
      )}
    </Show>
  );
}
