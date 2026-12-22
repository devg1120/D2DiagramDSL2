import { onSettled, createEffect, latest } from "solid-js";
import { EditorView, basicSetup } from "codemirror";
import { EditorState } from "@codemirror/state";
import { StreamLanguage } from "@codemirror/language";
import { oneDark } from "@codemirror/theme-one-dark";
import { keymap } from "@codemirror/view";
import { indentWithTab } from "@codemirror/commands";
import { lintGutter, setDiagnostics, type Diagnostic } from "@codemirror/lint";

// D2言語用の簡易シンタックスハイライト定義
const d2StreamLanguage = StreamLanguage.define({
  token(stream) {
    if (stream.eatSpace()) return null;

    // 1. コメント (# ...)
    if (stream.match(/^#.*/)) {
      return "comment";
    }

    // 2. ダブルクォート・シングルクォート文字列
    if (stream.match(/^"(?:[^"\\]|\\.)*"/) || stream.match(/^'(?:[^'\\]|\\.)*'/)) {
      return "string";
    }

    // 3. 矢印・接続演算子 (<->, ->, <-, --)
    if (stream.match(/^(<->|->|<-|--)/)) {
      return "operator";
    }

    // 4. 予約キーワード
    if (
      stream.match(
        /^(direction|layout|shape|vars|d2-config|theme|style|constraint|near|width|height|icon|tooltip|link|class|classes|layers|scenarios|steps)\b/
      )
    ) {
      return "keyword";
    }

    // 5. ブール値・数値
    if (stream.match(/^(true|false|null)\b/) || stream.match(/^-?\d+(\.\d+)?/)) {
      return "number";
    }

    // 6. 波括弧・コロン・セミコロン
    if (stream.match(/^[{}[\]:;]/)) {
      return "punctuation";
    }

    // 7. 識別子（ノード名・プロパティ名）
    if (stream.match(/^[a-zA-Z0-9_-]+/)) {
      return "variableName";
    }

    stream.next();
    return null;
  },
});

// D2コンパイラのエラー文字列（例: "index:4:10: ..."）から CodeMirror の Diagnostic を生成
function parseD2ErrorToDiagnostics(doc: EditorState["doc"], errorText: string | null): Diagnostic[] {
  if (!errorText) return [];

  const diagnostics: Diagnostic[] = [];
  // 複数行のエラーにも対応できるよう行ごとに走査
  const lines = errorText.split("\n");

  for (const raw of lines) {
    // "index:行番号:列番号: メッセージ" のパターンを抽出
    const match = raw.match(/(?:index|stdin|input):(\d+):(\d+):\s*(.+)/);
    if (match) {
      const lineNum = Math.min(Math.max(1, Number(match[1])), doc.lines);
      const colNum = Math.max(1, Number(match[2]));
      const message = match[3].trim();

      const lineInfo = doc.line(lineNum);
      const from = Math.min(lineInfo.from + (colNum - 1), lineInfo.to);
      // 列位置から行末まで（空行の場合は行全体）を赤波線の対象にする
      const to = lineInfo.to > from ? lineInfo.to : lineInfo.from;

      diagnostics.push({
        from,
        to,
        severity: "error",
        message,
      });
    }
  }

  // 行番号が取得できない全体エラー（例: "layout: orthogonal requires TALA..."）は1行目に表示
  if (diagnostics.length === 0 && doc.lines >= 1) {
    const firstLine = doc.line(1);
    diagnostics.push({
      from: firstLine.from,
      to: firstLine.to,
      severity: "error",
      message: errorText.replace(/^Error:\s*/i, "").trim(),
    });
  }

  return diagnostics;
}
export function D2CodeMirrorEditor(props: {
  value: string;
  error?: string | null;
  onChange: (nextValue: string) => void;
}) {
  let containerRef: HTMLDivElement | undefined;
  let view: EditorView | undefined;
  let isInternalUpdate = false;

  onSettled(() => {
    if (!containerRef) return;

    const startState = EditorState.create({
      doc: latest(() => props.value),
      extensions: [
        basicSetup,
        oneDark,
        d2StreamLanguage,
        lintGutter(), // 左端のガターに赤いエラーアイコンを表示
        keymap.of([indentWithTab]),
        EditorView.lineWrapping,
        EditorView.updateListener.of((update) => {
          if (update.docChanged) {
            isInternalUpdate = true;
            props.onChange(update.state.doc.toString());
            isInternalUpdate = false;
          }
        }),
        EditorView.theme({
          "&": {
            height: "100%",
            fontSize: "13px",
            borderRadius: "8px",
            overflow: "hidden",
            border: "1px solid #334155",
          },
          ".cm-scroller": {
            fontFamily: "'Fira Code', 'JetBrains Mono', monospace",
            lineHeight: "1.55",
          },
          // エラー発生行の背景色をほんのり赤く強調
          ".cm-lintRange-error": {
            backgroundColor: "rgba(239, 68, 68, 0.18)",
          },
        }),
      ],
    });

    view = new EditorView({
      state: startState,
      parent: containerRef,
    });

    // 初期マウント時に既にエラーがある場合の反映
    const initialErr = latest(() => props.error ?? null);
    if (initialErr) {
      const diags = parseD2ErrorToDiagnostics(view.state.doc, initialErr);
      view.dispatch(setDiagnostics(view.state, diags));
    }

    return () => {
      view?.destroy();
      view = undefined;
    };
  });

  // 外部（サンプル切り替え・ファイルドロップ・自動整形）からのコード変更を同期
  createEffect(
    () => latest(() => props.value),
    (nextVal) => {
      if (!view || isInternalUpdate) return;
      const currentDoc = view.state.doc.toString();
      if (currentDoc !== nextVal) {
        isInternalUpdate = true;
        try {
          view.dispatch({
            changes: { from: 0, to: currentDoc.length, insert: nextVal },
          });
        } finally {
          isInternalUpdate = false;
        }
      }
    }
  );

  // コンパイルエラー内容（props.error）が変わるたびに赤波線・ガターアイコンを更新
  createEffect(
    () => latest(() => props.error ?? null),
    (errText) => {
      if (!view) return;
      const diags = parseD2ErrorToDiagnostics(view.state.doc, errText);
      view.dispatch(setDiagnostics(view.state, diags));
    }
  );

  return (
    <div
      ref={containerRef}
      style={{
        flex: 1,
        "min-height": "0",
        display: "flex",
        "flex-direction": "column",
      }}
    />
  );
}
