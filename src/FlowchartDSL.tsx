import { createMemo, For, Show } from "solid-js";

export type FlowNodeShape = "start" | "process" | "decision";

export type FlowNode = {
  id: string;
  label: string;
  shape: FlowNodeShape;
  x: number;
  y: number;
  active?: boolean;
};

export type FlowEdge = {
  from: string;
  to: string;
  label?: string; // "Yes" | "No" など
  fromSide?: "bottom" | "right" | "left";
  toSide?: "top" | "left" | "right";
  active?: boolean;
};

// ノードの標準サイズ
const NODE_W = 140;
const NODE_H = 56;

// 接続点（アンカー）の座標を計算
function getAnchor(node: FlowNode, side: "top" | "bottom" | "left" | "right") {
  const cx = node.x + NODE_W / 2;
  const cy = node.y + NODE_H / 2;
  switch (side) {
    case "top":
      return { x: cx, y: node.y };
    case "bottom":
      return { x: cx, y: node.y + NODE_H };
    case "left":
      return { x: node.x, y: cy };
    case "right":
      return { x: node.x + NODE_W, y: cy };
  }
}

export function Flowchart(props: {
  width?: number;
  height?: number;
  nodes: FlowNode[];
  edges: FlowEdge[];
  onNodeClick?: (id: string) => void;
}) {
  const nodeMap = createMemo(() => {
    const map = new Map<string, FlowNode>();
    for (const n of props.nodes) map.set(n.id, n);
    return map;
  });

  return (
    <svg
      width={props.width ?? 700}
      height={props.height ?? 440}
      viewBox={`0 0 ${props.width ?? 700} ${props.height ?? 440}`}
      style={{
        border: "1px solid #cbd5e1",
        "border-radius": "10px",
        background: "#f8fafc",
        "user-select": "none",
      }}
    >
      <defs>
        <marker
          id="flow-arrow"
          viewBox="0 0 10 10"
          refX="9"
          refY="5"
          markerWidth="6"
          markerHeight="6"
          orient="auto-start-reverse"
        >
          <path d="M 0 1 L 10 5 L 0 9 z" fill="#64748b" />
        </marker>
        <marker
          id="flow-arrow-active"
          viewBox="0 0 10 10"
          refX="9"
          refY="5"
          markerWidth="6"
          markerHeight="6"
          orient="auto-start-reverse"
        >
          <path d="M 0 1 L 10 5 L 0 9 z" fill="#2563eb" />
        </marker>
      </defs>

      {/* エッジ（直交折れ線） */}
      <For each={props.edges}>
        {(edge) => {
          const source = () => nodeMap().get(edge.from);
          const target = () => nodeMap().get(edge.to);

          return (
            <Show when={source() && target()}>
              <FlowEdgeView
                source={source()!}
                target={target()!}
                edge={edge}
              />
            </Show>
          );
        }}
      </For>

      {/* ノード（開始・処理・条件分岐） */}
      <For each={props.nodes}>
        {(node) => (
          <FlowNodeView
            node={node}
            onClick={() => props.onNodeClick?.(node.id)}
          />
        )}
      </For>
    </svg>
  );
}

function FlowNodeView(props: { node: FlowNode; onClick?: () => void }) {
  const stroke = () => (props.node.active ? "#2563eb" : "#64748b");
  const fill = () => {
    if (props.node.active) return "#eff6ff";
    if (props.node.shape === "start") return "#f1f5f9";
    if (props.node.shape === "decision") return "#fefce8";
    return "#ffffff";
  };

  return (
    <g
      transform={`translate(${props.node.x}, ${props.node.y})`}
      onClick={props.onClick}
      style={{ cursor: "pointer" }}
    >
      {/* 1. 開始・終了ノード（カプセル型） */}
      <Show when={props.node.shape === "start"}>
        <rect
          width={NODE_W}
          height={NODE_H}
          rx={NODE_H / 2}
          fill={fill()}
          stroke={stroke()}
          stroke-width="2"
        />
      </Show>

      {/* 2. 処理ノード（長方形） */}
      <Show when={props.node.shape === "process"}>
        <rect
          width={NODE_W}
          height={NODE_H}
          rx="6"
          fill={fill()}
          stroke={stroke()}
          stroke-width="2"
        />
      </Show>

      {/* 3. 条件分岐ノード（ひし形） */}
      <Show when={props.node.shape === "decision"}>
        <polygon
          points={`${NODE_W / 2},0 ${NODE_W},${NODE_H / 2} ${NODE_W / 2},${NODE_H} 0,${NODE_H / 2}`}
          fill={fill()}
          stroke={stroke()}
          stroke-width="2"
        />
      </Show>

      <text
        x={NODE_W / 2}
        y={NODE_H / 2 + 5}
        text-anchor="middle"
        font-size="13"
        font-weight="600"
        fill="#1e293b"
      >
        {props.node.label}
      </text>
    </g>
  );
}

function FlowEdgeView(props: {
  source: FlowNode;
  target: FlowNode;
  edge: FlowEdge;
}) {
  const points = createMemo(() => {
    const fromSide = props.edge.fromSide ?? "bottom";
    const toSide = props.edge.toSide ?? "top";
    const p1 = getAnchor(props.source, fromSide);
    const p2 = getAnchor(props.target, toSide);

    // 横方向に出る分岐（例: ひし形の右から出て下へ向かう）の折れ線計算
    if (fromSide === "right" && toSide === "top") {
      return `M ${p1.x} ${p1.y} L ${p2.x} ${p1.y} L ${p2.x} ${p2.y}`;
    }
    // 縦方向のクランク折れ線
    const midY = (p1.y + p2.y) / 2;
    return `M ${p1.x} ${p1.y} L ${p1.x} ${midY} L ${p2.x} ${midY} L ${p2.x} ${p2.y}`;
  });

  const labelPos = createMemo(() => {
    const p1 = getAnchor(props.source, props.edge.fromSide ?? "bottom");
    const p2 = getAnchor(props.target, props.edge.toSide ?? "top");
    return {
      x: (p1.x + p2.x) / 2 + (props.edge.fromSide === "right" ? 12 : -18),
      y: (p1.y + p2.y) / 2 - 6,
    };
  });

  const color = () => (props.edge.active ? "#2563eb" : "#64748b");

  return (
    <g>
      <path
        d={points()}
        fill="none"
        stroke={color()}
        stroke-width={props.edge.active ? "2.5" : "1.8"}
        marker-end={
          props.edge.active ? "url(#flow-arrow-active)" : "url(#flow-arrow)"
        }
      />
      <Show when={props.edge.label}>
        <text
          x={labelPos().x}
          y={labelPos().y}
          font-size="11"
          font-weight="700"
          fill={color()}
        >
          {props.edge.label}
        </text>
      </Show>
    </g>
  );
}
