import { createStore } from "solid-js";
import { Flowchart, type FlowNode, type FlowEdge } from "./FlowchartDSL";

export default function ApprovalFlowApp() {
  const [flow, setFlow] = createStore<{ nodes: FlowNode[]; edges: FlowEdge[] }>({
    nodes: [
      { id: "start", label: "申請受付", shape: "start", x: 120, y: 24, active: true },
      { id: "check", label: "金額 10万円以上?", shape: "decision", x: 120, y: 120, active: true },
      { id: "auto", label: "自動承認", shape: "process", x: 120, y: 240, active: true },
      { id: "manager", label: "上長レビュー", shape: "process", x: 360, y: 240, active: false },
      { id: "end", label: "処理完了", shape: "start", x: 120, y: 350, active: true },
    ],
    edges: [
      { from: "start", to: "check", active: true },
      { from: "check", to: "auto", label: "No", fromSide: "bottom", toSide: "top", active: true },
      { from: "check", to: "manager", label: "Yes", fromSide: "right", toSide: "top", active: false },
      { from: "auto", to: "end", active: true },
      { from: "manager", to: "end", fromSide: "bottom", toSide: "right", active: false },
    ],
  });

  // 条件分岐（Yes / No）のシミュレーション切り替え
  const simulateBranch = (isHighAmount: boolean) => {
    setFlow((draft) => {
      const setNodeActive = (id: string, val: boolean) => {
        const n = draft.nodes.find((item) => item.id === id);
        if (n) n.active = val;
      };
      const setEdgeActive = (from: string, to: string, val: boolean) => {
        const e = draft.edges.find((item) => item.from === from && item.to === to);
        if (e) e.active = val;
      };

      setNodeActive("auto", !isHighAmount);
      setNodeActive("manager", isHighAmount);

      setEdgeActive("check", "auto", !isHighAmount);
      setEdgeActive("auto", "end", !isHighAmount);

      setEdgeActive("check", "manager", isHighAmount);
      setEdgeActive("manager", "end", isHighAmount);
    });
  };

  return (
    <div style={{ padding: "16px", "font-family": "sans-serif" }}>
      <div style={{ "margin-bottom": "12px", display: "flex", gap: "8px" }}>
        <button onClick={() => simulateBranch(false)}>
          通常ルート（10万円未満 / No）
        </button>
        <button onClick={() => simulateBranch(true)}>
          承認ルート（10万円以上 / Yes）
        </button>
      </div>

      <Flowchart nodes={flow.nodes} edges={flow.edges} />
    </div>
  );
}
