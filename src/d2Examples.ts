export type D2Example = {
  id: string;
  title: string;
  category: string;
  code: string;
};

// 1. プロジェクトルートの examples/ 配下にある全 .d2 ファイルを再帰的に取得
const repoExampleModules = import.meta.glob("../examples/**/*.d2", {
  query: "?raw",
  import: "default",
  eager: true,
}) as Record<string, string>;

const REPO_EXAMPLES: D2Example[] = Object.entries(repoExampleModules)
  .sort(([pathA], [pathB]) => pathA.localeCompare(pathB))
  .map(([filePath, content]) => {
    // "../examples/annotation/dns.d2" -> "annotation/dns.d2"
    const relativePath = filePath.replace(/^\.\.\/examples\//, "");
    const parts = relativePath.split("/");
    const fileName = parts.pop() ?? relativePath;
    const category =
      parts.length > 0 ? `examples/${parts.join("/")}` : "examples (ルート)";

    return {
      id: `example-${relativePath}`,
      title: fileName,
      category,
      code: content,
    };
  });

// 2. src/d2/ 配下のローカルファイル（既存機能）
const localD2Modules = import.meta.glob("./d2/*.d2", {
  query: "?raw",
  import: "default",
  eager: true,
}) as Record<string, string>;

const LOCAL_D2_EXAMPLES: D2Example[] = Object.entries(localD2Modules).map(
  ([filePath, content]) => {
    const fileName = filePath.split("/").pop() ?? filePath;
    return {
      id: `local-${fileName}`,
      title: `📁 ${fileName}`,
      category: "ローカル (.d2)",
      code: content,
    };
  }
);

// 3. 組み込みサンプル
const BUILTIN_EXAMPLES: D2Example[] = [
  {
    id: "approval-flow",
    title: "1. 稟議・承認フローチャート",
    category: "組み込みサンプル",
    code: `direction: down

start: 申請受付 {
  shape: oval
  style.fill: "#f1f5f9"
}

check: 金額 10万円以上? {
  shape: diamond
  style.fill: "#fefce8"
}

auto: 自動承認 {
  shape: rectangle
  style.fill: "#eff6ff"
}

manager: 上長レビュー {
  shape: rectangle
  style.fill: "#fff1f2"
}

end: 処理完了 {
  shape: oval
  style.fill: "#f1f5f9"
}

start -> check
check -> auto: No
check -> manager: Yes {
  style.stroke: "#e11d48"
  style.stroke-dash: 4
}
auto -> end
manager -> end
`,
  },
  {
    id: "cloud-arch",
    title: "2. Web システム構成図（コンテナ表現）",
    category: "組み込みサンプル",
    code: `direction: right

user: ユーザー {
  shape: person
}

aws: AWS Cloud {
  style.fill: "#f8fafc"
  alb: Load Balancer
  ecs: App Server (SolidStart)
  rds: Primary DB {
    shape: cylinder
    style.fill: "#dbeafe"
  }

  alb -> ecs: HTTPS
  ecs -> rds: SQL Query
}

user -> aws.alb: Request
`,
  },
  {
    id: "sequence",
    title: "3. 認証シーケンス図",
    category: "組み込みサンプル",
    code: `
layout: sequence

client: Browser
auth: Auth Server
db: User DB

client -> auth: POST /login
auth -> db: ユーザー検索
db -> auth: ハッシュ済みパスワード
auth -> client: JWT トークン発行

`,
  },
  {
    id: "er-diagram",
    title: "4. ER図（テーブル定義）",
    category: "組み込みサンプル",
    code: `direction: right

users: {
  shape: sql-table
  id: int {constraint: primary-key}
  email: varchar {constraint: unique}
  created_at: timestamp
}

orders: {
  shape: sql-table
  id: int {constraint: primary-key}
  user_id: int {constraint: foreign-key}
  total_amount: int
}

orders.user_id -> users.id
`,
  },
];

// すべてを結合してエクスポート
export const D2_EXAMPLES: D2Example[] = [
  ...BUILTIN_EXAMPLES,
  ...LOCAL_D2_EXAMPLES,
  ...REPO_EXAMPLES,
];

export type D2ThemeOption = {
  id: number;
  name: string;
};

export const D2_THEMES: D2ThemeOption[] = [
  { id: 0, name: "Default (Neutral)" },
  { id: 1, name: "Neutral Grey" },
  { id: 3, name: "Flagship Terrastruct" },
  { id: 4, name: "Cool Classics" },
  { id: 5, name: "Mixed Berry Blue" },
  { id: 6, name: "Grape Soda" },
  { id: 7, name: "Aubergine" },
  { id: 8, name: "Colorblind Clear" },
  { id: 100, name: "Vanilla Nitro Cola" },
  { id: 101, name: "Orange Creamsicle" },
  { id: 102, name: "Shirley Temple" },
  { id: 103, name: "Earth Tones" },
  { id: 104, name: "Everglade Green" },
  { id: 105, name: "Buttered Toast" },
  { id: 200, name: "Dark Mauve (ダーク)" },
  { id: 300, name: "Terminal (モノスペース風)" },
  { id: 301, name: "Terminal Grayscale" },
];
