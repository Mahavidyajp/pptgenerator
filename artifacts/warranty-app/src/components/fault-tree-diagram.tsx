interface FTANode {
  node?: string;
  name?: string;
  label?: string;
  children?: FTANode[];
}

interface LayoutNode {
  label: string;
  x: number;
  y: number;
  width: number;
  depth: number;
  children: LayoutNode[];
}

const NODE_W = 164;
const NODE_H = 54;
const H_GAP = 18;
const V_GAP = 76;
const PAD = 24;

function getLabel(node: FTANode): string {
  return (node.node || node.name || node.label || "?").trim();
}

function subtreeWidth(node: FTANode): number {
  const children = node.children || [];
  if (children.length === 0) return NODE_W + H_GAP;
  return children.reduce((s, c) => s + subtreeWidth(c), 0);
}

function layoutTree(node: FTANode, depth: number, leftX: number): LayoutNode {
  const children = (node.children || []).filter(c => c && typeof c === "object");
  const label = getLabel(node);

  if (children.length === 0) {
    const w = NODE_W + H_GAP;
    return { label, x: leftX + w / 2, y: depth * (NODE_H + V_GAP) + PAD, width: w, depth, children: [] };
  }

  const posChildren: LayoutNode[] = [];
  let cx = leftX;
  for (const c of children) {
    const lc = layoutTree(c, depth + 1, cx);
    posChildren.push(lc);
    cx += lc.width;
  }
  const totalW = cx - leftX;

  return {
    label,
    x: leftX + totalW / 2,
    y: depth * (NODE_H + V_GAP) + PAD,
    width: totalW,
    depth,
    children: posChildren,
  };
}

function maxDepth(node: FTANode, d = 0): number {
  const children = node.children || [];
  if (!children.length) return d;
  return Math.max(...children.map(c => maxDepth(c, d + 1)));
}

function collectAll(node: LayoutNode, nodes: LayoutNode[], edges: { x1: number; y1: number; x2: number; y2: number }[]) {
  nodes.push(node);
  for (const c of node.children) {
    edges.push({ x1: node.x, y1: node.y + NODE_H, x2: c.x, y2: c.y });
    collectAll(c, nodes, edges);
  }
}

function wrapLabel(text: string, maxChars = 22): string[] {
  const words = text.split(" ");
  const lines: string[] = [];
  let line = "";
  for (const w of words) {
    if ((line + " " + w).trim().length > maxChars) {
      if (line) lines.push(line.trim());
      line = w;
    } else {
      line = line ? line + " " + w : w;
    }
    if (lines.length >= 3) break;
  }
  if (line && lines.length < 3) lines.push(line.trim());
  return lines;
}

export function FaultTreeDiagram({ tree }: { tree: unknown }) {
  if (!tree || typeof tree !== "object" || Array.isArray(tree)) {
    return <p className="text-muted-foreground text-sm p-4">No FTA data available.</p>;
  }

  const root = tree as FTANode;
  const positioned = layoutTree(root, 0, 0);
  const nodes: LayoutNode[] = [];
  const edges: { x1: number; y1: number; x2: number; y2: number }[] = [];
  collectAll(positioned, nodes, edges);

  const depth = maxDepth(root);
  const svgW = Math.max(positioned.width + PAD * 2, 400);
  const svgH = (depth + 1) * (NODE_H + V_GAP) + PAD * 2;

  const COLORS = [
    { fill: "#0D1B3E", text: "#ffffff", stroke: "#1A5F9C" },
    { fill: "#1A5F9C", text: "#ffffff", stroke: "#2980b9" },
    { fill: "#EFF6FF", text: "#1e3a5f", stroke: "#93C5FD" },
    { fill: "#F8FAFC", text: "#374151", stroke: "#CBD5E1" },
  ];

  return (
    <div className="overflow-x-auto rounded-lg border bg-white">
      <svg
        width={svgW}
        height={svgH}
        viewBox={`0 0 ${svgW} ${svgH}`}
        xmlns="http://www.w3.org/2000/svg"
      >
        <defs>
          <marker id="arrow" markerWidth="8" markerHeight="8" refX="4" refY="4" orient="auto">
            <path d="M0,0 L0,8 L8,4 z" fill="#94A3B8" />
          </marker>
        </defs>

        {edges.map((e, i) => {
          const mx = (e.x1 + e.x2) / 2;
          const my1 = e.y1 + V_GAP * 0.35;
          const my2 = e.y2 - V_GAP * 0.35;
          return (
            <path
              key={`e-${i}`}
              d={`M ${e.x1} ${e.y1} C ${e.x1} ${my1}, ${e.x2} ${my2}, ${e.x2} ${e.y2}`}
              fill="none"
              stroke="#CBD5E1"
              strokeWidth={1.5}
            />
          );
        })}

        {nodes.map((n, i) => {
          const c = COLORS[Math.min(n.depth, COLORS.length - 1)];
          const lines = wrapLabel(n.label, n.depth === 0 ? 26 : 22);
          const lineH = 13;
          const textBlockH = lines.length * lineH;
          const textY = n.y + (NODE_H - textBlockH) / 2 + lineH * 0.8;

          return (
            <g key={`n-${i}`}>
              <rect
                x={n.x - NODE_W / 2}
                y={n.y}
                width={NODE_W}
                height={NODE_H}
                rx={7}
                fill={c.fill}
                stroke={c.stroke}
                strokeWidth={1.5}
              />
              {lines.map((line, li) => (
                <text
                  key={li}
                  x={n.x}
                  y={textY + li * lineH}
                  textAnchor="middle"
                  fill={c.text}
                  fontSize={n.depth === 0 ? 11 : 9.5}
                  fontWeight={n.depth === 0 ? "bold" : "normal"}
                  fontFamily="system-ui, sans-serif"
                >
                  {line}
                </text>
              ))}
              {n.children.length === 0 && (
                <rect
                  x={n.x - NODE_W / 2}
                  y={n.y}
                  width={4}
                  height={NODE_H}
                  rx={3}
                  fill="#22C55E"
                  opacity={0.7}
                />
              )}
            </g>
          );
        })}
      </svg>
    </div>
  );
}
