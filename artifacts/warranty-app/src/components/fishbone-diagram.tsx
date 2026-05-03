const W = 920;
const H = 540;
const SPINE_Y = H / 2;
const SPINE_X1 = 60;
const SPINE_X2 = 760;

const DARK_NAVY = "#0D1B3E";
const STEEL = "#1A5F9C";
const LABEL_BG = "#1A5F9C";
const LIGHT_BLUE = "#D6E8F7";
const GRAY = "#374151";
const LIGHT_GRAY = "#F1F5F9";
const SPINE_COLOR = "#1A5F9C";

const JUNCTION_XS = [220, 420, 620];

const TOP_CATS = ["Material", "Method", "Machine"];
const BOT_CATS = ["Man", "Environment", "Measurement"];

const TOP_START_Y = 88;
const BOT_START_Y = H - 88;

function wrapText(text: string, maxChars = 24, maxLines = 3): string[] {
  if (!text) return ["—"];
  const words = text.split(" ");
  const lines: string[] = [];
  let line = "";
  for (const w of words) {
    if ((line + " " + w).trim().length > maxChars) {
      if (line) lines.push(line.trim());
      line = w;
      if (lines.length >= maxLines) break;
    } else {
      line = line ? line + " " + w : w;
    }
  }
  if (line && lines.length < maxLines) lines.push(line.trim());
  return lines;
}

interface Props {
  fishbone: Record<string, string>;
  effectLabel?: string;
}

export function FishboneDiagram({ fishbone, effectLabel = "Failure Event" }: Props) {
  const FONT = "system-ui, -apple-system, sans-serif";
  const LINE_H = 13;

  return (
    <div className="overflow-x-auto rounded-lg border bg-white">
      <svg width={W} height={H} viewBox={`0 0 ${W} ${H}`} xmlns="http://www.w3.org/2000/svg">

        {/* ── Background ── */}
        <rect width={W} height={H} fill="#FAFCFF" />
        <rect width={W} height={H} fill="none" stroke="#E2E8F0" strokeWidth={1} />

        {/* ── Spine ── */}
        <line x1={SPINE_X1} y1={SPINE_Y} x2={SPINE_X2} y2={SPINE_Y}
          stroke={SPINE_COLOR} strokeWidth={3} strokeLinecap="round" />
        <polygon
          points={`${SPINE_X2},${SPINE_Y} ${SPINE_X2 - 16},${SPINE_Y - 9} ${SPINE_X2 - 16},${SPINE_Y + 9}`}
          fill={SPINE_COLOR}
        />

        {/* ── Effect box ── */}
        <rect x={SPINE_X2} y={SPINE_Y - 46} width={155} height={92} rx={8} fill={DARK_NAVY} />
        <text x={SPINE_X2 + 77} y={SPINE_Y - 16} textAnchor="middle"
          fill="white" fontSize={9} fontWeight="bold" fontFamily={FONT} letterSpacing="0.5">
          FAILURE EVENT
        </text>
        <line x1={SPINE_X2 + 12} y1={SPINE_Y - 2} x2={SPINE_X2 + 143} y2={SPINE_Y - 2}
          stroke={STEEL} strokeWidth={0.8} opacity={0.5} />
        {wrapText(effectLabel, 18, 2).map((line, li) => (
          <text key={li} x={SPINE_X2 + 77} y={SPINE_Y + 14 + li * 12}
            textAnchor="middle" fill={LIGHT_BLUE} fontSize={8.5} fontFamily={FONT}>
            {line}
          </text>
        ))}

        {/* ── Top Branches ── */}
        {TOP_CATS.map((cat, i) => {
          const jx = JUNCTION_XS[i];
          const bx = jx - 10;
          const by = TOP_START_Y;
          const text = fishbone[cat] || "No data";
          const lines = wrapText(text, 24, 4);
          const LBL_W = 130;
          const LBL_H = 24;

          return (
            <g key={cat}>
              {/* Branch line */}
              <line x1={bx} y1={by + LBL_H + 4} x2={jx} y2={SPINE_Y}
                stroke="#94A3B8" strokeWidth={1.8} strokeDasharray="4 2" />

              {/* Label badge */}
              <rect x={bx - LBL_W / 2} y={by} width={LBL_W} height={LBL_H} rx={5} fill={LABEL_BG} />
              <text x={bx} y={by + 16} textAnchor="middle"
                fill="white" fontSize={10} fontWeight="bold" fontFamily={FONT}>
                {cat}
              </text>

              {/* Cause text — above label */}
              {lines.map((line, li) => (
                <text key={li}
                  x={bx}
                  y={by - 6 - (lines.length - 1 - li) * LINE_H}
                  textAnchor="middle"
                  fill={GRAY}
                  fontSize={8.5}
                  fontFamily={FONT}>
                  {line}
                </text>
              ))}

              {/* Junction dot */}
              <circle cx={jx} cy={SPINE_Y} r={4} fill={STEEL} />
            </g>
          );
        })}

        {/* ── Bottom Branches ── */}
        {BOT_CATS.map((cat, i) => {
          const jx = JUNCTION_XS[i];
          const bx = jx - 10;
          const by = BOT_START_Y;
          const text = fishbone[cat] || "No data";
          const lines = wrapText(text, 24, 4);
          const LBL_W = 130;
          const LBL_H = 24;

          return (
            <g key={cat}>
              {/* Branch line */}
              <line x1={bx} y1={by - 4} x2={jx} y2={SPINE_Y}
                stroke="#94A3B8" strokeWidth={1.8} strokeDasharray="4 2" />

              {/* Label badge */}
              <rect x={bx - LBL_W / 2} y={by - LBL_H} width={LBL_W} height={LBL_H} rx={5} fill={LABEL_BG} />
              <text x={bx} y={by - LBL_H + 16} textAnchor="middle"
                fill="white" fontSize={10} fontWeight="bold" fontFamily={FONT}>
                {cat}
              </text>

              {/* Cause text — below label */}
              {lines.map((line, li) => (
                <text key={li}
                  x={bx}
                  y={by + 10 + li * LINE_H}
                  textAnchor="middle"
                  fill={GRAY}
                  fontSize={8.5}
                  fontFamily={FONT}>
                  {line}
                </text>
              ))}

              {/* Junction dot */}
              <circle cx={jx} cy={SPINE_Y} r={4} fill={STEEL} />
            </g>
          );
        })}

        {/* ── Legend ── */}
        <rect x={10} y={H - 22} width={200} height={14} fill="none" />
        <text x={14} y={H - 11} fill="#94A3B8" fontSize={7.5} fontFamily={FONT} fontStyle="italic">
          Ishikawa Fishbone — 6M Root Cause Classification
        </text>
      </svg>
    </div>
  );
}
