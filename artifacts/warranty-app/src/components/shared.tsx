import { Badge } from "@/components/ui/badge";
import { Progress } from "@/components/ui/progress";

export function DecisionBadge({ decision }: { decision?: string | null }) {
  if (!decision) return <Badge variant="outline">Pending</Badge>;

  if (decision === "Valid") {
    return (
      <Badge className="bg-emerald-600 hover:bg-emerald-700 text-white border-transparent">
        Valid
      </Badge>
    );
  }
  if (decision === "Not Valid") {
    return (
      <Badge variant="destructive" className="bg-destructive hover:bg-destructive/90 text-destructive-foreground border-transparent">
        Not Valid
      </Badge>
    );
  }
  if (decision === "Requires Inspection") {
    return (
      <Badge variant="outline" className="bg-amber-500/10 text-amber-600 border-amber-500/20 hover:bg-amber-500/20">
        Requires Inspection
      </Badge>
    );
  }
  return <Badge variant="outline">{decision}</Badge>;
}

export function ConfidenceMeter({ confidence }: { confidence?: number | null }) {
  if (confidence === undefined || confidence === null) return null;
  
  let colorClass = "bg-primary";
  if (confidence >= 80) colorClass = "bg-emerald-600";
  else if (confidence >= 60) colorClass = "bg-amber-500";
  else colorClass = "bg-destructive";

  return (
    <div className="flex items-center gap-3">
      <div className="w-24 h-2 rounded-full bg-secondary overflow-hidden">
        <div 
          className={`h-full ${colorClass} transition-all duration-500`} 
          style={{ width: `\${confidence}%` }} 
        />
      </div>
      <span className="text-xs font-mono font-medium">{confidence}%</span>
    </div>
  );
}