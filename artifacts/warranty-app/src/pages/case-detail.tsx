import { useGetCase, getGetCaseQueryKey } from "@workspace/api-client-react";
import { useParams } from "wouter";
import { Layout } from "@/components/layout";
import { DecisionBadge, ConfidenceMeter } from "@/components/shared";
import { Button } from "@/components/ui/button";
import { Skeleton } from "@/components/ui/skeleton";
import { Alert, AlertDescription, AlertTitle } from "@/components/ui/alert";
import { ShieldAlert, Download, AlertTriangle, ArrowLeft, Camera, ChevronLeft, ChevronRight } from "lucide-react";
import { Link } from "wouter";
import {
  Accordion,
  AccordionContent,
  AccordionItem,
  AccordionTrigger,
} from "@/components/ui/accordion";
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import { format } from "date-fns";
import { FaultTreeDiagram } from "@/components/fault-tree-diagram";
import { FishboneDiagram } from "@/components/fishbone-diagram";
import { useState, useEffect } from "react";

function useImages(caseId: string) {
  const [images, setImages] = useState<string[]>([]);
  const [loading, setLoading] = useState(false);

  useEffect(() => {
    if (!caseId) return;
    setLoading(true);
    fetch(`/api/images/${caseId}`)
      .then(r => r.json())
      .then(d => setImages(d.images || []))
      .catch(() => setImages([]))
      .finally(() => setLoading(false));
  }, [caseId]);

  return { images, loading };
}

function ImageGallery({ images, loading }: { images: string[]; loading: boolean }) {
  const [idx, setIdx] = useState(0);

  if (loading) {
    return (
      <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
        {[0, 1, 2, 3].map(i => <Skeleton key={i} className="aspect-video w-full rounded-lg" />)}
      </div>
    );
  }

  if (!images.length) {
    return (
      <div className="flex flex-col items-center justify-center py-10 text-muted-foreground gap-2">
        <Camera className="w-8 h-8 opacity-30" />
        <p className="text-sm">No images extracted from this case file.</p>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {/* Main viewer */}
      <div className="relative bg-black rounded-lg overflow-hidden flex items-center justify-center" style={{ minHeight: 320 }}>
        <img
          src={`data:image/jpeg;base64,${images[idx]}`}
          alt={`Evidence image ${idx + 1}`}
          className="max-h-80 w-full object-contain"
        />
        {images.length > 1 && (
          <>
            <button
              onClick={() => setIdx(i => (i - 1 + images.length) % images.length)}
              className="absolute left-2 top-1/2 -translate-y-1/2 bg-black/50 hover:bg-black/70 text-white rounded-full p-1.5 transition-colors"
            >
              <ChevronLeft className="w-5 h-5" />
            </button>
            <button
              onClick={() => setIdx(i => (i + 1) % images.length)}
              className="absolute right-2 top-1/2 -translate-y-1/2 bg-black/50 hover:bg-black/70 text-white rounded-full p-1.5 transition-colors"
            >
              <ChevronRight className="w-5 h-5" />
            </button>
            <div className="absolute bottom-2 right-3 bg-black/50 text-white text-xs px-2 py-0.5 rounded-full">
              {idx + 1} / {images.length}
            </div>
          </>
        )}
      </div>
      {/* Thumbnails */}
      {images.length > 1 && (
        <div className="flex gap-2 flex-wrap">
          {images.map((img, i) => (
            <button
              key={i}
              onClick={() => setIdx(i)}
              className={`relative w-16 h-16 rounded border-2 overflow-hidden flex-shrink-0 transition-all ${
                i === idx ? "border-primary shadow-md scale-105" : "border-transparent opacity-60 hover:opacity-90"
              }`}
            >
              <img
                src={`data:image/jpeg;base64,${img}`}
                alt={`Thumb ${i + 1}`}
                className="w-full h-full object-cover"
              />
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

export default function CaseDetail() {
  const { id } = useParams<{ id: string }>();
  const { data: caseDetail, isLoading, error } = useGetCase(id || "", {
    query: { enabled: !!id, queryKey: getGetCaseQueryKey(id || "") }
  });
  const { images, loading: imagesLoading } = useImages(id || "");

  const handleDownload = () => {
    if (id) window.open(`/api/download/${id}`, "_blank");
  };

  if (isLoading) {
    return (
      <Layout>
        <div className="space-y-6">
          <Skeleton className="h-12 w-1/3" />
          <Skeleton className="h-32 w-full" />
          <Skeleton className="h-64 w-full" />
        </div>
      </Layout>
    );
  }

  if (error || !caseDetail) {
    return (
      <Layout>
        <Alert variant="destructive">
          <AlertTriangle className="h-4 w-4" />
          <AlertTitle>Error</AlertTitle>
          <AlertDescription>Failed to load case details. The case might not exist.</AlertDescription>
        </Alert>
      </Layout>
    );
  }

  const analysis = caseDetail.analysis;
  const hasHighRiskRPN = analysis?.fmea_scores?.some(s => s.rpn > 200);
  const hasLowConfidence = analysis?.confidence_level !== undefined && analysis.confidence_level < 60;
  const showEscalationWarning = hasHighRiskRPN || hasLowConfidence;

  const fishboneData = (analysis as any)?.fishbone as Record<string, string> | undefined;
  const ftaTree = (analysis as any)?.fta_tree;

  return (
    <Layout>
      <div className="flex flex-col gap-6 pb-12">

        {/* Header */}
        <div className="flex items-center gap-4">
          <Link href="/dashboard">
            <Button variant="ghost" size="icon" className="h-8 w-8">
              <ArrowLeft className="h-4 w-4" />
            </Button>
          </Link>
          <h1 className="text-2xl font-bold tracking-tight font-mono">CASE: {caseDetail.case_id}</h1>
          <div className="ml-auto">
            <Button onClick={handleDownload} variant="outline">
              <Download className="w-4 h-4 mr-2" />
              Download PPT
            </Button>
          </div>
        </div>

        {/* Escalation alert */}
        {showEscalationWarning && (
          <Alert variant="destructive" className="bg-destructive/10 border-destructive/30 text-destructive">
            <ShieldAlert className="h-5 w-5" />
            <AlertTitle className="font-semibold text-base">Escalation Required</AlertTitle>
            <AlertDescription className="mt-1">
              {hasHighRiskRPN && "Critical risk identified (RPN > 200). "}
              {hasLowConfidence && "AI analysis confidence is below threshold (< 60%). "}
              Manual engineering review is mandatory.
            </AlertDescription>
          </Alert>
        )}

        {/* Metadata + Decision bar */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
          <div className="col-span-2 bg-card border rounded-lg p-6 shadow-sm">
            <div className="grid grid-cols-2 md:grid-cols-4 gap-6">
              <div>
                <div className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-1">VIN</div>
                <div className="font-mono text-sm">{caseDetail.vin || '—'}</div>
              </div>
              <div>
                <div className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-1">Dealer</div>
                <div className="text-sm font-medium">{caseDetail.dealer_name || '—'}</div>
              </div>
              <div>
                <div className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-1">Date</div>
                <div className="text-sm">
                  {caseDetail.report_date
                    ? (() => { try { return format(new Date(caseDetail.report_date), 'MMM d, yyyy'); } catch { return caseDetail.report_date; } })()
                    : '—'}
                </div>
              </div>
              <div>
                <div className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-1">Mileage</div>
                <div className="text-sm">{caseDetail.km || '—'}</div>
              </div>
            </div>
            {(caseDetail as any).registration && (
              <div className="mt-4 pt-4 border-t">
                <div className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-1">Registration</div>
                <div className="font-mono text-sm">{(caseDetail as any).registration}</div>
              </div>
            )}
          </div>
          <div className="bg-card border rounded-lg p-6 shadow-sm flex flex-col justify-center">
            <div className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-3">Decision Overview</div>
            <div className="flex items-center justify-between mb-4">
              <DecisionBadge decision={caseDetail.status?.toLowerCase() === 'analyzed' ? analysis?.warranty_decision : 'Pending'} />
            </div>
            {analysis && <ConfidenceMeter confidence={analysis.confidence_level} />}
          </div>
        </div>

        {/* Issue + Phenomena + Suspected Vehicle (image-rich section) */}
        {analysis && !analysis.insufficient_data && (
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            <div className="bg-card border rounded-lg p-6 shadow-sm space-y-5">
              <div>
                <h3 className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-2">Issue Description</h3>
                <p className="text-sm leading-relaxed">{analysis.issue_description || '—'}</p>
              </div>
              <div className="border-t pt-4">
                <h3 className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-2">Failure Phenomena</h3>
                <p className="text-sm leading-relaxed">{analysis.failure_phenomena || '—'}</p>
              </div>
              <div className="border-t pt-4">
                <h3 className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-2">Suspected Components</h3>
                {analysis.suspected_components && analysis.suspected_components.length > 0 ? (
                  <div className="flex flex-wrap gap-2">
                    {analysis.suspected_components.map((c, i) => (
                      <span key={i} className="px-3 py-1 rounded-full border bg-muted/50 text-xs font-medium">{c}</span>
                    ))}
                  </div>
                ) : <p className="text-sm text-muted-foreground">None identified.</p>}
              </div>
            </div>

            {/* Failure Evidence Images */}
            <div className="bg-card border rounded-lg p-6 shadow-sm">
              <h3 className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-4 flex items-center gap-2">
                <Camera className="w-3.5 h-3.5" />
                Failure Evidence / Vehicle Photos
              </h3>
              <ImageGallery images={images} loading={imagesLoading} />
            </div>
          </div>
        )}

        {/* No analysis state */}
        {!analysis && caseDetail.status !== 'Analyzed' && (
          <div className="border rounded-lg p-12 text-center bg-muted/20">
            <h3 className="font-semibold text-lg mb-2">Analysis Pending</h3>
            <p className="text-muted-foreground mb-6">This case has not been analyzed by the AI engine yet.</p>
            <Link href="/upload">
              <Button>Go to Upload / Run Analysis</Button>
            </Link>
          </div>
        )}

        {/* Insufficient data */}
        {analysis?.insufficient_data && (
          <div className="border border-amber-200 bg-amber-50 rounded-lg p-8 dark:bg-amber-900/10 dark:border-amber-900/50">
            <div className="flex items-center gap-3 text-amber-700 dark:text-amber-500 mb-4">
              <AlertTriangle className="w-6 h-6" />
              <h3 className="text-lg font-semibold">Insufficient Data for Analysis</h3>
            </div>
            <p className="text-amber-800/80 dark:text-amber-200/80 mb-4">
              The provided dealer report does not contain enough information to generate a complete warranty pre-analysis.
            </p>
            {analysis.missing_fields && analysis.missing_fields.length > 0 && (
              <div className="bg-white/50 dark:bg-black/20 p-4 rounded border border-amber-200/50">
                <h4 className="font-semibold text-sm mb-2 uppercase tracking-wider text-amber-900/70">Missing Required Fields</h4>
                <ul className="list-disc pl-5 space-y-1">
                  {analysis.missing_fields.map((f, i) => (
                    <li key={i} className="text-sm font-mono text-amber-900 dark:text-amber-300">{f}</li>
                  ))}
                </ul>
              </div>
            )}
          </div>
        )}

        {/* Main analysis accordion */}
        {analysis && !analysis.insufficient_data && (
          <div className="bg-card border rounded-lg shadow-sm overflow-hidden">
            <Accordion type="multiple" className="w-full" defaultValue={["summary", "fmea"]}>

              {/* Summary */}
              <AccordionItem value="summary" className="border-b-0">
                <AccordionTrigger className="px-6 py-4 hover:bg-muted/30 hover:no-underline font-semibold text-base uppercase tracking-wider">
                  Report Summary &amp; Conclusion
                </AccordionTrigger>
                <AccordionContent className="px-6 pb-6 text-sm leading-relaxed border-t pt-4">
                  <div className="grid gap-6">
                    <div>
                      <h4 className="font-semibold text-muted-foreground uppercase tracking-wider text-xs mb-2">Report Summary</h4>
                      <p>{analysis.report_summary || "No summary provided."}</p>
                    </div>
                    <div>
                      <h4 className="font-semibold text-muted-foreground uppercase tracking-wider text-xs mb-2">Conclusion</h4>
                      <p>{analysis.conclusion || "No conclusion provided."}</p>
                    </div>
                  </div>
                </AccordionContent>
              </AccordionItem>

              <div className="w-full h-px bg-border" />

              {/* FMEA */}
              <AccordionItem value="fmea" className="border-b-0">
                <AccordionTrigger className="px-6 py-4 hover:bg-muted/30 hover:no-underline font-semibold text-base uppercase tracking-wider">
                  FMEA Risk Assessment
                </AccordionTrigger>
                <AccordionContent className="px-0 pb-0 border-t pt-0">
                  {analysis.fmea_scores && analysis.fmea_scores.length > 0 ? (
                    <Table>
                      <TableHeader className="bg-muted/50">
                        <TableRow>
                          <TableHead className="font-semibold text-xs tracking-wider uppercase text-muted-foreground pl-6">Component</TableHead>
                          <TableHead className="font-semibold text-xs tracking-wider uppercase text-muted-foreground">Failure Mode</TableHead>
                          <TableHead className="font-semibold text-xs tracking-wider uppercase text-muted-foreground text-center">SEV</TableHead>
                          <TableHead className="font-semibold text-xs tracking-wider uppercase text-muted-foreground text-center">OCC</TableHead>
                          <TableHead className="font-semibold text-xs tracking-wider uppercase text-muted-foreground text-center">DET</TableHead>
                          <TableHead className="font-semibold text-xs tracking-wider uppercase text-muted-foreground text-center pr-6">RPN</TableHead>
                        </TableRow>
                      </TableHeader>
                      <TableBody>
                        {analysis.fmea_scores.map((score, idx) => {
                          const rpnClass = score.rpn > 200
                            ? "bg-red-100 text-red-800 dark:bg-red-900/30 dark:text-red-400 font-bold"
                            : score.rpn >= 100
                            ? "bg-amber-100 text-amber-800 dark:bg-amber-900/30 dark:text-amber-400 font-bold"
                            : "bg-emerald-100 text-emerald-800 dark:bg-emerald-900/30 dark:text-emerald-400 font-bold";
                          return (
                            <TableRow key={idx} className={idx % 2 === 0 ? "" : "bg-muted/20"}>
                              <TableCell className="pl-6 font-medium">{score.component}</TableCell>
                              <TableCell>{score.failure_mode}</TableCell>
                              <TableCell className="text-center">{score.severity}</TableCell>
                              <TableCell className="text-center">{score.occurrence}</TableCell>
                              <TableCell className="text-center">{score.detection}</TableCell>
                              <TableCell className="pr-6 text-center">
                                <div className={`inline-flex items-center justify-center px-2.5 py-1 rounded-md min-w-[3rem] ${rpnClass}`}>
                                  {score.rpn}
                                </div>
                              </TableCell>
                            </TableRow>
                          );
                        })}
                      </TableBody>
                    </Table>
                  ) : (
                    <div className="px-6 py-4 text-muted-foreground text-sm">No FMEA scores available.</div>
                  )}
                  {(analysis as any).risk_assessment && (
                    <div className="p-6 bg-muted/20 border-t">
                      <h4 className="font-semibold text-muted-foreground uppercase tracking-wider text-xs mb-2">Overall Risk Assessment</h4>
                      <p className="text-sm">{(analysis as any).risk_assessment}</p>
                    </div>
                  )}
                </AccordionContent>
              </AccordionItem>

              <div className="w-full h-px bg-border" />

              {/* 5 Whys */}
              <AccordionItem value="whys" className="border-b-0">
                <AccordionTrigger className="px-6 py-4 hover:bg-muted/30 hover:no-underline font-semibold text-base uppercase tracking-wider">
                  5 Whys Analysis
                </AccordionTrigger>
                <AccordionContent className="px-6 pb-6 text-sm border-t pt-4">
                  {(analysis as any).five_whys && (analysis as any).five_whys.length > 0 ? (
                    <div className="space-y-6">
                      {(analysis as any).five_whys.map((item: { root_cause?: string; chain?: string[] } | string, i: number) => {
                        if (typeof item === "string") {
                          return (
                            <div key={i} className="flex gap-4 p-4 bg-muted/30 rounded border items-start">
                              <div className="w-8 h-8 rounded-full bg-primary/10 text-primary flex items-center justify-center font-bold text-sm flex-shrink-0">{i + 1}</div>
                              <p className="pt-1.5">{item}</p>
                            </div>
                          );
                        }
                        return (
                          <div key={i} className="border rounded-lg overflow-hidden">
                            <div className="px-4 py-3 bg-primary/10 border-b">
                              <span className="text-xs font-semibold uppercase tracking-wider text-primary">Root Cause {i + 1}</span>
                              <p className="font-semibold mt-1">{item.root_cause}</p>
                            </div>
                            <div className="divide-y">
                              {(item.chain || []).map((step: string, j: number) => (
                                <div key={j} className="flex gap-4 px-4 py-3 items-start">
                                  <div className="w-7 h-7 rounded-full bg-muted flex items-center justify-center font-bold text-xs text-muted-foreground flex-shrink-0 mt-0.5">
                                    {j + 1}
                                  </div>
                                  <p className="text-sm leading-relaxed">{step}</p>
                                </div>
                              ))}
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  ) : (
                    <p className="text-muted-foreground">No 5 Whys analysis available.</p>
                  )}
                </AccordionContent>
              </AccordionItem>

              <div className="w-full h-px bg-border" />

              {/* Fault Tree — SVG diagram */}
              <AccordionItem value="fta" className="border-b-0">
                <AccordionTrigger className="px-6 py-4 hover:bg-muted/30 hover:no-underline font-semibold text-base uppercase tracking-wider">
                  Fault Tree Analysis (FTA)
                </AccordionTrigger>
                <AccordionContent className="px-6 pb-6 border-t pt-4">
                  {ftaTree ? (
                    <div className="space-y-3">
                      <p className="text-xs text-muted-foreground">
                        Top-down failure path — root event at top, contributing causes below.
                      </p>
                      <FaultTreeDiagram tree={ftaTree} />
                    </div>
                  ) : (
                    <p className="text-muted-foreground text-sm">No FTA data available.</p>
                  )}
                </AccordionContent>
              </AccordionItem>

              <div className="w-full h-px bg-border" />

              {/* Fishbone — SVG diagram */}
              <AccordionItem value="fishbone" className="border-b-0">
                <AccordionTrigger className="px-6 py-4 hover:bg-muted/30 hover:no-underline font-semibold text-base uppercase tracking-wider">
                  Fishbone (Ishikawa) Diagram
                </AccordionTrigger>
                <AccordionContent className="px-6 pb-6 border-t pt-4">
                  {fishboneData ? (
                    <div className="space-y-3">
                      <p className="text-xs text-muted-foreground">
                        6M root cause classification — each branch represents a cause category.
                      </p>
                      <FishboneDiagram
                        fishbone={fishboneData}
                        effectLabel={analysis.issue_description?.slice(0, 40) || "Failure Event"}
                      />
                    </div>
                  ) : (
                    <p className="text-muted-foreground text-sm">No fishbone analysis available.</p>
                  )}
                </AccordionContent>
              </AccordionItem>

              <div className="w-full h-px bg-border" />

              {/* Solutions */}
              <AccordionItem value="solutions" className="border-b-0">
                <AccordionTrigger className="px-6 py-4 hover:bg-muted/30 hover:no-underline font-semibold text-base uppercase tracking-wider">
                  Proposed Solutions
                </AccordionTrigger>
                <AccordionContent className="px-6 pb-6 text-sm border-t pt-4">
                  {analysis.solutions ? (
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                      {analysis.solutions.immediate_fix && (
                        <div className="p-4 border rounded bg-card">
                          <div className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-2">Immediate Fix</div>
                          <p>{analysis.solutions.immediate_fix}</p>
                        </div>
                      )}
                      {analysis.solutions.root_cause_fix && (
                        <div className="p-4 border rounded bg-card">
                          <div className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-2">Root Cause Fix</div>
                          <p>{analysis.solutions.root_cause_fix}</p>
                        </div>
                      )}
                      {analysis.solutions.preventive_action && (
                        <div className="p-4 border rounded bg-card">
                          <div className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-2">Preventive Action</div>
                          <p>{analysis.solutions.preventive_action}</p>
                        </div>
                      )}
                      {analysis.solutions.responsibility && (
                        <div className="p-4 border rounded bg-card">
                          <div className="text-xs font-semibold text-muted-foreground uppercase tracking-wider mb-2">Responsibility</div>
                          <p>{analysis.solutions.responsibility}</p>
                        </div>
                      )}
                    </div>
                  ) : (
                    <p className="text-muted-foreground">No solutions proposed.</p>
                  )}
                </AccordionContent>
              </AccordionItem>

            </Accordion>
          </div>
        )}

      </div>
    </Layout>
  );
}
