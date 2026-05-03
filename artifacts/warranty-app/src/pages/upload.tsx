import { useState, useRef } from "react";
import { Layout } from "@/components/layout";
import { Button } from "@/components/ui/button";
import { Card, CardContent, CardHeader, CardTitle, CardDescription } from "@/components/ui/card";
import { UploadCloud, File, X, Loader2, CheckCircle2, ShieldAlert } from "lucide-react";
import { useToast } from "@/hooks/use-toast";
import { useAnalyzeCase, getListCasesQueryKey, getGetCaseQueryKey } from "@workspace/api-client-react";
import { useQueryClient } from "@tanstack/react-query";
import { DecisionBadge, ConfidenceMeter } from "@/components/shared";
import { Progress } from "@/components/ui/progress";
import { Link } from "wouter";

export default function Upload() {
  const [file, setFile] = useState<File | null>(null);
  const [isUploading, setIsUploading] = useState(false);
  const [uploadProgress, setUploadProgress] = useState(0);
  const [uploadResult, setUploadResult] = useState<{ case_id: string; message: string } | null>(null);
  
  const { toast } = useToast();
  const fileInputRef = useRef<HTMLInputElement>(null);
  const queryClient = useQueryClient();
  const analyzeCase = useAnalyzeCase();

  const [analysisResult, setAnalysisResult] = useState<any>(null);

  const handleFileSelect = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      setFile(e.target.files[0]);
      setUploadResult(null);
      setAnalysisResult(null);
    }
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      setFile(e.dataTransfer.files[0]);
      setUploadResult(null);
      setAnalysisResult(null);
    }
  };

  const handleUpload = async () => {
    if (!file) return;

    setIsUploading(true);
    setUploadProgress(10);
    
    const formData = new FormData();
    formData.append("file", file);

    try {
      setUploadProgress(40);
      const response = await fetch('/api/upload', {
        method: 'POST',
        body: formData,
      });

      if (!response.ok) {
        throw new Error('Upload failed');
      }

      setUploadProgress(80);
      const data = await response.json();
      setUploadResult(data);
      setUploadProgress(100);
      toast({
        title: "Upload Successful",
        description: `Case ID \${data.case_id} generated.`,
      });
    } catch (err) {
      toast({
        title: "Upload Failed",
        description: "There was an error uploading the dealer report.",
        variant: "destructive"
      });
    } finally {
      setIsUploading(false);
    }
  };

  const handleRunAnalysis = () => {
    if (!uploadResult?.case_id) return;
    
    analyzeCase.mutate(
      { caseId: uploadResult.case_id },
      {
        onSuccess: (data) => {
          setAnalysisResult(data);
          queryClient.invalidateQueries({ queryKey: getListCasesQueryKey() });
          queryClient.invalidateQueries({ queryKey: getGetCaseQueryKey(uploadResult.case_id) });
          toast({
            title: "Analysis Complete",
            description: "The AI has finished pre-analyzing the case.",
          });
        },
        onError: () => {
          toast({
            title: "Analysis Failed",
            description: "Failed to run AI analysis on this case.",
            variant: "destructive"
          });
        }
      }
    );
  };

  const handleDownload = () => {
    if (uploadResult?.case_id) {
      window.open(`/api/download/\${uploadResult.case_id}`, '_blank');
    }
  };

  return (
    <Layout>
      <div className="flex flex-col gap-6 max-w-3xl mx-auto">
        <div>
          <h1 className="text-3xl font-bold tracking-tight">Upload Dealer Report</h1>
          <p className="text-muted-foreground mt-2 text-sm">Upload PowerPoint presentation (.ppt/.pptx) for automated warranty analysis.</p>
        </div>

        <Card>
          <CardContent className="pt-6">
            {!uploadResult ? (
              <div 
                className={`border-2 border-dashed rounded-lg p-12 text-center transition-colors \${file ? 'border-primary bg-primary/5' : 'border-border hover:border-primary/50'}`}
                onDragOver={handleDragOver}
                onDrop={handleDrop}
              >
                <input 
                  type="file" 
                  ref={fileInputRef} 
                  className="hidden" 
                  accept=".ppt,.pptx"
                  onChange={handleFileSelect}
                  data-testid="input-file-upload"
                />
                
                {file ? (
                  <div className="flex flex-col items-center gap-4">
                    <File className="w-12 h-12 text-primary" />
                    <div className="flex items-center gap-2 text-sm font-medium">
                      <span>{file.name}</span>
                      <button 
                        onClick={(e) => { e.stopPropagation(); setFile(null); }}
                        className="text-muted-foreground hover:text-destructive transition-colors"
                        data-testid="btn-remove-file"
                      >
                        <X className="w-4 h-4" />
                      </button>
                    </div>
                    {isUploading ? (
                      <div className="w-full max-w-xs mt-4">
                        <div className="flex justify-between text-xs mb-1">
                          <span>Uploading...</span>
                          <span>{uploadProgress}%</span>
                        </div>
                        <Progress value={uploadProgress} className="h-2" />
                      </div>
                    ) : (
                      <Button 
                        onClick={handleUpload} 
                        className="mt-4 w-full max-w-xs"
                        data-testid="btn-upload"
                      >
                        <UploadCloud className="w-4 h-4 mr-2" />
                        Upload File
                      </Button>
                    )}
                  </div>
                ) : (
                  <div className="flex flex-col items-center gap-4 cursor-pointer" onClick={() => fileInputRef.current?.click()}>
                    <div className="w-16 h-16 rounded-full bg-muted flex items-center justify-center">
                      <UploadCloud className="w-8 h-8 text-muted-foreground" />
                    </div>
                    <div>
                      <p className="font-semibold text-base">Drag and drop file here</p>
                      <p className="text-sm text-muted-foreground mt-1">or click to browse (.ppt, .pptx)</p>
                    </div>
                  </div>
                )}
              </div>
            ) : (
              <div className="flex flex-col gap-6">
                <div className="flex items-start justify-between border-b pb-6">
                  <div className="flex gap-4">
                    <div className="w-12 h-12 rounded-full bg-emerald-500/10 flex items-center justify-center flex-shrink-0">
                      <CheckCircle2 className="w-6 h-6 text-emerald-600" />
                    </div>
                    <div>
                      <h3 className="font-semibold text-lg">Upload Successful</h3>
                      <p className="text-muted-foreground text-sm mt-1">
                        File processed. Case ID generated: <span className="font-mono font-bold text-foreground bg-muted px-2 py-0.5 rounded">{uploadResult.case_id}</span>
                      </p>
                    </div>
                  </div>
                </div>

                {!analysisResult ? (
                  <div className="flex flex-col items-center py-8 text-center bg-muted/30 rounded-lg border border-border/50">
                    <Cpu className="w-10 h-10 text-muted-foreground mb-4" />
                    <h4 className="font-semibold mb-2">Ready for Pre-Analysis</h4>
                    <p className="text-sm text-muted-foreground mb-6 max-w-md">
                      Run the AI engine to extract failure modes, suspected components, and calculate the FMEA risk assessment.
                    </p>
                    <Button 
                      onClick={handleRunAnalysis} 
                      disabled={analyzeCase.isPending}
                      className="min-w-[200px]"
                      data-testid="btn-run-analysis"
                    >
                      {analyzeCase.isPending ? (
                        <>
                          <Loader2 className="w-4 h-4 mr-2 animate-spin" />
                          Analyzing...
                        </>
                      ) : (
                        "Run Analysis"
                      )}
                    </Button>
                  </div>
                ) : (
                  <div className="bg-card border rounded-lg overflow-hidden shadow-sm animate-in fade-in slide-in-from-bottom-4">
                    <div className="bg-muted px-6 py-4 border-b flex justify-between items-center">
                      <h4 className="font-semibold uppercase tracking-wider text-sm">Analysis Results</h4>
                      <Link href={`/case/\${uploadResult.case_id}`}>
                        <Button variant="outline" size="sm" data-testid="btn-view-details">
                          View Full Case Details
                        </Button>
                      </Link>
                    </div>
                    
                    {analysisResult.insufficient_data ? (
                      <div className="p-6 bg-destructive/5 border-b border-destructive/10">
                        <div className="flex gap-3 text-destructive mb-3">
                          <ShieldAlert className="w-5 h-5 flex-shrink-0" />
                          <div className="font-semibold">Insufficient data for complete analysis</div>
                        </div>
                        {analysisResult.missing_fields && analysisResult.missing_fields.length > 0 && (
                          <div className="ml-8 text-sm">
                            <p className="mb-2 text-muted-foreground">The following required fields were missing from the dealer report:</p>
                            <ul className="list-disc pl-4 space-y-1">
                              {analysisResult.missing_fields.map((field: string, idx: number) => (
                                <li key={idx} className="font-mono text-xs">{field}</li>
                              ))}
                            </ul>
                          </div>
                        )}
                      </div>
                    ) : null}

                    <div className="p-6 grid grid-cols-2 gap-6">
                      <div>
                        <div className="text-sm text-muted-foreground mb-2 uppercase tracking-wider font-medium">Warranty Decision</div>
                        <DecisionBadge decision={analysisResult.warranty_decision} />
                      </div>
                      <div>
                        <div className="text-sm text-muted-foreground mb-2 uppercase tracking-wider font-medium">AI Confidence</div>
                        <ConfidenceMeter confidence={analysisResult.confidence_level} />
                      </div>
                    </div>
                    
                    <div className="px-6 py-4 border-t bg-muted/20 flex gap-3">
                       <Button onClick={handleDownload} variant="secondary" data-testid="btn-download-ppt">
                         <File className="w-4 h-4 mr-2" />
                         Download PPT
                       </Button>
                    </div>
                  </div>
                )}
              </div>
            )}
          </CardContent>
        </Card>
      </div>
    </Layout>
  );
}

function Cpu({ className }: { className?: string }) {
  return (
    <svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className}>
      <rect width="16" height="16" x="4" y="4" rx="2" />
      <rect width="6" height="6" x="9" y="9" rx="1" />
      <path d="M15 2v2" />
      <path d="M15 20v2" />
      <path d="M2 15h2" />
      <path d="M2 9h2" />
      <path d="M20 15h2" />
      <path d="M20 9h2" />
      <path d="M9 2v2" />
      <path d="M9 20v2" />
    </svg>
  );
}