import { useListCases } from "@workspace/api-client-react";
import { Link } from "wouter";
import { format } from "date-fns";
import { Layout } from "@/components/layout";
import { DecisionBadge, ConfidenceMeter } from "@/components/shared";
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import { Card, CardContent, CardHeader, CardTitle, CardDescription } from "@/components/ui/card";
import { Skeleton } from "@/components/ui/skeleton";
import { Empty, EmptyHeader, EmptyTitle, EmptyDescription, EmptyContent, EmptyMedia } from "@/components/ui/empty";
import { FileText, ArrowRight } from "lucide-react";
import { Button } from "@/components/ui/button";

export default function Dashboard() {
  const { data: cases, isLoading, error } = useListCases();

  return (
    <Layout>
      <div className="flex flex-col gap-6">
        <div>
          <h1 className="text-3xl font-bold tracking-tight">Case Dashboard</h1>
          <p className="text-muted-foreground mt-2 text-sm">Overview of recent dealer escalation reports and AI pre-analysis results.</p>
        </div>

        <Card>
          <CardHeader className="py-4 border-b">
            <CardTitle className="text-base font-semibold uppercase tracking-wider">Analysis Queue</CardTitle>
          </CardHeader>
          <CardContent className="p-0">
            {isLoading ? (
              <div className="p-6 flex flex-col gap-4">
                {[1, 2, 3, 4].map((i) => (
                  <Skeleton key={i} className="h-12 w-full" />
                ))}
              </div>
            ) : error ? (
              <div className="p-8 text-center text-destructive">Failed to load cases.</div>
            ) : !cases || cases.length === 0 ? (
              <div className="p-12">
                <Empty>
                  <EmptyMedia variant="icon">
                    <FileText />
                  </EmptyMedia>
                  <EmptyHeader>
                    <EmptyTitle>No Cases Found</EmptyTitle>
                    <EmptyDescription>There are currently no dealer escalation reports in the system.</EmptyDescription>
                  </EmptyHeader>
                  <EmptyContent>
                    <Link href="/upload">
                      <Button variant="default" data-testid="btn-upload-new">Upload Case</Button>
                    </Link>
                  </EmptyContent>
                </Empty>
              </div>
            ) : (
              <Table>
                <TableHeader className="bg-muted/50">
                  <TableRow>
                    <TableHead className="font-semibold text-xs tracking-wider uppercase text-muted-foreground">Case ID</TableHead>
                    <TableHead className="font-semibold text-xs tracking-wider uppercase text-muted-foreground">Date</TableHead>
                    <TableHead className="font-semibold text-xs tracking-wider uppercase text-muted-foreground">Dealer</TableHead>
                    <TableHead className="font-semibold text-xs tracking-wider uppercase text-muted-foreground">VIN</TableHead>
                    <TableHead className="font-semibold text-xs tracking-wider uppercase text-muted-foreground">Decision</TableHead>
                    <TableHead className="font-semibold text-xs tracking-wider uppercase text-muted-foreground">Confidence</TableHead>
                    <TableHead className="text-right"></TableHead>
                  </TableRow>
                </TableHeader>
                <TableBody>
                  {cases.map((c) => (
                    <TableRow key={c.case_id} className="hover:bg-muted/30 cursor-pointer group transition-colors">
                      <TableCell className="font-mono text-sm font-medium">{c.case_id}</TableCell>
                      <TableCell className="text-sm">
                        {c.report_date ? format(new Date(c.report_date), 'MMM d, yyyy') : '—'}
                      </TableCell>
                      <TableCell className="text-sm">{c.dealer_name || '—'}</TableCell>
                      <TableCell className="font-mono text-xs">{c.vin || '—'}</TableCell>
                      <TableCell>
                        <DecisionBadge decision={c.warranty_decision} />
                      </TableCell>
                      <TableCell>
                        <ConfidenceMeter confidence={c.confidence_level} />
                      </TableCell>
                      <TableCell className="text-right">
                        <Link href={`/case/\${c.case_id}`}>
                          <Button variant="ghost" size="icon" className="opacity-0 group-hover:opacity-100 transition-opacity" data-testid={`btn-view-case-\${c.case_id}`}>
                            <ArrowRight className="w-4 h-4" />
                          </Button>
                        </Link>
                      </TableCell>
                    </TableRow>
                  ))}
                </TableBody>
              </Table>
            )}
          </CardContent>
        </Card>
      </div>
    </Layout>
  );
}