export interface Lead {
  id: string; // Internal ID for tracking
  originalData: Record<string, any>;
  isQualified: boolean;
  status: string;
  remarks: string;
  disposition: string;
  droppedReason: string;
  leadType: string;
  leadSource: string;
  leadSubSource: string;
  aiResult?: string;
}

export interface AnalysisSummary {
  reason: string;
  count: number;
}
