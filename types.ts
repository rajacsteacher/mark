export interface SheetData {
  [key: string]: string | number | undefined;
}

export interface DataSchema {
  nameKey: string;
  classKey: string;
  subjectKeys: string[];
}

export interface StudentProfile {
  name: string;
  className: string;
  marks: { subject: string; score: number }[];
  raw: SheetData;
}

export interface AnalysisResult {
  feedback: string;
  strength: string;
  improvement: string;
}
