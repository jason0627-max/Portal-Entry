export interface Parameter {
  id: string;
  name: string;
  unit: string;
  min: number;
  max: number;
  target: string | number;
}

export interface ParameterEntry {
  id: string;
  result: string;
  remark: string;
  isMissing: boolean;
  isValid: boolean;
  validationError?: string;
}

export interface HourlyRecord {
  id: string; // combination of date + hour, e.g., "2026-06-24_14"
  date: string; // YYYY-MM-DD
  hour: string; // "01:00" to "24:00"
  parameters: { [parameterId: string]: { result: string; remark: string } };
  timestamp: number;
}

export interface AIParsedParameter {
  id: string;
  originalKey: string | null;
  value: string | null;
  remark: string | null;
  matchConfidence: "high" | "medium" | "low" | "none";
}

export interface AIParsedHourlyReport {
  hour: string;
  parameters: AIParsedParameter[];
}

export interface AIParsedResponse {
  parameters?: AIParsedParameter[];
  reports?: AIParsedHourlyReport[];
}

export interface LearnedMapping {
  portalId: string;
  userHeader: string;
}
