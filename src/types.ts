export type DataSource = 'sharepoint' | 'local' | 'supabase' | 'api';

export interface UserProfile {
  name: string;
  email: string;
}

export interface FileMetadata {
  name: string;
  size?: number;
  lastModifiedDateTime?: string;
  webUrl?: string;
}

export interface RemisionProduct {
  codigo: string;
  descripcion: string;
  cantidad: number;
  pedido?: string;
}

export interface Remision {
  id: string;
  stableKey: string;
  cutoff: string;
  cutoffTime?: string;
  cutoffDateTime?: string;
  employee: string;
  nit: string;
  company: string;
  merchandise: number;
  tax: number;
  total: number;
  issuedAt: string;
  age: number;
  document: string;
  order: string;
  quantity: number;
  ageRange: string;
  amountStatus: AmountStatus;
  daysStatus: DaysStatus;
  alert: AlertLevel;
  director: string;
  group: number | null;
  matchedGroup: boolean;
  products?: RemisionProduct[];
}

export type AmountStatus =
  | 'Alto valor (> $5M)'
  | 'Cuantía media ($1M - $5M)'
  | 'Menor cuantía (< $1M)';

export type DaysStatus =
  | 'Crítico (>60 días)'
  | 'Crítico (31-60 días)'
  | 'Gestión comercial (16-30 días)'
  | 'Al día (0-15 días)';

export type AlertLevel =
  | 'Crítico · Alto valor'
  | 'Crítico'
  | 'Gestión comercial · Alto valor'
  | 'Gestión comercial'
  | 'Al día · Alto valor'
  | 'Al día';

export interface GroupEntry {
  group: number;
  director: string;
  member: string;
}

export interface ParsedWorkbook {
  records: Remision[];
  groups: GroupEntry[];
  sheetNames: string[];
  cutoffs: string[];
  unmatchedEmployees: string[];
  activeSheetName?: string;
  cutoffDateTime?: string;
  cutoffTimeDisplay?: string;
}

export interface DailyPoint {
  cutoff: string;
  pending: number;
  remissions: number;
  clients: number;
  newValue: number;
  newCount: number;
  previousBalance: number;
  withdrawn: number;
  withdrawnCount: number;
  netManagement: number;
  grossReduction: number;
  overdueValue: number;
  overdueCount: number;
  pendingDelta?: number;
  pendingDeltaPct?: number;
  remissionsDelta?: number;
  remissionsDeltaPct?: number;
  /** Remisiones salidas ese día que pertenecían a la base inicial (03/09) */
  withdrawnInitialCount?: number;
  withdrawnInitialValue?: number;
  /** Remisiones salidas ese día que fueron nuevas (ingresaron desde 04/09 en adelante) */
  withdrawnNewCount?: number;
  withdrawnNewValue?: number;
}

export interface InitialCohortPoint {
  cutoff: string;
  initialPending: number;
  initialCount: number;
  stillOpenPending: number;
  stillOpenCount: number;
  withdrawnPending: number;
  withdrawnCount: number;
  recoveryPct: number;
  stillOpenPct: number;
  dailyWithdrawnPending?: number;
  dailyWithdrawnCount?: number;
  dailyDeltaPct?: number;
}

export interface Summary {
  pending: number;
  remissions: number;
  merchandise: number;
  tax: number;
  averageAge: number;
  overdueValue: number;
  overdueCount: number;
  zeroQuantity: number;
  clients: number;
  overduePercentage?: number;
  maxAge?: number;
}

export interface AgeBreakdownItem {
  name: string;
  value: number;
  count: number;
  overdue: number;
  percent: number;
  tone: 'blue' | 'orange' | 'red';
  badge?: string;
}

export interface WithdrawnRemisionDetail {
  document: string;
  order: string;
  employee: string;
  director: string;
  group: number | null;
  nit: string;
  company: string;
  merchandise: number;
  tax: number;
  total: number;
  issuedAt: string;
  initialCutoff: string;
  exitCutoff: string;
  daysToClose: number;
  daysInDesmonte: number;
  initialAge: number;
  amountStatus: AmountStatus;
  daysStatus: DaysStatus;
  alert: AlertLevel;
}

