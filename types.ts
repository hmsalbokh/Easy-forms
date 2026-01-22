
export type ColumnType = 'text' | 'number' | 'date';

export interface Column {
  id: string;
  name: string;
  type: ColumnType;
}

export interface Row {
  id: string;
  [key: string]: any;
}

export interface ActionLog {
  timestamp: Date;
  action: string;
  status: 'success' | 'error' | 'info';
}
