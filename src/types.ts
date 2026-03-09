export interface ProductionRecord {
  id: string;
  createdAt: number;
  date: string;
  line: string;
  itemName: string;
  bulkCode: string;
  lotNumber: string;
  inputBulkQty: number;
  remainingBulkQty: number;
  settingLossQty: number;
  targetQty: number;
  actualQty: number;
  remarks: string;
}

export interface ReferenceData {
  itemName: string;
  line: string;
  bulkCode: string;
  targetQty: number;
  actualQty: number;
}
