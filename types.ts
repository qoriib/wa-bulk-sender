
export enum MessageStatus {
  IDLE = 'IDLE',
  SENDING = 'SENDING',
  SENT = 'SENT',
  FAILED = 'FAILED'
}

export interface WhatsAppData {
  id: string; // Internal unique ID for React list rendering
  excelId: string; // ID from spreadsheet
  namaKos: string; // Name from spreadsheet
  phone: string; // Phone from spreadsheet
  link: string;
  status: MessageStatus;
  timestamp?: string;
}

export interface ExcelRow {
  "id"?: string | number;
  "nama_kos"?: string;
  "nomor_telepon"?: string | number;
}
