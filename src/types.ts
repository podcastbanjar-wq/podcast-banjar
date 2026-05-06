export enum PackageType {
  PK_150 = "150",
  PK_300 = "300"
}

export enum ReportCategory {
  DAMAGE = "Laporan Kerusakan",
  COMPLAINT = "Laporan Komplain",
  SLOW = "Lemot"
}

export enum PaymentStatus {
  UNPAID = "Belum Lunas",
  WAITING = "Menunggu Verifikasi",
  PAID = "Lunas"
}

export interface User {
  id: string;
  name: string;
  address: string;
  phone?: string;
  pppoeSecret?: string;
  installDate: string;
  packageType: PackageType | string;
  dueDate: string;
  unitCode: string;
  balance: number;
  paymentPromise?: string;
  paymentCash?: string;
  paymentTf?: string;
  price?: number;
}

export interface Report {
  id: string;
  userId: string;
  userName: string;
  category: ReportCategory;
  description: string;
  createdAt: string;
  status: "pending" | "resolved";
}

export interface Payment {
  id: string;
  userId: string;
  amount: number;
  unitCode: string;
  danaNumber: string;
  status: PaymentStatus;
  createdAt: string;
}
