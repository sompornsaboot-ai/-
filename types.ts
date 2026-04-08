
export interface PaymentStage {
  id: number | string;
  description: string;
  percentage: number;
  amount: number;
  isCompleted?: boolean;
  date?: string;
  imageUrl?: string;
}

export interface ExtraExpense {
  id: number | string;
  description: string;
  amount: number;
  date: string;
  imageUrl?: string;
}

export interface ProjectSummary {
  projectName: string;
  ghbLoanTotal: number;
  t15ContractTotal: number;
  difference: number;
  // Progress can still be manual or calculated, keeping manual for flexibility
  ghbProgress: number; 
  t15Progress: number;
}
