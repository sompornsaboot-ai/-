
import { PaymentStage, ProjectSummary } from './types';

export const GHB_SCHEDULE: PaymentStage[] = [
  { id: 'S1', description: 'จ่ายวันทำสัญญา', percentage: 0.0, amount: 250000.00, isCompleted: true },
  { id: 1, description: '1. ฐานราก (10%), คานคอดิน (5%)', percentage: 15.0, amount: 434250.00, isCompleted: true },
  { id: 2, description: '2. โครงสร้าง', percentage: 10.0, amount: 289500.00, isCompleted: true },
  { id: 3, description: '3. โครงหลังคา', percentage: 5.0, amount: 144750.00, isCompleted: true },
  { id: 4, description: '4. มุงหลังคา', percentage: 5.0, amount: 144750.00, isCompleted: true },
  { id: 5, description: '5. ก่อผนังใต้วงกบ (5%) ติดตั้ง วงกบ ประตู-หน้าต่าง (5%)', percentage: 10.0, amount: 289500.00, isCompleted: false },
  { id: 6, description: '6. ก่อผนังส่วนที่เหลือ (5%), ฉาบผนัง (10%)', percentage: 15.0, amount: 434250.00, isCompleted: false },
  { id: 7, description: '7. ทำพื้น 10%', percentage: 10.0, amount: 289500.00, isCompleted: false },
  { id: 8, description: '8. ติดบานประตูหน้าต่าง (5%), ตีฝ้าเพดาน (5%)', percentage: 10.0, amount: 289500.00, isCompleted: false },
  { id: 9, description: '9. ประปา (4%), ไฟฟ้า (4%), สุขภัณฑ์ (2%)', percentage: 10.0, amount: 289500.00, isCompleted: false },
  { id: 10, description: '10. เก็บงาน (3%), ทาสี (7%)', percentage: 10.0, amount: 289500.00, isCompleted: false },
];

export const T15_SCHEDULE: PaymentStage[] = [
  { id: 1, description: 'งวดที่ 1: จ่ายวันทำสัญญา', percentage: 15.0, amount: 328500.00, isCompleted: true },
  { id: 2, description: 'งวดที่ 2: เทคอนกรีตฐานราก, คานชั้น 1, พื้นชั้น 1, เสาชั้น 1', percentage: 13.0, amount: 284700.00, isCompleted: false },
  { id: 3, description: 'งวดที่ 3: เทคอนกรีต คานชั้น 2, พื้นชั้น 2, เสาชั้น 2', percentage: 12.0, amount: 262800.00, isCompleted: false },
  { id: 4, description: 'งวดที่ 4: ติดตั้งโครงหลังคา, เชิงชาย, มุงหลังคา', percentage: 8.0, amount: 175200.00, isCompleted: false },
  { id: 5, description: 'งวดที่ 5: ก่อผนัง และติดตั้งวงกบประตู', percentage: 11.0, amount: 240900.00, isCompleted: false },
  { id: 6, description: 'งวดที่ 6: ฉาบผนัง และเดินท่อร้อยสายไฟ', percentage: 12.0, amount: 262800.00, isCompleted: false },
  { id: 7, description: 'งวดที่ 7: ตีฝ้าเพดาน, ปูกระเบื้อง', percentage: 11.0, amount: 240900.00, isCompleted: false },
  { id: 8, description: 'งวดที่ 8: ติดตั้งบานประตู-หน้าต่าง และสุขภัณฑ์', percentage: 12.0, amount: 262800.00, isCompleted: false },
  { id: 9, description: 'งวดที่ 9: ทาสี, ดวงโคม, สวิตช์-ปลั๊ก, บัวพื้น/ผนัง และส่งมอบงาน', percentage: 6.0, amount: 131400.00, isCompleted: false },
];

export const PROJECT_DATA: ProjectSummary = {
  projectName: 'โครงการก่อสร้างบ้านครอบครัวสาบุตร',
  ghbLoanTotal: 3145000.00,
  t15ContractTotal: 2190000.00,
  difference: 955000.00,
  ghbProgress: 0.45,
  t15Progress: 0.15,
};
