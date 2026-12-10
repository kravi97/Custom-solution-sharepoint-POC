import { InvoiceService } from '../services/InvoiceService';

export interface IInvoiceProps {
  userDisplayName: string;
  invoiceService: InvoiceService;
}
