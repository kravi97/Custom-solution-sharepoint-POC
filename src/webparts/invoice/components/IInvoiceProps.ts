import { InvoiceService } from '../services/InvoiceService';

export interface IInvoiceProps {
  userDisplayName: string;
  siteTitle: string;
  invoiceService: InvoiceService;
}
