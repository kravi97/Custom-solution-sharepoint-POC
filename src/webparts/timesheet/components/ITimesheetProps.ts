import { TimesheetService } from '../services/TimesheetService';

export interface ITimesheetProps {
  userDisplayName: string;
  siteTitle: string;
  timesheetService: TimesheetService;
}
