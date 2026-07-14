import { SubmissionService } from '../services/SubmissionService';

export interface IIntakeFormProps {
  submissionService: SubmissionService;
  maxFileSizeMB: number;
  submissionDeadlineIso: string; // '' if not set
  currentUser: { name: string; email: string };
}
