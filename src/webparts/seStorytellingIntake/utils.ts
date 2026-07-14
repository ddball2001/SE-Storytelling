import {
  BUSINESS_UNIT_CODES,
  BusinessUnit,
  FIELD_LIMITS,
  ISubmission,
  PRESENTATION_QUESTIONS
} from './models/ISubmission';

// Turns "Dana Alvarez" -> "Alvarez-Dana" for the file-naming convention.
function lastFirst(fullName: string): string {
  const parts = fullName.trim().split(/\s+/);
  if (parts.length < 2) {
    return sanitize(fullName.trim());
  }
  const last = parts[parts.length - 1];
  const first = parts.slice(0, -1).join('');
  return sanitize(`${last}-${first}`);
}

function sanitize(value: string): string {
  return value.replace(/[^a-zA-Z0-9-]/g, '');
}

// Auto-builds BU_Region_LastFirst_v1.<ext> so SEs never have to type a file name.
export function buildVideoFileName(
  submission: Pick<ISubmission, 'businessUnit' | 'org' | 'seName'>,
  originalFileName: string,
  version = 1
): string {
  const ext = originalFileName.slice(originalFileName.lastIndexOf('.')) || '.mp4';
  const bu = submission.businessUnit ? BUSINESS_UNIT_CODES[submission.businessUnit as BusinessUnit] : 'BU';
  const region = sanitize(submission.org || 'Region');
  const name = lastFirst(submission.seName || 'SE');
  return `${bu}_${region}_${name}_v${version}${ext}`;
}

export interface IValidationResult {
  valid: boolean;
  errors: Record<string, string>;
}

const ACCEPTED_VIDEO_EXTENSIONS = ['.mp4', '.mov', '.wmv', '.avi', '.m4v'];

export function validateVideoFile(file: File | undefined, maxFileSizeMB: number): string | undefined {
  if (!file) {
    return 'Attach your recorded pitch to submit.';
  }
  const ext = file.name.slice(file.name.lastIndexOf('.')).toLowerCase();
  if (ACCEPTED_VIDEO_EXTENSIONS.indexOf(ext) === -1) {
    return `${ext || 'This file type'} isn't a supported video format. Use MP4, MOV, WMV, AVI, or M4V.`;
  }
  const maxBytes = maxFileSizeMB * 1024 * 1024;
  if (file.size > maxBytes) {
    const gb = (maxFileSizeMB / 1024).toFixed(1);
    return `That file is ${(file.size / 1024 / 1024 / 1024).toFixed(2)} GB — the limit is ${gb} GB. Export at 1080p H.264 rather than 4K/ProRes to bring it under the limit.`;
  }
  return undefined;
}

export function validateSubmission(submission: ISubmission): IValidationResult {
  const errors: Record<string, string> = {};

  if (submission.seName.trim().length < FIELD_LIMITS.seName.min) {
    errors.seName = 'Your name is required.';
  }
  if (submission.org.trim().length < FIELD_LIMITS.org.min) {
    errors.org = 'Org / region is required.';
  }
  if (submission.manager.trim().length < FIELD_LIMITS.manager.min) {
    errors.manager = 'Manager name is required.';
  }
  if (!submission.businessUnit) {
    errors.businessUnit = 'Choose the business unit this story is for.';
  }
  if (submission.storyDescription.trim().length < FIELD_LIMITS.storyDescription.min) {
    errors.storyDescription = `Give a bit more detail (at least ${FIELD_LIMITS.storyDescription.min} characters).`;
  }

  PRESENTATION_QUESTIONS.forEach((q) => {
    const value = (submission[q.key] || '').trim();
    if (value.length < q.minLength) {
      errors[q.key] = `Needs at least ${q.minLength} characters — judges need enough to evaluate this element.`;
    }
  });

  if (!submission.durationConfirmed) {
    errors.durationConfirmed = 'Confirm your video is 15–30 minutes.';
  }
  if (!submission.namingConfirmed) {
    errors.namingConfirmed = 'Confirm the file is uploaded with the correct naming convention.';
  }

  return { valid: Object.keys(errors).length === 0, errors };
}
