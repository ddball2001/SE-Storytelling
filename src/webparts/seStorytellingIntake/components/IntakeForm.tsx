import * as React from 'react';
import {
  Checkbox,
  DefaultButton,
  Dropdown,
  IDropdownOption,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  ProgressIndicator,
  Separator,
  Stack,
  Text,
  TextField
} from '@fluentui/react';

import styles from './IntakeForm.module.scss';
import { IIntakeFormProps } from './IIntakeFormProps';
import {
  BUSINESS_UNITS,
  FIELD_LIMITS,
  IUploadProgress,
  ISubmission,
  PRESENTATION_QUESTIONS,
  SubmitPhase,
  createEmptySubmission
} from '../models/ISubmission';
import { buildVideoFileName, validateSubmission, validateVideoFile } from '../utils';

const BU_OPTIONS: IDropdownOption[] = BUSINESS_UNITS.map((bu) => ({ key: bu, text: bu }));

function formatBytes(bytes: number): string {
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function formatDeadline(iso: string): string {
  if (!iso) return '';
  const d = new Date(`${iso}T23:59:59`);
  return d.toLocaleDateString(undefined, { month: 'long', day: 'numeric', year: 'numeric' });
}

const CharCount: React.FC<{ length: number; min: number; max: number }> = ({ length, min, max }) => (
  <Text
    variant="small"
    block
    className={`${styles.charCount} ${length > 0 && length < min ? styles.charCountLow : ''}`}
  >
    {length} / {max}{length < min ? ` (min ${min})` : ''}
  </Text>
);

export const IntakeForm: React.FC<IIntakeFormProps> = (props) => {
  const { submissionService, maxFileSizeMB, submissionDeadlineIso, currentUser } = props;

  const [submission, setSubmission] = React.useState<ISubmission>(() =>
    createEmptySubmission(currentUser.name, currentUser.email)
  );
  const [videoFile, setVideoFile] = React.useState<File | undefined>(undefined);
  const [errors, setErrors] = React.useState<Record<string, string>>({});
  const [phase, setPhase] = React.useState<SubmitPhase>('idle');
  const [uploadProgress, setUploadProgress] = React.useState<IUploadProgress>({
    bytesUploaded: 0,
    totalBytes: 0,
    percent: 0
  });
  const [submitError, setSubmitError] = React.useState<string | undefined>(undefined);
  const [submittedFileName, setSubmittedFileName] = React.useState<string>('');
  const fileInputRef = React.useRef<HTMLInputElement>(null);

  const deadlinePassed =
    !!submissionDeadlineIso && new Date() > new Date(`${submissionDeadlineIso}T23:59:59`);

  function updateField<K extends keyof ISubmission>(key: K, value: ISubmission[K]): void {
    setSubmission((prev) => ({ ...prev, [key]: value }));
    if (errors[key as string]) {
      setErrors((prev) => {
        const next = { ...prev };
        delete next[key as string];
        return next;
      });
    }
  }

  function onFileChosen(e: React.ChangeEvent<HTMLInputElement>): void {
    const file = e.target.files?.[0] ?? undefined;
    setVideoFile(file);
    if (errors.video) {
      setErrors((prev) => {
        const next = { ...prev };
        delete next.video;
        return next;
      });
    }
  }

  const previewFileName = videoFile ? buildVideoFileName(submission, videoFile.name) : '';

  async function handleSubmit(): Promise<void> {
    const { errors: fieldErrors } = validateSubmission(submission);
    const fileError = validateVideoFile(videoFile, maxFileSizeMB);
    const allErrors = { ...fieldErrors };
    if (fileError) allErrors.video = fileError;

    setErrors(allErrors);
    if (Object.keys(allErrors).length > 0) {
      return;
    }

    setPhase('uploading');
    setSubmitError(undefined);
    setUploadProgress({ bytesUploaded: 0, totalBytes: videoFile!.size, percent: 0 });

    try {
      const desiredName = buildVideoFileName(submission, videoFile!.name);
      const uniqueName = await submissionService.ensureUniqueFileName(desiredName);
      const uploadResult = await submissionService.uploadVideo(videoFile!, uniqueName, setUploadProgress);

      setPhase('saving');
      await submissionService.createSubmissionItem(submission, uploadResult);

      setSubmittedFileName(uniqueName);
      setPhase('done');
    } catch (err) {
      setPhase('error');
      setSubmitError(err instanceof Error ? err.message : String(err));
    }
  }

  if (phase === 'done') {
    return (
      <Stack className={styles.successPanel} tokens={{ childrenGap: 10 }}>
        <Text variant="xLarge">You&rsquo;re submitted.</Text>
        <Text>
          Thanks, {submission.seName.split(' ')[0]} — your {submission.businessUnit} story is in as{' '}
          <span className={styles.fileNamePreview}>{submittedFileName}</span>.
        </Text>
        <Text>
          Judging runs September 1&ndash;29, 2026. Winners are announced September 30. You&rsquo;ll hear from
          the program team either way.
        </Text>
        <DefaultButton
          text="Submit another story"
          onClick={() => {
            setSubmission(createEmptySubmission(currentUser.name, currentUser.email));
            setVideoFile(undefined);
            setErrors({});
            setPhase('idle');
          }}
        />
      </Stack>
    );
  }

  if (deadlinePassed) {
    return (
      <MessageBar messageBarType={MessageBarType.warning}>
        Submissions closed on {formatDeadline(submissionDeadlineIso)}. Reach out to your program lead if
        you believe this is an error.
      </MessageBar>
    );
  }

  const busy = phase === 'uploading' || phase === 'saving';

  return (
    <Stack className={styles.intakeForm} tokens={{ childrenGap: 4 }}>
      <Text variant="xLarge">SE Storytelling Bounty &mdash; Submission Intake</Text>
      {submissionDeadlineIso && (
        <Text variant="small" styles={{ root: { color: '#605e5c' } }}>
          Submissions close {formatDeadline(submissionDeadlineIso)}. One submission per SE.
        </Text>
      )}

      <Separator />

      <section className={styles.section}>
        <Text variant="large" block className={styles.sectionTitle}>
          Your info
        </Text>
        <Stack tokens={{ childrenGap: 12 }}>
          <TextField
            label="SE name"
            required
            value={submission.seName}
            onChange={(_, v) => updateField('seName', v || '')}
            errorMessage={errors.seName}
            disabled={busy}
          />
          <TextField label="Email" value={submission.seEmail} disabled readOnly />
          <TextField
            label="Org / region"
            required
            placeholder="e.g. EMEA-North, Central US, APJ-South"
            value={submission.org}
            onChange={(_, v) => updateField('org', v || '')}
            errorMessage={errors.org}
            disabled={busy}
          />
          <TextField
            label="Manager"
            required
            value={submission.manager}
            onChange={(_, v) => updateField('manager', v || '')}
            errorMessage={errors.manager}
            disabled={busy}
          />
          <Dropdown
            label="Business unit"
            required
            placeholder="Choose one"
            options={BU_OPTIONS}
            selectedKey={submission.businessUnit || undefined}
            onChange={(_, opt) => opt && updateField('businessUnit', opt.key as ISubmission['businessUnit'])}
            errorMessage={errors.businessUnit}
            disabled={busy}
          />
          <div>
            <TextField
              label="Brief description of your story"
              required
              multiline
              rows={3}
              placeholder="2&ndash;3 sentences a judge can skim before watching the video."
              value={submission.storyDescription}
              onChange={(_, v) => updateField('storyDescription', v || '')}
              errorMessage={errors.storyDescription}
              disabled={busy}
            />
            <CharCount
              length={submission.storyDescription.length}
              min={FIELD_LIMITS.storyDescription.min}
              max={FIELD_LIMITS.storyDescription.max}
            />
          </div>
        </Stack>
      </section>

      <Separator />

      <section className={styles.section}>
        <Text variant="large" block className={styles.sectionTitle}>
          Presentation expectations
        </Text>
        <Text variant="small" block className={styles.sectionSubtitle}>
          A short answer for each element judges will score. This is a structured abstract of your
          pitch, not a transcript.
        </Text>
        <Stack tokens={{ childrenGap: 12 }}>
          {PRESENTATION_QUESTIONS.map((q) => (
            <div key={q.key}>
              <TextField
                label={q.label}
                description={q.helperText}
                required
                multiline
                rows={3}
                value={submission[q.key]}
                onChange={(_, v) => updateField(q.key, v || '')}
                errorMessage={errors[q.key]}
                disabled={busy}
              />
              <CharCount length={submission[q.key].length} min={q.minLength} max={q.maxLength} />
            </div>
          ))}
        </Stack>
      </section>

      <Separator />

      <section className={styles.section}>
        <Text variant="large" block className={styles.sectionTitle}>
          Your video
        </Text>
        <Text variant="small" block className={styles.sectionSubtitle}>
          MP4, MOV, WMV, AVI, or M4V, up to {(maxFileSizeMB / 1024).toFixed(1)} GB. Export at 1080p H.264
          rather than 4K/ProRes to keep the file manageable.
        </Text>

        <Stack tokens={{ childrenGap: 10 }}>
          <div className={styles.fileRow}>
            <DefaultButton
              text={videoFile ? 'Choose a different file' : 'Choose video file'}
              onClick={() => fileInputRef.current?.click()}
              disabled={busy}
            />
            <input
              ref={fileInputRef}
              type="file"
              accept="video/mp4,video/quicktime,video/x-ms-wmv,video/x-msvideo,.mp4,.mov,.wmv,.avi,.m4v"
              className={styles.hiddenInput}
              onChange={onFileChosen}
            />
            {videoFile && (
              <Text>
                {videoFile.name} &middot; {formatBytes(videoFile.size)}
              </Text>
            )}
          </div>
          {errors.video && (
            <MessageBar messageBarType={MessageBarType.error}>{errors.video}</MessageBar>
          )}
          {videoFile && submission.businessUnit && submission.seName && (
            <div>
              <Text variant="small">Will be uploaded as:</Text>
              <div className={styles.fileNamePreview}>{previewFileName}</div>
            </div>
          )}

          <Checkbox
            label="My video is 15&ndash;30 minutes long."
            checked={submission.durationConfirmed}
            onChange={(_, checked) => updateField('durationConfirmed', !!checked)}
            disabled={busy}
          />
          {errors.durationConfirmed && (
            <Text variant="small" styles={{ root: { color: '#a4262c' } }}>
              {errors.durationConfirmed}
            </Text>
          )}

          <Checkbox
            label="I understand this file will be named and stored using the program's naming convention."
            checked={submission.namingConfirmed}
            onChange={(_, checked) => updateField('namingConfirmed', !!checked)}
            disabled={busy}
          />
          {errors.namingConfirmed && (
            <Text variant="small" styles={{ root: { color: '#a4262c' } }}>
              {errors.namingConfirmed}
            </Text>
          )}

          <Checkbox
            label="OK to feature this as an enablement example if selected (optional)."
            checked={submission.consentToFeature}
            onChange={(_, checked) => updateField('consentToFeature', !!checked)}
            disabled={busy}
          />
        </Stack>
      </section>

      {busy && (
        <ProgressIndicator
          label={phase === 'uploading' ? 'Uploading video…' : 'Saving submission…'}
          description={
            phase === 'uploading'
              ? `${formatBytes(uploadProgress.bytesUploaded)} of ${formatBytes(uploadProgress.totalBytes)} (${uploadProgress.percent}%) — you can stay on this page, it'll keep going even on a slow connection.`
              : undefined
          }
          percentComplete={phase === 'uploading' ? uploadProgress.percent / 100 : undefined}
        />
      )}

      {phase === 'error' && submitError && (
        <MessageBar messageBarType={MessageBarType.error}>
          Something interrupted the upload: {submitError} Your answers are still here — hit submit to
          retry.
        </MessageBar>
      )}

      <Stack horizontal tokens={{ childrenGap: 10 }} styles={{ root: { marginTop: 16 } }}>
        <PrimaryButton text={busy ? 'Submitting…' : 'Submit'} onClick={handleSubmit} disabled={busy} />
      </Stack>
    </Stack>
  );
};
