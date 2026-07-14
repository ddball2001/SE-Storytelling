// Data model for the SE Storytelling Bounty Program intake form.
// Field keys here double as the React form state keys; SUBMISSION_LIST_FIELDS
// maps each one to the SharePoint list's internal column name (see README.md
// for the full list schema).

export enum BusinessUnit {
  Routing = 'Routing',
  DataCenter = 'Data Center',
  Security = 'Security',
  Campus = 'Campus (Wi-Fi & Edge Switching)'
}

export const BUSINESS_UNITS: BusinessUnit[] = [
  BusinessUnit.Routing,
  BusinessUnit.DataCenter,
  BusinessUnit.Security,
  BusinessUnit.Campus
];

// Short codes used to build the auto-generated video file name, e.g.
// Security_EMEA-North_Alvarez-Dana_v1.mp4
export const BUSINESS_UNIT_CODES: Record<BusinessUnit, string> = {
  [BusinessUnit.Routing]: 'Routing',
  [BusinessUnit.DataCenter]: 'DataCenter',
  [BusinessUnit.Security]: 'Security',
  [BusinessUnit.Campus]: 'Campus'
};

export interface IIntakeQuestion {
  key: keyof ISubmissionAnswers;
  label: string;
  helperText: string;
  minLength: number;
  maxLength: number;
}

// The eight "Presentation Expectations" from the call for entries, one field each
// so judges can scan a structured abstract instead of a wall of text.
export const PRESENTATION_QUESTIONS: IIntakeQuestion[] = [
  {
    key: 'q1CustomerChallenge',
    label: '1. Customer challenge or business problem',
    helperText: 'What was the customer actually struggling with?',
    minLength: 50,
    maxLength: 600
  },
  {
    key: 'q2Context',
    label: '2. Industry, operational, or business context',
    helperText: 'What’s the setting — industry, environment, scale?',
    minLength: 50,
    maxLength: 600
  },
  {
    key: 'q3WhyNow',
    label: '3. Why the problem matters now',
    helperText: 'What’s the urgency or trigger?',
    minLength: 50,
    maxLength: 500
  },
  {
    key: 'q4ImpactOfInaction',
    label: '4. The impact of doing nothing',
    helperText: 'What happens if they don’t act?',
    minLength: 50,
    maxLength: 500
  },
  {
    key: 'q5SolutionNarrative',
    label: '5. The HPE Networking solution narrative',
    helperText: 'How did you frame the solution to the customer?',
    minLength: 50,
    maxLength: 700
  },
  {
    key: 'q6BusinessOutcomes',
    label: '6. Business outcomes and measurable value',
    helperText: 'What outcomes or metrics resulted, or are expected?',
    minLength: 50,
    maxLength: 600
  },
  {
    key: 'q7TechnicalDifferentiation',
    label: '7. Technical differentiation and why we win',
    helperText: 'Why HPE Networking over the alternatives?',
    minLength: 50,
    maxLength: 600
  },
  {
    key: 'q8CallToAction',
    label: '8. A clear call to action',
    helperText: 'What’s the customer’s next step?',
    minLength: 50,
    maxLength: 400
  }
];

export interface ISubmissionAnswers {
  q1CustomerChallenge: string;
  q2Context: string;
  q3WhyNow: string;
  q4ImpactOfInaction: string;
  q5SolutionNarrative: string;
  q6BusinessOutcomes: string;
  q7TechnicalDifferentiation: string;
  q8CallToAction: string;
}

export interface ISubmission extends ISubmissionAnswers {
  seName: string;
  seEmail: string;
  org: string;
  manager: string;
  businessUnit: BusinessUnit | '';
  storyDescription: string;
  durationConfirmed: boolean;
  namingConfirmed: boolean;
  consentToFeature: boolean;
}

export const FIELD_LIMITS = {
  seName: { min: 2, max: 100 },
  org: { min: 2, max: 100 },
  manager: { min: 2, max: 100 },
  storyDescription: { min: 40, max: 400 }
};

export function createEmptySubmission(seName: string, seEmail: string): ISubmission {
  return {
    seName,
    seEmail,
    org: '',
    manager: '',
    businessUnit: '',
    storyDescription: '',
    q1CustomerChallenge: '',
    q2Context: '',
    q3WhyNow: '',
    q4ImpactOfInaction: '',
    q5SolutionNarrative: '',
    q6BusinessOutcomes: '',
    q7TechnicalDifferentiation: '',
    q8CallToAction: '',
    durationConfirmed: false,
    namingConfirmed: false,
    consentToFeature: false
  };
}

// Maps model keys -> SharePoint list internal column names. Keep in sync with
// the "Submissions list schema" table in README.md.
export const SUBMISSION_LIST_FIELDS: Record<string, string> = {
  seName: 'Title',
  seEmail: 'SEEmail',
  org: 'Org',
  manager: 'Manager',
  businessUnit: 'BusinessUnit',
  storyDescription: 'StoryDescription',
  q1CustomerChallenge: 'Q1CustomerChallenge',
  q2Context: 'Q2Context',
  q3WhyNow: 'Q3WhyNow',
  q4ImpactOfInaction: 'Q4ImpactOfInaction',
  q5SolutionNarrative: 'Q5SolutionNarrative',
  q6BusinessOutcomes: 'Q6BusinessOutcomes',
  q7TechnicalDifferentiation: 'Q7TechnicalDifferentiation',
  q8CallToAction: 'Q8CallToAction',
  durationConfirmed: 'DurationConfirmed',
  namingConfirmed: 'NamingConfirmed',
  consentToFeature: 'ConsentToFeature',
  videoFileName: 'VideoFileName',
  videoUrl: 'VideoUrl',
  videoLibraryItemId: 'VideoLibraryItemId',
  submissionStatus: 'SubmissionStatus'
};

export interface IUploadProgress {
  bytesUploaded: number;
  totalBytes: number;
  percent: number;
}

export type SubmitPhase = 'idle' | 'uploading' | 'saving' | 'done' | 'error';
