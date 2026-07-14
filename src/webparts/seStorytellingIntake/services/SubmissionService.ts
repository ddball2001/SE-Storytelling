import { SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/files';
import '@pnp/sp/folders';
import '@pnp/sp/site-users/web';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

import { ISubmission, IUploadProgress, SUBMISSION_LIST_FIELDS } from '../models/ISubmission';

// Chunks smaller than SharePoint's default request-size ceiling; comfortable on
// slow/VPN connections. Tune via property pane if your tenant allows larger requests.
const CHUNK_SIZE = 8 * 1024 * 1024; // 8 MB
const MAX_CHUNK_RETRIES = 4;
const RETRY_BASE_DELAY_MS = 1000;

export interface IUploadResult {
  videoUrl: string;
  videoFileName: string;
  videoLibraryItemId: number;
}

/**
 * Wraps the SharePoint calls the intake form needs: current-user lookup,
 * chunked video upload (with per-chunk retry), and submission-list item
 * creation. See README.md for the underlying list/library schema.
 *
 * NOTE: this was hand-authored against PnPjs 3.20's documented API shapes.
 * Verify against `npm ls @pnp/sp` on first local build — PnPjs has shifted
 * return-value shapes across 3.x minor versions before.
 */
export class SubmissionService {
  constructor(
    private sp: SPFI,
    private spHttpClient: SPHttpClient,
    private webAbsoluteUrl: string,
    private listName: string,
    private libraryName: string
  ) {}

  public async getCurrentUser(): Promise<{ name: string; email: string }> {
    const user = await this.sp.web.currentUser();
    return { name: user.Title, email: user.Email || '' };
  }

  private async libraryServerRelativeUrl(): Promise<string> {
    const web = await this.sp.web.select('ServerRelativeUrl')();
    return `${web.ServerRelativeUrl.replace(/\/$/, '')}/${this.libraryName}`;
  }

  /** Appends -2, -3, … if a file with this name already exists, so two SEs can never clobber each other. */
  public async ensureUniqueFileName(fileName: string): Promise<string> {
    const libraryUrl = await this.libraryServerRelativeUrl();
    const dot = fileName.lastIndexOf('.');
    const base = dot > -1 ? fileName.slice(0, dot) : fileName;
    const ext = dot > -1 ? fileName.slice(dot) : '';
    let candidate = fileName;
    let attempt = 1;
    for (;;) {
      const exists = await this.fileExists(`${libraryUrl}/${candidate}`);
      if (!exists) return candidate;
      attempt += 1;
      candidate = `${base}-${attempt}${ext}`;
    }
  }

  private async fileExists(serverRelativeUrl: string): Promise<boolean> {
    try {
      await this.sp.web.getFileByServerRelativePath(serverRelativeUrl).select('Name')();
      return true;
    } catch {
      return false;
    }
  }

  /**
   * Uploads the video, single-shot for small files or chunked-with-retry for
   * anything over CHUNK_SIZE, then resolves the created list item's Id.
   * Resilient to transient blips mid-upload (a chunk is retried in place);
   * it does NOT survive a full page reload/tab close — see README.
   */
  public async uploadVideo(
    file: File,
    fileName: string,
    onProgress: (p: IUploadProgress) => void
  ): Promise<IUploadResult> {
    const libraryUrl = await this.libraryServerRelativeUrl();
    const fileServerRelativeUrl = `${libraryUrl}/${fileName}`;
    const totalBytes = file.size;

    if (totalBytes <= CHUNK_SIZE) {
      await this.sp.web
        .getFolderByServerRelativePath(libraryUrl)
        .files.addUsingPath(fileName, file, { Overwrite: false });
      onProgress({ bytesUploaded: totalBytes, totalBytes, percent: 100 });
    } else {
      await this.uploadChunked(libraryUrl, fileServerRelativeUrl, file, fileName, totalBytes, onProgress);
    }

    const item = await this.sp.web.getFileByServerRelativePath(fileServerRelativeUrl).getItem<{ Id: number }>();

    return {
      videoUrl: `${this.webAbsoluteUrl}${fileServerRelativeUrl}`,
      videoFileName: fileName,
      videoLibraryItemId: item.Id
    };
  }

  private async uploadChunked(
    libraryUrl: string,
    fileServerRelativeUrl: string,
    file: File,
    fileName: string,
    totalBytes: number,
    onProgress: (p: IUploadProgress) => void
  ): Promise<void> {
    const uploadId = this.generateUploadGuid();

    // Create the (empty) file placeholder the chunk calls attach to.
    await this.postRest(
      `/_api/web/GetFolderByServerRelativeUrl('${encodeURIComponent(libraryUrl)}')` +
        `/Files/add(url='${encodeURIComponent(fileName)}',overwrite=false)`,
      new Blob([])
    );

    let offset = 0;
    while (offset < totalBytes) {
      const end = Math.min(offset + CHUNK_SIZE, totalBytes);
      const chunk = file.slice(offset, end);
      const isFirst = offset === 0;
      const isLast = end >= totalBytes;
      const endpoint = isFirst
        ? `StartUpload(uploadId=guid'${uploadId}')`
        : isLast
        ? `FinishUpload(uploadId=guid'${uploadId}',fileOffset=${offset})`
        : `ContinueUpload(uploadId=guid'${uploadId}',fileOffset=${offset})`;

      await this.uploadChunkWithRetry(fileServerRelativeUrl, endpoint, chunk, offset);

      offset = end;
      onProgress({ bytesUploaded: offset, totalBytes, percent: Math.round((offset / totalBytes) * 100) });
    }
  }

  private async uploadChunkWithRetry(
    fileServerRelativeUrl: string,
    endpoint: string,
    chunk: Blob,
    offset: number
  ): Promise<void> {
    let lastError: unknown;
    for (let attempt = 1; attempt <= MAX_CHUNK_RETRIES; attempt++) {
      try {
        await this.postRest(
          `/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent(fileServerRelativeUrl)}')/${endpoint}`,
          chunk
        );
        return;
      } catch (err) {
        lastError = err;
        if (attempt < MAX_CHUNK_RETRIES) {
          await this.delay(RETRY_BASE_DELAY_MS * attempt);
        }
      }
    }
    throw new Error(`Upload stalled at byte ${offset} after ${MAX_CHUNK_RETRIES} attempts: ${lastError}`);
  }

  private delay(ms: number): Promise<void> {
    return new Promise((resolve) => setTimeout(resolve, ms));
  }

  private generateUploadGuid(): string {
    return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (c) => {
      const r = (Math.random() * 16) | 0;
      const v = c === 'x' ? r : (r & 0x3) | 0x8;
      return v.toString(16);
    });
  }

  private async postRest(relativeUrl: string, body: Blob): Promise<SPHttpClientResponse> {
    const response = await this.spHttpClient.post(
      `${this.webAbsoluteUrl}${relativeUrl}`,
      SPHttpClient.configurations.v1,
      { headers: { Accept: 'application/json;odata=nometadata' }, body }
    );
    if (!response.ok) {
      const text = await response.text();
      throw new Error(`${response.status} ${response.statusText}: ${text.slice(0, 300)}`);
    }
    return response;
  }

  public async createSubmissionItem(submission: ISubmission, uploadResult: IUploadResult): Promise<number> {
    const data: Record<string, unknown> = {};
    (Object.keys(submission) as Array<keyof ISubmission>).forEach((key) => {
      const spField = SUBMISSION_LIST_FIELDS[key];
      if (spField) data[spField] = submission[key];
    });
    data[SUBMISSION_LIST_FIELDS.videoFileName] = uploadResult.videoFileName;
    data[SUBMISSION_LIST_FIELDS.videoUrl] = { Url: uploadResult.videoUrl, Description: uploadResult.videoFileName };
    data[SUBMISSION_LIST_FIELDS.videoLibraryItemId] = uploadResult.videoLibraryItemId;
    data[SUBMISSION_LIST_FIELDS.submissionStatus] = 'Submitted';

    const result = await this.sp.web.lists.getByTitle(this.listName).items.add(data);
    return (result as unknown as { Id: number }).Id;
  }
}
