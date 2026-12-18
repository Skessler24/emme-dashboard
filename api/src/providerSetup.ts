import { GraphError, candidateSiteIds, getUserDisplayName, graphGet, graphGetText, graphIsConfigured, siteHoldingFolder } from './graphClient';

/**
 * Finds a provider's existing SharePoint folder by their emmeco.org email.
 * This only reads folders that are already there. It does not create folders or files.
 * An optional emme-provider.json in the folder can name the email directly.
 * Otherwise the folder or workbook name is matched to the provider's name and email.
 */

export const MILEAGE_ROOT = ['EMME', 'PAYROLL & MILEAGE', 'Mileage'];
// The leadership files now sit at the top of the Documents library on the Emme team site (no "EMME" folder above them).
export const SCHEDULE_ROOT = ['LEADERSHIP TEAM', 'EMME Processes', 'Referral Process', 'Provider Schedules'];
export const RS_OBSERVATION_ROOT = ['LEADERSHIP TEAM', 'EMME Processes', 'RS_Observation Process'];
const MARKER = 'emme-provider.json';

export type FoundProviderFile = {
  folder: string;
  fileName: string;
  path: string;
  matchedBy: 'email' | 'name';
};

type DriveItem = { name: string; isFolder: boolean };

export function emmeEmail(value: string): string {
  const email = String(value || '').trim().toLowerCase();
  return /@emmeco\.org$/.test(email) ? email : '';
}

function normName(value: string): string {
  return String(value || '').toLowerCase().replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ').trim();
}

function compact(value: string): string {
  return normName(value).replace(/\s/g, '');
}

function shortCode(name: string): string {
  const parts = normName(name).split(' ').filter(Boolean);
  if (parts.length < 2) return parts[0] || '';
  return parts[0].slice(0, 3) + parts[parts.length - 1].slice(0, 3);
}

function labelOf(value: string): string {
  return compact(String(value || '')
    .replace(/\.xlsx$/i, '')
    .replace(/\b(schedule|mileage|reimbursement|form|20\d{2})\b/gi, ' '));
}

export function providerMatchScore(candidate: string, staffName: string, email: string): number {
  const folder = labelOf(candidate);
  const name = compact(staffName);
  const code = shortCode(staffName);
  const local = compact((email || '').split('@')[0] || '');
  if (!folder) return 0;
  if (local && folder === local) return 100;
  if (name && folder === name) return 95;
  if (code && folder === code) return 90;
  return 0;
}

/** Looser match for files named by first name ("Kelly Schedule.xlsx") or initials ("SB Schedule.xlsx"). */
export function looseFileScore(candidate: string, staffName: string): number {
  const label = labelOf(candidate);
  const parts = normName(staffName).split(' ').filter(Boolean);
  if (!label || !parts.length) return 0;
  const first = parts[0];
  const last = parts.length > 1 ? parts[parts.length - 1] : '';
  if (label === first) return 85;
  // Initials fit less well than the first name, so "Sam Schedule" wins over "SB Schedule" for Sam B.
  if (last && (label === first + last[0] || label === first[0] + last[0])) return 80;
  return 0;
}

/**
 * When the MILEAGE_FOLDER_URL setting holds a sharing link to the Mileage folder, the folder's real place is
 * read from SharePoint and used in place of the fixed path above. The answer is kept for ten minutes.
 */
let mileageResolvedAt = 0;
export async function resolveMileageRoot(): Promise<string[]> {
  const url = String(process.env.MILEAGE_FOLDER_URL || '').trim();
  if (!url || !graphIsConfigured() || Date.now() - mileageResolvedAt < 10 * 60 * 1000) return MILEAGE_ROOT;
  try {
    const id = 'u!' + Buffer.from(url, 'utf8').toString('base64').replace(/=+$/g, '').replace(/\//g, '_').replace(/\+/g, '-');
    const item = await graphGet('/shares/' + encodeURIComponent(id) + '/driveItem?$select=name,parentReference');
    const parent = String((item && item.parentReference && item.parentReference.path) || '');
    const match = parent.match(/root:(.*)$/);
    if (match && item && item.name) {
      const segments = match[1].split('/').filter(Boolean).map(function (part) { return decodeURIComponent(part); }).concat([String(item.name)]);
      MILEAGE_ROOT.splice(0, MILEAGE_ROOT.length, ...segments);
      mileageResolvedAt = Date.now();
    }
  } catch (_) { /* keep the folder path that is already set */ }
  return MILEAGE_ROOT;
}

async function librarySiteId(): Promise<string> {
  await resolveMileageRoot();
  return siteHoldingFolder(MILEAGE_ROOT, 'SharePoint is not configured.');
}

function drivePath(segments: string[]): string {
  return segments.map(encodeURIComponent).join('/');
}

async function listChildren(segments: string[]): Promise<DriveItem[]> {
  const siteId = await librarySiteId();
  const path = '/sites/' + siteId + '/drive/root:/' + drivePath(segments) + ':/children?$select=name,folder,file';
  try {
    const data = await graphGet(path);
    return ((data && data.value) || []).map(function (item: { name?: string; folder?: unknown }) {
      return { name: String(item.name || ''), isFolder: !!item.folder };
    });
  } catch (err) {
    if (err instanceof GraphError && (err.status === 404 || /itemNotFound/i.test(err.message))) return [];
    throw err;
  }
}

async function markerEmail(segments: string[]): Promise<string> {
  const siteId = await librarySiteId();
  const path = '/sites/' + siteId + '/drive/root:/' + drivePath(segments.concat([MARKER])) + ':/content';
  try {
    const text = await graphGetText(path);
    const parsed = JSON.parse(text) as { email?: string };
    return emmeEmail(String(parsed && parsed.email || ''));
  } catch (_) {
    return '';
  }
}

function workbookName(files: DriveItem[], kind: 'mileage' | 'schedule'): string {
  const books = files.filter(function (file) {
    return !file.isFolder && /\.xlsx$/i.test(file.name) && file.name.indexOf('~$') !== 0;
  });
  // A read-only "- Dashboard Copy.xlsx" is only used when the folder has no other workbook,
  // so Import from folder can still restore the schedule from it.
  const own = kind === 'schedule' ? books.filter(function (file) { return !/-\s*dashboard copy\.xlsx$/i.test(file.name); }) : books;
  const pool = own.length ? own : books;
  const preferred = pool.find(function (file) {
    return kind === 'mileage' ? /mileage/i.test(file.name) : /schedule/i.test(file.name);
  });
  return (preferred || pool[0] || { name: '' }).name;
}

export async function findExistingProviderFile(root: string[], email: string, displayName: string, kind: 'mileage' | 'schedule'): Promise<FoundProviderFile | null> {
  const providerEmail = emmeEmail(email);
  const entries = await listChildren(root);
  let emailFolder = '';
  for (let i = 0; i < entries.length; i++) {
    const item = entries[i];
    if (!item.isFolder) continue;
    const marked = await markerEmail(root.concat([item.name]));
    if (marked && marked === providerEmail) {
      emailFolder = item.name;
      break;
    }
  }
  let bestFolder = emailFolder;
  let bestScore = emailFolder ? 100 : 0;
  let matchedBy: 'email' | 'name' = emailFolder ? 'email' : 'name';
  if (!bestFolder) {
    entries.forEach(function (item) {
      if (!item.isFolder) return;
      const score = Math.max(providerMatchScore(item.name, displayName, providerEmail), providerMatchScore(item.name, displayName, ''));
      if (score > bestScore) {
        bestScore = score;
        bestFolder = item.name;
        matchedBy = providerEmail && compact(item.name) === compact(providerEmail.split('@')[0] || '') ? 'email' : 'name';
      }
    });
  }
  if (bestFolder && (emailFolder || bestScore >= 90)) {
    const inside = await listChildren(root.concat([bestFolder]));
    const fileName = workbookName(inside, kind);
    const segments = fileName ? root.concat([bestFolder, fileName]) : root.concat([bestFolder]);
    return { folder: bestFolder, fileName, path: '/' + segments.join('/'), matchedBy };
  }
  const rootBooks = entries.filter(function (item) {
    return !item.isFolder && /\.xlsx$/i.test(item.name) && item.name.indexOf('~$') !== 0 &&
      !(kind === 'schedule' && /-\s*dashboard copy\.xlsx$/i.test(item.name));
  });
  let bestFile = '';
  let fileScore = 0;
  let tied = false;
  rootBooks.forEach(function (item) {
    const score = Math.max(providerMatchScore(item.name, displayName, providerEmail), looseFileScore(item.name, displayName));
    if (score > fileScore) {
      fileScore = score;
      bestFile = item.name;
      tied = false;
    } else if (score === fileScore && score > 0) {
      tied = true;
    }
  });
  // Files named only by first name ("Kelly Schedule.xlsx") count, but only when exactly one file fits.
  if (!bestFile || fileScore < 80 || (fileScore < 90 && tied) || !/\.xlsx$/i.test(bestFile)) return null;
  return {
    folder: '',
    fileName: bestFile,
    path: '/' + root.concat([bestFile]).join('/'),
    matchedBy: 'name',
  };
}

export async function searchProviderLibraries(email: string, displayName: string): Promise<{
  email: string;
  name: string;
  mileage: FoundProviderFile | null;
  schedule: FoundProviderFile | null;
}> {
  const providerEmail = emmeEmail(email);
  if (!providerEmail) throw new GraphError(400, 'Use the provider’s emmeco.org email.');
  let name = String(displayName || '').trim();
  if (!name && graphIsConfigured()) name = await getUserDisplayName(providerEmail);
  if (!name) name = providerEmail;
  await resolveMileageRoot();
  const mileage = await findExistingProviderFile(MILEAGE_ROOT, providerEmail, name, 'mileage');
  const schedule = await findExistingProviderFile(SCHEDULE_ROOT, providerEmail, name, 'schedule');
  return { email: providerEmail, name, mileage, schedule };
}

export type ObservationItem = {
  name: string;
  kind: 'folder' | 'file';
  lastModified: string;
  webUrl: string;
  size: number | null;
};

function assertFolderSegment(segment: string): string {
  const name = String(segment || '').trim();
  if (!name || name === '.' || name === '..' || /[\\/]/.test(name) || name.length > 180) {
    throw new GraphError(400, 'Folder path is not valid');
  }
  return name;
}

let observationSiteCache = { id: '', expires: 0 };

async function folderOnSite(siteId: string, segments: string[]): Promise<{ webUrl: string } | null> {
  try {
    const hit = await graphGet('/sites/' + siteId + '/drive/root:/' + drivePath(segments) + '?$select=id,webUrl,folder');
    if (!hit || !hit.folder) return null;
    return { webUrl: String(hit.webUrl || '') };
  } catch (err) {
    if (err instanceof GraphError && (err.status === 404 || /itemNotFound/i.test(err.message))) return null;
    throw err;
  }
}

/**
 * Reflective Supervision files live in
 * EMME/LEADERSHIP TEAM/EMME Processes/RS_Observation Process.
 * The shared Emme site is checked first, then the legacy personal library.
 */
async function observationSiteId(): Promise<string> {
  if (observationSiteCache.id && observationSiteCache.expires > Date.now()) return observationSiteCache.id;
  const tries = await candidateSiteIds();
  let last: unknown = null;
  for (let i = 0; i < tries.length; i++) {
    try {
      const found = await folderOnSite(tries[i], RS_OBSERVATION_ROOT);
      if (found) {
        // Remembered for a few minutes only, so a moved folder is found again without a restart.
        observationSiteCache = { id: tries[i], expires: Date.now() + 5 * 60 * 1000 };
        return tries[i];
      }
    } catch (err) {
      last = err;
      if (err instanceof GraphError && (err.status === 401 || err.status === 403 || err.status === 404)) continue;
      throw err;
    }
  }
  if (last instanceof GraphError && last.status !== 404) throw last;
  throw new GraphError(404, 'The Reflective Supervision folder was not found in SharePoint.');
}

async function listDriveChildren(siteId: string, segments: string[]): Promise<ObservationItem[]> {
  let next: string | null = '/sites/' + siteId + '/drive/root:/' + drivePath(segments) +
    ':/children?$select=name,lastModifiedDateTime,folder,file,webUrl,size&$top=200';
  const items: ObservationItem[] = [];
  for (let page = 0; page < 10 && next; page++) {
    const data = await graphGet(next);
    const value = (data && data.value) || [];
    value.forEach(function (item: { name?: string; lastModifiedDateTime?: string; folder?: unknown; webUrl?: string; size?: number }) {
      const name = String(item.name || '');
      if (!name || name.indexOf('~$') === 0) return;
      const isFolder = !!item.folder;
      items.push({
        name,
        kind: isFolder ? 'folder' : 'file',
        lastModified: String(item.lastModifiedDateTime || ''),
        webUrl: String(item.webUrl || ''),
        size: isFolder || typeof item.size !== 'number' ? null : item.size,
      });
    });
    next = data && data['@odata.nextLink'] ? String(data['@odata.nextLink']) : null;
  }
  items.sort(function (a, b) {
    if (a.kind !== b.kind) return a.kind === 'folder' ? -1 : 1;
    return a.name.localeCompare(b.name, undefined, { sensitivity: 'base' });
  });
  return items;
}

export async function listObservationProcess(relative: string[]): Promise<{ path: string; webUrl: string; items: ObservationItem[] }> {
  const extra = (relative || []).map(assertFolderSegment);
  const siteId = await observationSiteId();
  const segments = RS_OBSERVATION_ROOT.concat(extra);
  const folder = await folderOnSite(siteId, segments);
  if (!folder) throw new GraphError(404, 'That Reflective Supervision folder was not found.');
  const items = await listDriveChildren(siteId, segments);
  return { path: '/' + segments.join('/'), webUrl: folder.webUrl, items };
}

export type ReflectiveDoc = {
  key: string;
  name: string;
  providerName: string;
  staffEmail: string;
  webUrl: string;
  lastModified: string;
  nextDate: string;
};

type ReflectiveMeta = {
  key: string;
  nextDate?: string;
  staffEmail?: string;
};

const RS_DATES_BLOB = 'reflective-supervision/dates.json';

function docKey(name: string, webUrl: string): string {
  return (String(name || '').trim().toLowerCase() + '|' + String(webUrl || '').trim().toLowerCase()).slice(0, 300);
}

function providerLabel(fileName: string): string {
  return String(fileName || '')
    .replace(/\.(docx?|pdf)$/i, '')
    .replace(/\s+RS\s*$/i, '')
    .replace(/[_-]+/g, ' ')
    .replace(/\b(rs|reflective|supervision|observation|process|form|20\d{2})\b/gi, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function parseDateFromName(fileName: string): string {
  const text = String(fileName || '');
  const iso = text.match(/(20\d{2})[-_.](\d{1,2})[-_.](\d{1,2})/);
  if (iso) {
    return iso[2].padStart(2, '0') + '/' + iso[3].padStart(2, '0') + '/' + iso[1];
  }
  const us = text.match(/(\d{1,2})[-_.](\d{1,2})[-_.](20\d{2})/);
  if (us) {
    return us[1].padStart(2, '0') + '/' + us[2].padStart(2, '0') + '/' + us[3];
  }
  return '';
}

async function readReflectiveMeta(): Promise<ReflectiveMeta[]> {
  const conn = process.env.AZURE_STORAGE_CONNECTION_STRING || '';
  if (!conn) return [];
  try {
    const { BlobServiceClient } = await import('@azure/storage-blob');
    const blob = BlobServiceClient.fromConnectionString(conn)
      .getContainerClient(process.env.AZURE_STORAGE_CONTAINER || 'emme-reports')
      .getBlockBlobClient(RS_DATES_BLOB);
    if (!(await blob.exists())) return [];
    const parsed = JSON.parse((await blob.downloadToBuffer()).toString('utf8'));
    return Array.isArray(parsed) ? parsed as ReflectiveMeta[] : [];
  } catch (_) {
    return [];
  }
}

async function writeReflectiveMeta(rows: ReflectiveMeta[]): Promise<void> {
  const conn = process.env.AZURE_STORAGE_CONNECTION_STRING || '';
  if (!conn) throw new GraphError(503, 'Storage is not configured for Reflective Supervision dates.');
  const { BlobServiceClient } = await import('@azure/storage-blob');
  const container = BlobServiceClient.fromConnectionString(conn)
    .getContainerClient(process.env.AZURE_STORAGE_CONTAINER || 'emme-reports');
  await container.createIfNotExists();
  const payload = JSON.stringify(rows);
  await container.getBlockBlobClient(RS_DATES_BLOB).upload(payload, Buffer.byteLength(payload), {
    blobHTTPHeaders: { blobContentType: 'application/json' },
  });
}

async function collectWordDocs(siteId: string, segments: string[], depth: number): Promise<ObservationItem[]> {
  const items = await listDriveChildren(siteId, segments);
  const files: ObservationItem[] = [];
  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    if (item.kind === 'file') {
      if (/\.(docx?|pdf)$/i.test(item.name)) files.push(item);
      continue;
    }
    if (depth >= 2) continue;
    const nested = await collectWordDocs(siteId, segments.concat([item.name]), depth + 1);
    nested.forEach(function (file) { files.push(file); });
  }
  return files;
}

export async function listReflectiveSupervisionDocs(): Promise<{
  path: string;
  folderUrl: string;
  documents: ReflectiveDoc[];
}> {
  // One tile per provider folder in the shared RS Providers directory on Emme team.
  const { listRsProviderFolders } = await import('./reflectiveOffice');
  const listed = await listRsProviderFolders();
  const meta = await readReflectiveMeta();
  const byKey = new Map(meta.map(function (row) { return [row.key, row]; }));
  const byName = new Map(meta.map(function (row) {
    return [String(row.key || '').toLowerCase(), row];
  }));
  const documents = listed.documents.map(function (folder) {
    const saved = byKey.get(folder.key)
      || byName.get(folder.providerName.toLowerCase())
      || byName.get(folder.name.toLowerCase());
    return {
      key: folder.key,
      name: folder.documentName || folder.name,
      providerName: folder.providerName,
      staffEmail: String((saved && saved.staffEmail) || ''),
      webUrl: folder.webUrl,
      lastModified: folder.lastModified,
      nextDate: String((saved && saved.nextDate) || parseDateFromName(folder.documentName || folder.name) || ''),
    };
  });
  return {
    path: listed.path,
    folderUrl: listed.folderUrl,
    documents,
  };
}

export async function reflectiveSupervisionForProvider(email: string, displayName: string): Promise<ReflectiveDoc | null> {
  const docs = await listReflectiveSupervisionDocs();
  const providerEmail = emmeEmail(email);
  const byEmail = docs.documents.find(function (doc) {
    return providerEmail && emmeEmail(doc.staffEmail) === providerEmail;
  });
  if (byEmail) return byEmail;
  let best: ReflectiveDoc | null = null;
  let bestScore = 0;
  docs.documents.forEach(function (doc) {
    const score = Math.max(
      providerMatchScore(doc.providerName, displayName, providerEmail),
      providerMatchScore(doc.name, displayName, providerEmail),
    );
    if (score > bestScore) {
      bestScore = score;
      best = doc;
    }
  });
  return bestScore >= 75 ? best : null;
}

export async function saveReflectiveSupervisionDate(
  keyOrName: string,
  nextDate: string,
  staffEmail: string,
): Promise<{ ok: boolean; error?: string }> {
  const key = String(keyOrName || '').trim();
  if (!key) return { ok: false, error: 'Document is required' };
  try {
    const listed = await listReflectiveSupervisionDocs();
    const match = listed.documents.find(function (doc) {
      return doc.key === key || doc.name === key || doc.providerName === key;
    });
    if (!match) return { ok: false, error: 'That Reflective Supervision document was not found' };
    const rows = await readReflectiveMeta();
    const existing = rows.find(function (row) { return row.key === match.key; });
    if (existing) {
      existing.nextDate = String(nextDate || '').trim();
      if (staffEmail) existing.staffEmail = emmeEmail(staffEmail) || existing.staffEmail;
    } else {
      rows.push({
        key: match.key,
        nextDate: String(nextDate || '').trim(),
        staffEmail: emmeEmail(staffEmail),
      });
    }
    await writeReflectiveMeta(rows);
    return { ok: true };
  } catch (err) {
    const message = err instanceof Error ? err.message : 'Could not save the next date';
    return { ok: false, error: message.slice(0, 200) };
  }
}
