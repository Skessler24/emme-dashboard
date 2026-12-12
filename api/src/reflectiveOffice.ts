import { GraphError, graphGet, graphSend } from './graphClient';
import { copyFileName, matchingFolder } from './reflectiveMap';

/**
 * SharePoint snapshot and Outlook for reflective supervision.
 * Calendar events and emails say that a meeting exists. They do not include what was said.
 */

/** Shared Emme team folder: LEADERSHIP TEAM / EMME Processes / RS_Observation Process / RS Providers */
const SHARE_URL = 'https://emmeco031.sharepoint.com/:f:/s/Emmeteam/IgC76zwHwa13Rp6tgPf4ysldAf8v9GKA9LPp1ML4qvUVUl8?e=ZKEfn2';

/** Kelly gives reflective supervision. Every other provider receives it. */
export const SUPERVISOR_NAME = 'Kelly Fitzpatrick';

const SUPERVISOR_WAITING = 'Kelly Fitzpatrick’s mailbox could not be opened yet. Email and her calendar will start after Microsoft permission is granted.';

type ShareFolder = { driveId: string; folderId: string; name: string };

let shareCache: { folder: ShareFolder; webUrl: string; expires: number } | null = null;
let supervisorCache: { email: string; error: string; expires: number } | null = null;

export function resetReflectiveOfficeCache(): void {
  shareCache = null;
  supervisorCache = null;
}

function shareId(url: string): string {
  return 'u!' + Buffer.from(url, 'utf8').toString('base64').replace(/=+$/g, '').replace(/\//g, '_').replace(/\+/g, '-');
}

function graphMessage(err: unknown): string {
  if (err instanceof GraphError) return err.message;
  return 'Microsoft 365 did not accept that request.';
}

async function rsProvidersFolder(): Promise<ShareFolder & { webUrl: string }> {
  if (shareCache && shareCache.expires > Date.now()) {
    return Object.assign({}, shareCache.folder, { webUrl: shareCache.webUrl });
  }
  const item = await graphGet('/shares/' + shareId(SHARE_URL) + '/driveItem?$select=id,name,webUrl,parentReference');
  const driveId = String(item && item.parentReference && item.parentReference.driveId || '');
  const folderId = String(item && item.id || '');
  if (!driveId || !folderId) throw new GraphError(502, 'The RS Providers folder could not be opened.');
  const folder = { driveId, folderId, name: String(item.name || 'RS Providers') };
  const webUrl = String(item && item.webUrl || SHARE_URL);
  shareCache = { folder, webUrl, expires: Date.now() + 5 * 60 * 1000 };
  return Object.assign({}, folder, { webUrl });
}

export type RsProviderFolder = {
  key: string;
  name: string;
  providerName: string;
  webUrl: string;
  lastModified: string;
  documentName: string;
};

function providerNameFromFolder(folderName: string): string {
  return String(folderName || '')
    .replace(/\s+RS\s*$/i, '')
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim() || folderName;
}

/**
 * One tile per provider folder under RS Providers.
 * Prefers a Word document inside the folder when one exists; otherwise opens the folder.
 */
export async function listRsProviderFolders(): Promise<{ folderUrl: string; path: string; documents: RsProviderFolder[] }> {
  const root = await rsProvidersFolder();
  let next: string | null = '/drives/' + root.driveId + '/items/' + root.folderId
    + '/children?$select=id,name,webUrl,lastModifiedDateTime,folder,file&$top=200';
  const folders: Array<{ id: string; name: string; webUrl: string; lastModified: string }> = [];
  for (let page = 0; page < 10 && next; page++) {
    const data = await graphGet(next);
    ((data && data.value) || []).forEach(function (item: {
      id?: string;
      name?: string;
      webUrl?: string;
      lastModifiedDateTime?: string;
      folder?: unknown;
    }) {
      const name = String(item.name || '');
      if (!name || !item.folder || name.indexOf('~$') === 0) return;
      folders.push({
        id: String(item.id || ''),
        name,
        webUrl: String(item.webUrl || ''),
        lastModified: String(item.lastModifiedDateTime || ''),
      });
    });
    next = data && data['@odata.nextLink'] ? String(data['@odata.nextLink']) : null;
  }

  const documents: RsProviderFolder[] = [];
  for (let i = 0; i < folders.length; i++) {
    const folder = folders[i];
    let webUrl = folder.webUrl;
    let documentName = folder.name;
    let lastModified = folder.lastModified;
    try {
      const children = await graphGet(
        '/drives/' + root.driveId + '/items/' + folder.id
        + '/children?$select=name,webUrl,lastModifiedDateTime,file&$top=50',
      );
      const files = ((children && children.value) || [])
        .filter(function (item: { name?: string; file?: unknown; webUrl?: string }) {
          const name = String(item.name || '');
          return item.file && /\.(docx?|pdf)$/i.test(name) && name.indexOf('~$') !== 0;
        })
        .map(function (item: { name?: string; webUrl?: string; lastModifiedDateTime?: string }) {
          return {
            name: String(item.name || ''),
            webUrl: String(item.webUrl || ''),
            lastModified: String(item.lastModifiedDateTime || ''),
          };
        });
      const preferred = files.find(function (file: { name: string }) {
        return /reflective|supervision|\.docx?$/i.test(file.name) && /\.docx?$/i.test(file.name);
      }) || files.find(function (file: { name: string }) {
        return /\.docx?$/i.test(file.name);
      }) || files[0];
      if (preferred && preferred.webUrl) {
        webUrl = preferred.webUrl;
        documentName = preferred.name;
        if (preferred.lastModified) lastModified = preferred.lastModified;
      }
    } catch (_) { /* the folder link is enough when children cannot be read */ }

    documents.push({
      key: folder.id || folder.name,
      name: documentName,
      providerName: providerNameFromFolder(folder.name),
      webUrl: webUrl || folder.webUrl,
      lastModified,
      documentName,
    });
  }

  documents.sort(function (a, b) {
    return a.providerName.localeCompare(b.providerName, undefined, { sensitivity: 'base' });
  });

  return {
    folderUrl: root.webUrl || SHARE_URL,
    path: '/RS Providers',
    documents,
  };
}

export type CopyResult = { ok: boolean; path: string; webUrl: string; error: string };

/** Replaces the provider's read-only PDF in the RS Providers folder. */
export async function saveReadOnlyCopy(providerName: string, email: string, pdf: Buffer): Promise<CopyResult> {
  try {
    const root = await rsProvidersFolder();
    const children = await graphGet('/drives/' + root.driveId + '/items/' + root.folderId + '/children?$select=id,name,folder&$top=200');
    const folders = ((children && children.value) || [])
      .filter(function (item: { folder?: unknown; id?: string; name?: string }) { return item && item.folder && item.id; })
      .map(function (item: { id: string; name?: string }) { return { id: String(item.id), name: String(item.name || '') }; });
    const matched = matchingFolder(folders, providerName, email);
    const parentId = matched ? matched.id : root.folderId;
    const parentName = matched ? matched.name : root.name;
    const fileName = copyFileName(providerName);
    const saved = await graphSend('/drives/' + root.driveId + '/items/' + parentId + ':/' + encodeURIComponent(fileName) + ':/content', {
      method: 'PUT',
      rawBody: pdf,
      contentType: 'application/pdf',
    });
    return {
      ok: true,
      path: parentName + '/' + fileName,
      webUrl: String(saved && saved.webUrl || ''),
      error: '',
    };
  } catch (err) {
    return { ok: false, path: '', webUrl: '', error: graphMessage(err) };
  }
}

export async function addCalendarEvent(email: string, start: string, end: string): Promise<string> {
  const data = await graphSend('/users/' + encodeURIComponent(email) + '/events', {
    method: 'POST',
    jsonBody: {
      subject: 'Reflective supervision',
      body: {
        contentType: 'Text',
        content: 'Confirmed in the Emme dashboard. What was said in the session is not written on this calendar event.',
      },
      start: { dateTime: start + ':00', timeZone: 'America/Denver' },
      end: { dateTime: end + ':00', timeZone: 'America/Denver' },
      isReminderOn: true,
      reminderMinutesBeforeStart: 60,
    },
  });
  return String(data && data.id || '');
}

export async function reflectiveSupervisor(): Promise<{ email: string; name: string; error: string }> {
  if (supervisorCache && supervisorCache.expires > Date.now()) {
    return { email: supervisorCache.email, name: SUPERVISOR_NAME, error: supervisorCache.error };
  }
  try {
    const filter = encodeURIComponent("displayName eq 'Kelly Fitzpatrick'");
    const data = await graphGet('/users?$filter=' + filter + '&$select=displayName,mail,userPrincipalName&$top=5');
    const rows = (data && data.value) || [];
    const match = rows.find(function (row: { displayName?: string }) {
      return String(row && row.displayName || '').trim().toLowerCase() === SUPERVISOR_NAME.toLowerCase();
    }) as { mail?: string; userPrincipalName?: string } | undefined;
    const email = String(match && (match.mail || match.userPrincipalName) || '').trim().toLowerCase();
    if (!match || !/^[a-z0-9._+-]+@emmeco\.org$/.test(email)) {
      supervisorCache = { email: '', error: SUPERVISOR_WAITING, expires: Date.now() + 60 * 1000 };
      return { email: '', name: SUPERVISOR_NAME, error: SUPERVISOR_WAITING };
    }
    supervisorCache = { email, error: '', expires: Date.now() + 10 * 60 * 1000 };
    return { email, name: SUPERVISOR_NAME, error: '' };
  } catch (_) {
    supervisorCache = { email: '', error: SUPERVISOR_WAITING, expires: Date.now() + 60 * 1000 };
    return { email: '', name: SUPERVISOR_NAME, error: SUPERVISOR_WAITING };
  }
}

export async function notifyPerson(fromEmail: string, toEmail: string, subject: string, text: string, allowSelf?: boolean): Promise<string> {
  if (!fromEmail || !toEmail || (fromEmail === toEmail && !allowSelf)) return '';
  try {
    await graphSend('/users/' + encodeURIComponent(fromEmail) + '/sendMail', {
      method: 'POST',
      jsonBody: {
        message: {
          subject,
          body: { contentType: 'Text', content: text },
          toRecipients: [{ emailAddress: { address: toEmail } }],
        },
        saveToSentItems: false,
      },
    });
    return '';
  } catch (err) {
    return graphMessage(err);
  }
}

export type OutlookBlock = { start: string; end: string; subject: string };

/** The provider's Outlook events, so a reflective supervision time is not booked on top of a client visit. */
export async function outlookBlocks(email: string, startDate: string, endDate: string): Promise<{ events: OutlookBlock[]; error: string }> {
  try {
    const path = '/users/' + encodeURIComponent(email) + '/calendarView?startDateTime=' + encodeURIComponent(startDate + 'T00:00:00')
      + '&endDateTime=' + encodeURIComponent(endDate + 'T23:59:59')
      + '&$select=subject,start,end,showAs&$top=40';
    const data = await graphGet(path, { Prefer: 'outlook.timezone="America/Denver"' });
    const events: OutlookBlock[] = [];
    ((data && data.value) || []).forEach(function (item: { subject?: string; start?: { dateTime?: string }; end?: { dateTime?: string }; showAs?: string }) {
      const show = String(item.showAs || '').toLowerCase();
      if (show === 'free') return;
      events.push({
        start: String(item.start && item.start.dateTime || ''),
        end: String(item.end && item.end.dateTime || ''),
        subject: String(item.subject || 'Busy').slice(0, 120),
      });
    });
    return { events, error: '' };
  } catch (err) {
    return { events: [], error: graphMessage(err) };
  }
}
