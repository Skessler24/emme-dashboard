import { useEffect, useState, type FormEvent } from 'react';
import { api } from '../../api';
import { TileWithSetup } from '../setup/TileSetup';
import { ReflectiveMapPanel } from './ReflectiveMapPanel';

type Document = {
  key: string;
  name: string;
  providerName: string;
  staffEmail: string;
  webUrl: string;
  lastModified: string;
  nextDate: string;
};

type ListResponse = {
  documents: Document[];
  folderUrl?: string;
  path?: string;
};

function when(value: string): string {
  if (!value) return '';
  const dt = new Date(value);
  if (Number.isNaN(dt.getTime())) return value;
  return dt.toLocaleString('en-US', { timeZone: 'America/Denver', dateStyle: 'medium', timeStyle: 'short' });
}

export function ReflectiveSupervisionTile() {
  return (
    <TileWithSetup hashId="reflective-supervision" tileId="reflective-supervision" label="Reflective Supervision" mark="~setup">
      <>
        <ReflectiveMapPanel />
        <ReflectiveSupervisionDocs />
      </>
    </TileWithSetup>
  );
}

function ReflectiveSupervisionDocs() {
  const [docs, setDocs] = useState<Document[]>([]);
  const [folderUrl, setFolderUrl] = useState('');
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(true);
  const [savingKey, setSavingKey] = useState('');
  const [draftDates, setDraftDates] = useState<Record<string, string>>({});
  const [draftEmails, setDraftEmails] = useState<Record<string, string>>({});

  function load() {
    setLoading(true);
    api<ListResponse>('/api/reflective-supervision/documents')
      .then(function (data) {
        const list = data.documents || [];
        setDocs(list);
        setFolderUrl(data.folderUrl || '');
        const dates: Record<string, string> = {};
        const emails: Record<string, string> = {};
        list.forEach(function (doc) {
          dates[doc.key] = doc.nextDate || '';
          emails[doc.key] = doc.staffEmail || '';
        });
        setDraftDates(dates);
        setDraftEmails(emails);
        setError('');
      })
      .catch(function (err: Error) {
        setDocs([]);
        setError(err.message);
      })
      .finally(function () {
        setLoading(false);
      });
  }

  useEffect(function () { load(); }, []);

  async function saveDoc(event: FormEvent, doc: Document) {
    event.preventDefault();
    setSavingKey(doc.key);
    setError('');
    try {
      await api('/api/reflective-supervision/documents', {
        method: 'POST',
        body: {
          action: 'save-date',
          documentKey: doc.key,
          nextDate: draftDates[doc.key] || '',
          staffEmail: draftEmails[doc.key] || '',
        },
      });
      load();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Could not save the next date');
    } finally {
      setSavingKey('');
    }
  }

  return (
    <section>
      <h2 className="section-heading">Provider documents</h2>
      <p className="lede">
        Each tile opens that provider’s Reflective Supervision Word document in SharePoint.
        Set the next proposed date here so the provider sees it on their dashboard.
      </p>
      {folderUrl ? (
        <p>
          <a className="btn btn--ghost" href={folderUrl} target="_blank" rel="noopener noreferrer">
            Open SharePoint folder
          </a>
        </p>
      ) : null}
      {error ? <p className="error">{error}</p> : null}
      {loading ? <p className="muted">Loading Reflective Supervision documents…</p> : null}
      {!loading && !error && docs.length === 0 ? (
        <p className="empty">No Word documents were found in the Reflective Supervision SharePoint folder.</p>
      ) : null}
      {docs.length > 0 ? (
        <ul className="hub-tiles" role="list">
          {docs.map(function (doc) {
            return (
              <li key={doc.key} className="hub-tile">
                <a className="hub-tile__link" href={doc.webUrl} target="_blank" rel="noopener noreferrer">
                  <strong>{doc.providerName || doc.name}</strong>
                  <span>{doc.name}</span>
                  <span className="hub-tile__meta">Updated {when(doc.lastModified) || '—'}</span>
                  <span className="hub-tile__action">Open document →</span>
                </a>
                <form className="hub-tile__form" onSubmit={function (event) { return saveDoc(event, doc); }}>
                  <label>
                    Next proposed date
                    <input
                      value={draftDates[doc.key] || ''}
                      onChange={function (event) {
                        const value = event.target.value;
                        setDraftDates(function (prev) { return { ...prev, [doc.key]: value }; });
                      }}
                      placeholder="MM/DD/YYYY"
                    />
                  </label>
                  <label>
                    Provider email
                    <input
                      value={draftEmails[doc.key] || ''}
                      onChange={function (event) {
                        const value = event.target.value;
                        setDraftEmails(function (prev) { return { ...prev, [doc.key]: value }; });
                      }}
                      placeholder="name@emmeco.org"
                    />
                  </label>
                  <button className="btn btn--ghost" type="submit" disabled={savingKey === doc.key}>
                    {savingKey === doc.key ? 'Saving…' : 'Save'}
                  </button>
                </form>
              </li>
            );
          })}
        </ul>
      ) : null}
    </section>
  );
}
