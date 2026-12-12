import { useEffect, useState } from 'react';
import { api } from '../../api';
import { TileWithSetup } from '../setup/TileSetup';

type Document = {
  key: string;
  name: string;
  providerName: string;
  webUrl: string;
  lastModified: string;
};

type ListResponse = {
  documents: Document[];
  folderUrl?: string;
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
      <ReflectiveSupervisionDocs />
    </TileWithSetup>
  );
}

function ReflectiveSupervisionDocs() {
  const [docs, setDocs] = useState<Document[]>([]);
  const [folderUrl, setFolderUrl] = useState('');
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(true);

  useEffect(function () {
    let cancelled = false;
    setLoading(true);
    api<ListResponse>('/api/reflective-supervision/documents')
      .then(function (data) {
        if (cancelled) return;
        setDocs(data.documents || []);
        setFolderUrl(data.folderUrl || '');
        setError('');
      })
      .catch(function (err: Error) {
        if (cancelled) return;
        setDocs([]);
        setError(err.message);
      })
      .finally(function () {
        if (!cancelled) setLoading(false);
      });
    return function () { cancelled = true; };
  }, []);

  return (
    <section>
      <h1>Reflective Supervision</h1>
      <p className="lede">
        One tile per provider folder in SharePoint RS Providers. Open a tile to edit that provider’s document there.
      </p>
      {folderUrl ? (
        <p>
          <a className="btn btn--ghost" href={folderUrl} target="_blank" rel="noopener noreferrer">
            Open RS Providers folder
          </a>
        </p>
      ) : null}
      {error ? <p className="error">{error}</p> : null}
      {loading ? <p className="muted">Loading provider folders…</p> : null}
      {!loading && !error && docs.length === 0 ? (
        <p className="empty">No provider folders were found in RS Providers.</p>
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
                  <span className="hub-tile__action">Open in SharePoint →</span>
                </a>
              </li>
            );
          })}
        </ul>
      ) : null}
    </section>
  );
}
