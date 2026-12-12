import { useEffect, useState, type FormEvent } from 'react';
import { api, type Row } from '../../api';
import { DataTable } from '../DataTable';

type SummaryFile = {
  employee: string;
  fileName: string;
  path: string;
  summary?: {
    openings?: Array<{ date?: string; day?: string; time?: string; status?: string }>;
  };
};

type OpeningSoon = {
  staffName?: string;
  client?: string;
  day?: string;
  time?: string;
  reason?: string;
  opensOn?: string;
  thirdBirthday?: string;
  parExpires?: string;
};

export function ReferralsTile() {
  const [rows, setRows] = useState<Row[]>([]);
  const [openings, setOpenings] = useState<Row[]>([]);
  const [openingSoon, setOpeningSoon] = useState<Row[]>([]);
  const [parExpiring, setParExpiring] = useState<Row[]>([]);
  const [error, setError] = useState('');
  const [referrerName, setReferrerName] = useState('');
  const [assignedTo, setAssignedTo] = useState('');
  const [notes, setNotes] = useState('');

  function load() {
    Promise.all([
      api<{ referrals: Row[] }>('/api/referrals'),
      api<{ staff: SummaryFile[]; openingSoon?: { spots?: OpeningSoon[]; parExpiring?: OpeningSoon[] } }>('/api/scheduling/openings'),
    ]).then(([referralData, openingData]) => {
      setRows(referralData.referrals || []);
      const flat: Row[] = [];
      (openingData.staff || []).forEach((file) => {
        (file.summary?.openings || []).forEach((slot, index) => {
          flat.push({
            id: file.path + ':' + index,
            employee: file.employee,
            day: slot.day || '',
            time: slot.time || '',
            status: slot.status || '',
          });
        });
      });
      setOpenings(flat);
      setOpeningSoon((openingData.openingSoon?.spots || []).map((row, index) => ({
        id: 'soon:' + index,
        staffName: row.staffName || '',
        client: row.client || '',
        opensOn: row.opensOn || '',
        reason: row.reason || '',
        day: row.day || '',
        time: row.time || '',
      })));
      setParExpiring((openingData.openingSoon?.parExpiring || []).map((row, index) => ({
        id: 'par:' + index,
        staffName: row.staffName || '',
        client: row.client || '',
        parExpires: row.parExpires || '',
        opensOn: row.opensOn || '',
        day: row.day || '',
        time: row.time || '',
      })));
      setError('');
    }).catch((err: Error) => setError(err.message));
  }

  useEffect(() => { load(); }, []);

  async function submit(event: FormEvent) {
    event.preventDefault();
    setError('');
    try {
      await api('/api/referrals', {
        method: 'POST',
        body: { referrerName, assignedTo, notes, status: 'New' },
      });
      setReferrerName('');
      setAssignedTo('');
      setNotes('');
      load();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Could not save referral');
    }
  }

  return (
    <section>
      <h1>Referrals</h1>
      <p className="lede">Incoming referrals next to current openings and spots freeing up in the next 30 days.</p>
      <form className="panel" onSubmit={submit}>
        <div className="row">
          <label>Referrer<input value={referrerName} onChange={(event) => setReferrerName(event.target.value)} required /></label>
          <label>Assigned to<input value={assignedTo} onChange={(event) => setAssignedTo(event.target.value)} /></label>
        </div>
        <label>Notes<textarea value={notes} onChange={(event) => setNotes(event.target.value)} /></label>
        <div className="row"><button className="btn" type="submit">Add referral</button></div>
      </form>
      {error ? <p className="error">{error}</p> : null}
      <div className="chart-pair">
        <div>
          <h2>Current openings</h2>
          <DataTable
            rows={openings}
            empty="No open schedule slots right now."
            columns={[
              { key: 'employee', label: 'Staff' },
              { key: 'day', label: 'Day' },
              { key: 'time', label: 'Time' },
              { key: 'status', label: 'Status' },
            ]}
          />
        </div>
        <div>
          <h2>Spots opening in next 30 days</h2>
          <DataTable
            rows={openingSoon}
            empty="No spots open from a 3rd birthday or PAR end in the next 30 days."
            columns={[
              { key: 'staffName', label: 'Staff' },
              { key: 'client', label: 'Client' },
              { key: 'opensOn', label: 'Opens on' },
              { key: 'reason', label: 'Reason' },
              { key: 'day', label: 'Day' },
              { key: 'time', label: 'Time' },
            ]}
          />
          <h2>PARs expiring in next 30 days</h2>
          <DataTable
            rows={parExpiring}
            empty="No PARs expire in the next 30 days."
            columns={[
              { key: 'staffName', label: 'Staff' },
              { key: 'client', label: 'Client' },
              { key: 'parExpires', label: 'PAR ends' },
              { key: 'opensOn', label: 'Opens on' },
            ]}
          />
        </div>
      </div>
      <h2>Referral list</h2>
      <DataTable
        rows={rows}
        empty="No referrals yet."
        columns={[
          { key: 'ReferrerName', label: 'Referrer' },
          { key: 'Status', label: 'Status' },
          { key: 'AssignedTo', label: 'Assigned' },
          { key: 'ReceivedOn', label: 'Received' },
          { key: 'Notes', label: 'Notes' },
        ]}
      />
    </section>
  );
}
