import { useEffect, useState } from 'react';
import { api, type Me, type Row } from '../../api';
import { DataTable } from '../DataTable';

type SummaryFile = {
  employee: string;
  fileName: string;
  path: string;
  summary?: {
    openings?: Array<{ date?: string; day?: string; time?: string; status?: string }>;
    counts?: { open?: number };
  };
};

type OpeningSoon = {
  staffName?: string;
  staffEmail?: string;
  client?: string;
  day?: string;
  time?: string;
  reason?: string;
  opensOn?: string;
  thirdBirthday?: string;
  parExpires?: string;
};

export function StaffExpectationsTile() {
  const [openings, setOpenings] = useState<Row[]>([]);
  const [openingSoon, setOpeningSoon] = useState<Row[]>([]);
  const [parExpiring, setParExpiring] = useState<Row[]>([]);
  const [mileage, setMileage] = useState<Row[]>([]);
  const [cancellations, setCancellations] = useState<Row[]>([]);
  const [compliance, setCompliance] = useState<Row[]>([]);
  const [error, setError] = useState('');
  const [mileageNote, setMileageNote] = useState('');
  const [canApproveZone, setCanApproveZone] = useState(false);

  function loadLists() {
    Promise.all([
      api<{ staff: SummaryFile[]; openingSoon?: { spots?: OpeningSoon[]; parExpiring?: OpeningSoon[] } }>('/api/scheduling/openings'),
      api<{ mileage: Row[]; syncError?: string }>('/api/mileage'),
      api<{ cancellations: Row[] }>('/api/cancellations'),
      api<{ rows: Row[] }>('/api/documentation-compliance'),
      api<Me>('/api/me'),
    ]).then(([openingData, mileageData, cancellationData, complianceData, me]) => {
      const flat: Row[] = [];
      (openingData.staff || []).forEach((file) => {
        const slots = file.summary?.openings || [];
        if (!slots.length) {
          flat.push({ id: file.path, employee: file.employee, fileName: file.fileName, date: '', time: '', status: 'No openings' });
          return;
        }
        slots.forEach((slot, index) => {
          flat.push({
            id: file.path + ':' + index,
            employee: file.employee,
            date: slot.date || '',
            day: slot.day || '',
            time: slot.time || '',
            status: slot.status || '',
          });
        });
      });
      setOpenings(flat);
      const soon = (openingData.openingSoon?.spots || []).map((row, index) => ({
        id: 'soon:' + index,
        staffName: row.staffName || '',
        client: row.client || '',
        day: row.day || '',
        time: row.time || '',
        reason: row.reason || '',
        opensOn: row.opensOn || '',
        thirdBirthday: row.thirdBirthday || '',
        parExpires: row.parExpires || '',
      }));
      setOpeningSoon(soon);
      setParExpiring((openingData.openingSoon?.parExpiring || []).map((row, index) => ({
        id: 'par:' + index,
        staffName: row.staffName || '',
        client: row.client || '',
        opensOn: row.opensOn || '',
        parExpires: row.parExpires || '',
        day: row.day || '',
        time: row.time || '',
      })));
      setMileage(mileageData.mileage || []);
      setMileageNote(mileageData.syncError || '');
      setCancellations(cancellationData.cancellations || []);
      setCompliance(complianceData.rows || []);
      setCanApproveZone(!!me.canApproveMileageZone);
      setError('');
    }).catch((err: Error) => setError(err.message));
  }

  useEffect(() => { loadLists(); }, []);

  async function confirmMileage(row: Row) {
    setError('');
    try {
      await api('/api/mileage', {
        method: 'POST',
        body: { action: 'confirm', staffEmail: row.staffEmail, appointmentId: row.appointmentId },
      });
      loadLists();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Could not confirm mileage');
    }
  }

  async function approveZone(row: Row) {
    setError('');
    try {
      await api('/api/mileage', {
        method: 'POST',
        body: {
          action: 'approve-zone',
          staffEmail: row.staffEmail,
          appointmentId: row.appointmentId,
          clientName: row.client,
        },
      });
      loadLists();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Could not approve the zone exception');
    }
  }

  return (
    <section>
      <h1>Staff expectations</h1>
      <p className="lede">
        Each provider has one schedule spreadsheet in SharePoint. It updates when they save their schedule in the app.
      </p>
      {error ? <p className="error">{error}</p> : null}
      <div className="chart-pair">
        <div>
          <h2>Openings</h2>
          <DataTable
            rows={openings}
            empty="No provider spreadsheets yet. They appear after a provider saves a schedule."
            columns={[
              { key: 'employee', label: 'Staff' },
              { key: 'date', label: 'Date' },
              { key: 'day', label: 'Day' },
              { key: 'time', label: 'Time' },
              { key: 'status', label: 'Status' },
            ]}
          />
        </div>
        <div>
          <h2>Spots opening in next 30 days</h2>
          <p className="muted">Based on the child’s 3rd birthday or PAR end date, whichever comes first.</p>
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
              { key: 'day', label: 'Day' },
              { key: 'time', label: 'Time' },
            ]}
          />
        </div>
      </div>
      <h2>Mileage</h2>
      <p className="muted">
        Each provider’s mileage form is in SharePoint under Payroll & Mileage. In-person trips must stay within 5 miles of home
        (provider SharePoint map) unless Jenny or SB approves. Confirm a row when it is ready for billing.
      </p>
      {mileageNote ? <p className="error">{mileageNote}</p> : null}
      {mileage.length === 0 ? <p className="empty">No mileage yet. It appears after a provider marks a client In person, enters average miles, and both Outlook and IntakeQ show the visit.</p> : (
        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Staff</th><th>Date</th><th>Client</th><th>Service</th><th>Miles</th><th>Zone</th><th>Amount</th><th>Billing</th><th></th>
              </tr>
            </thead>
            <tbody>
              {mileage.map((row) => (
                <tr key={String(row.id || row.appointmentId)}>
                  <td>{String(row.staffName || '')}</td>
                  <td>{String(row.date || '')}</td>
                  <td>{String(row.client || '')}</td>
                  <td>{String(row.service || '')}</td>
                  <td>{String(row.miles ?? '')}</td>
                  <td>{String(row.zoneStatus || '')}</td>
                  <td>{typeof row.amount === 'number' ? '$' + row.amount.toFixed(2) : String(row.amount || '')}</td>
                  <td>{String(row.billing || '')}</td>
                  <td className="row-actions">
                    {String(row.billing || '') === 'Confirmed' ? null : (
                      <>
                        {/zone approval/i.test(String(row.billing || '')) && canApproveZone ? (
                          <button type="button" className="btn btn--ghost" onClick={() => approveZone(row)}>Approve zone</button>
                        ) : null}
                        {/zone approval/i.test(String(row.billing || '')) ? null : (
                          <button type="button" className="btn btn--ghost" onClick={() => confirmMileage(row)}>Confirm</button>
                        )}
                      </>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      <h2>Cancellations</h2>
      <p className="muted">The Cancellations list is filled from IntakeQ by a scheduled Power Automate flow.</p>
      <DataTable rows={cancellations} empty="No cancellations stored yet." columns={[{ key: 'StaffName', label: 'Staff' }, { key: 'AppointmentDate', label: 'When' }, { key: 'Status', label: 'Status' }, { key: 'ClientName', label: 'Client' }, { key: 'ServiceName', label: 'Service' }]} />
      <h2>Documentation</h2>
      <p className="muted">Weekly counts of open notes, evals, and reports. Note text stays in IntakeQ.</p>
      <DataTable rows={compliance} empty="No weekly documentation summary yet." columns={[{ key: 'StaffName', label: 'Staff' }, { key: 'WeekOf', label: 'Week' }, { key: 'OpenNotes', label: 'Open notes' }, { key: 'OpenEvals', label: 'Open evals' }, { key: 'OpenReports', label: 'Open reports' }]} />
    </section>
  );
}
