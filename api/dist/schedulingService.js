"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.currentBoard = currentBoard;
exports.buildScheduleSummary = buildScheduleSummary;
exports.sharePointSummaryPath = sharePointSummaryPath;
exports.loadStaffWorkspaces = loadStaffWorkspaces;
exports.hasScheduleData = hasScheduleData;
exports.seedDashboardSchedule = seedDashboardSchedule;
exports.openingsFromDashboard = openingsFromDashboard;
exports.availabilityForWindow = availabilityForWindow;
exports.upcomingSpotsFromWorkspaces = upcomingSpotsFromWorkspaces;
const storage_blob_1 = require("@azure/storage-blob");
const config_1 = require("./config");
const graphClient_1 = require("./graphClient");
const sharepointService_1 = require("./sharepointService");
/**
 * Scheduling source of truth: the Emme Dashboard staff scheduling blobs
 * (schedules/by-email/*.json), the same store Schedule & Caseload already uses.
 *
 * This module projects weekly boards onto calendar dates. Slot notes and the
 * client list are PHI and are never copied into the availability payload.
 *
 * The SharePoint copy is one Excel workbook per provider, written when that
 * provider saves in Schedule & Caseload:
 *   /EMME/LEADERSHIP TEAM/EMME Processes/Referral Process/Provider Schedules/<Name>/
 * The admin dashboard reads those workbooks. It does not embed Excel.
 */
const TIME_ZONE = 'America/Denver';
const OPEN_WEEKS = {
    'open 4x': [1, 2, 3, 4],
    'open 3x (1,2,3)': [1, 2, 3],
    'open 3x (2,3,4)': [2, 3, 4],
    'open 3x (1,3,4)': [1, 3, 4],
    'open 2x (1&3)': [1, 3],
    'open 2x (2&4)': [2, 4],
    'open 1x (1)': [1],
    'open 1x (2)': [2],
    'open 1x (3)': [3],
    'open 1x (4)': [4],
};
function denverToday() {
    return new Intl.DateTimeFormat('en-CA', {
        timeZone: TIME_ZONE,
        year: 'numeric',
        month: '2-digit',
        day: '2-digit',
    }).format(new Date());
}
function addDays(iso, days) {
    const parts = iso.split('-').map(Number);
    const dt = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
    dt.setUTCDate(dt.getUTCDate() + days);
    return dt.toISOString().slice(0, 10);
}
function weekdayName(iso) {
    const parts = iso.split('-').map(Number);
    const dt = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
    return ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][dt.getUTCDay()];
}
function weekOfMonth(iso) {
    return Math.ceil(Number(iso.slice(8, 10)) / 7);
}
function sameDay(slotDay, weekday) {
    const a = String(slotDay || '').trim().toLowerCase();
    const b = weekday.toLowerCase();
    if (!a)
        return false;
    return a === b || b.indexOf(a.slice(0, 3)) === 0;
}
function currentBoard(boards) {
    const list = boards || [];
    const named = list.find(function (board) { return /current/i.test(String(board.name || '')); });
    if (named)
        return named;
    const usable = list.find(function (board) { return !/not in regular/i.test(String(board.name || '')); });
    return usable || list[0] || null;
}
function classify(status) {
    const key = status.trim().toLowerCase();
    if (!key)
        return 'ignore';
    if (OPEN_WEEKS[key])
        return 'open';
    if (key === 'full')
        return 'full';
    if (key === 'scheduling in progress')
        return 'progress';
    if (key === 'lunch' || key === 'lunch/paperwork' || key === 'makeup')
        return 'ignore';
    if (key === 'not open')
        return 'closed';
    return 'ignore';
}
/**
 * Builds the schedule summary object Power Automate should save to SharePoint.
 * `workspace` is read only long enough to project statuses. Notes are ignored.
 */
function buildScheduleSummary(options) {
    const asOf = options.asOf || denverToday();
    const board = currentBoard(options.workspace.boards);
    const openings = [];
    const inProgress = [];
    const counts = { open: 0, full: 0, inProgress: 0, notOpen: 0 };
    for (let offset = 0; offset < options.windowDays; offset++) {
        const date = addDays(asOf, offset);
        const weekday = weekdayName(date);
        const week = weekOfMonth(date);
        const day = ((board && board.days) || []).find(function (item) { return sameDay(String(item.name || ''), weekday); });
        ((day && day.slots) || []).forEach(function (slot) {
            const status = String(slot.status || '');
            const kind = classify(status);
            if (kind === 'ignore')
                return;
            const row = { date, day: weekday, time: String(slot.time || ''), status };
            if (kind === 'open') {
                const weeks = OPEN_WEEKS[status.trim().toLowerCase()] || [];
                if (weeks.indexOf(week) === -1)
                    return;
                openings.push(row);
                counts.open += 1;
            }
            else if (kind === 'full') {
                counts.full += 1;
            }
            else if (kind === 'progress') {
                inProgress.push(row);
                counts.inProgress += 1;
            }
            else if (kind === 'closed') {
                counts.notOpen += 1;
            }
        });
    }
    return {
        staffName: options.staffName,
        staffEmail: options.staffEmail,
        asOf,
        windowDays: options.windowDays,
        generatedAt: options.generatedAt || new Date().toISOString(),
        timeZone: TIME_ZONE,
        source: 'emme-scheduling-db',
        boardName: String((board && board.name) || ''),
        openings,
        inProgress,
        counts,
    };
}
function sharePointSummaryPath(staffName, _asOf) {
    const folder = (0, sharepointService_1.employeeFolderName)(staffName);
    const first = folder.split(' ')[0] || folder;
    return '/EMME/LEADERSHIP TEAM/EMME Processes/Referral Process/Provider Schedules/' + folder + '/' + first + ' Schedule.xlsx';
}
function streamToString(readable) {
    return new Promise(function (resolve, reject) {
        if (!readable) {
            resolve('');
            return;
        }
        const chunks = [];
        readable.on('data', function (data) { chunks.push(Buffer.isBuffer(data) ? data : Buffer.from(data)); });
        readable.on('end', function () { resolve(Buffer.concat(chunks).toString('utf8')); });
        readable.on('error', reject);
    });
}
async function readBlobJson(blob) {
    const download = await blob.download();
    const text = await streamToString(download.readableStreamBody);
    try {
        const parsed = JSON.parse(text);
        if (!parsed || typeof parsed !== 'object')
            return null;
        return parsed;
    }
    catch (_) {
        return null;
    }
}
async function loadStaffWorkspaces() {
    const cfg = (0, config_1.getConfig)();
    if (!cfg.storageConnection)
        return { configured: false, workspaces: [] };
    const service = storage_blob_1.BlobServiceClient.fromConnectionString(cfg.storageConnection);
    const container = service.getContainerClient(cfg.storageContainer);
    if (!(await container.exists()))
        return { configured: true, workspaces: [] };
    const byEmail = new Map();
    for await (const item of container.listBlobsFlat({ prefix: 'schedules/', includeMetadata: true })) {
        if (item.name.indexOf('/shares/') !== -1)
            continue;
        if ((item.properties.contentLength || 0) > 8 * 1024 * 1024)
            continue;
        const blob = container.getBlockBlobClient(item.name);
        const workspace = await readBlobJson(blob);
        if (!workspace)
            continue;
        const metaOwner = String((item.metadata && (item.metadata.owner || item.metadata.Owner)) || '').toLowerCase();
        const email = String(workspace.ownerEmail || metaOwner || '').trim().toLowerCase();
        if (!email || email.indexOf('@') === -1)
            continue;
        const preferred = item.name.indexOf('schedules/by-email/') === 0;
        const existing = byEmail.get(email);
        if (existing && existing.preferred && !preferred)
            continue;
        byEmail.set(email, {
            email,
            updatedAt: String(workspace.updatedAt || ''),
            workspace,
            preferred,
        });
    }
    return {
        configured: true,
        workspaces: Array.from(byEmail.values()).map(function (row) {
            return { email: row.email, updatedAt: row.updatedAt, workspace: row.workspace };
        }),
    };
}
/** True when the schedule has any appointment slot or any client in it. */
function hasScheduleData(workspace) {
    if (!workspace)
        return false;
    if ((workspace.clients || []).length)
        return true;
    return (workspace.boards || []).some(function (board) {
        return (board.days || []).some(function (day) { return (day.slots || []).length > 0; });
    });
}
/**
 * Gives a provider the standard schedule on the dashboard, but only when theirs is empty or missing.
 * Returns true when it was written, false when the provider already has a schedule (which is never replaced).
 */
async function seedDashboardSchedule(email, workspace) {
    const cfg = (0, config_1.getConfig)();
    if (!cfg.storageConnection)
        return false;
    const staffEmail = String(email || '').trim().toLowerCase();
    const container = storage_blob_1.BlobServiceClient.fromConnectionString(cfg.storageConnection).getContainerClient(cfg.storageContainer);
    await container.createIfNotExists();
    const key = staffEmail.replace(/[^a-z0-9._-]/g, '_').slice(0, 120) || 'user';
    const blob = container.getBlockBlobClient('schedules/by-email/' + key + '.json');
    if (await blob.exists()) {
        const current = await readBlobJson(blob);
        if (current && hasScheduleData(current))
            return false;
    }
    const now = new Date().toISOString();
    const payload = JSON.stringify(Object.assign({}, workspace, { version: 1, updatedAt: now, ownerEmail: staffEmail }));
    await blob.upload(payload, Buffer.byteLength(payload), {
        blobHTTPHeaders: { blobContentType: 'application/json' },
        metadata: { updatedat: now, owner: staffEmail.replace(/[^a-z0-9@._+-]/g, '').slice(0, 180) },
    });
    return true;
}
const DAY_NUMBER = { monday: 1, tuesday: 2, wednesday: 3, thursday: 4, friday: 5, saturday: 6, sunday: 7 };
/**
 * Every provider's open slots, read straight from the schedules saved on the dashboard (not from SharePoint).
 * Each row is a weekly slot, such as Tuesday 10:00 AM "Open 3x (1,2,3)". Notes and client names are never included.
 */
async function openingsFromDashboard() {
    const loaded = await loadStaffWorkspaces();
    if (!loaded.configured)
        return { configured: false, staff: [] };
    const staff = [];
    for (let i = 0; i < loaded.workspaces.length; i++) {
        const row = loaded.workspaces[i];
        const board = currentBoard(row.workspace.boards);
        const openings = [];
        ((board && board.days) || []).forEach(function (day) {
            const dayName = String(day.name || '').trim();
            ((day && day.slots) || []).forEach(function (slot) {
                const status = String(slot.status || '').trim();
                if (classify(status) !== 'open')
                    return;
                openings.push({ day: dayName, time: String(slot.time || ''), status, order: DAY_NUMBER[dayName.toLowerCase()] || 9 });
            });
        });
        if (!openings.length && !((board && board.days) || []).length)
            continue;
        openings.sort(function (a, b) { return a.order - b.order; });
        const staffName = (0, graphClient_1.graphIsConfigured)() ? await (0, graphClient_1.getUserDisplayName)(row.email) : row.email;
        staff.push({
            employee: staffName,
            email: row.email,
            fileName: '',
            path: row.email,
            summary: {
                openings: openings.map(function (o) { return { day: o.day, time: o.time, status: o.status }; }),
                counts: { open: openings.length },
            },
        });
    }
    staff.sort(function (a, b) { return a.employee.localeCompare(b.employee); });
    return { configured: true, staff };
}
async function availabilityForWindow(windowDays) {
    const loaded = await loadStaffWorkspaces();
    const asOf = denverToday();
    const generatedAt = new Date().toISOString();
    if (!loaded.configured) {
        return { configured: false, asOf, windowDays, generatedAt, timeZone: TIME_ZONE, staff: [] };
    }
    const staff = [];
    for (let i = 0; i < loaded.workspaces.length; i++) {
        const row = loaded.workspaces[i];
        const staffName = (0, graphClient_1.graphIsConfigured)() ? await (0, graphClient_1.getUserDisplayName)(row.email) : row.email;
        const summary = buildScheduleSummary({
            staffName,
            staffEmail: row.email,
            workspace: row.workspace,
            windowDays,
            asOf,
            generatedAt,
        });
        staff.push({
            staffEmail: row.email,
            staffName,
            updatedAt: row.updatedAt,
            boardName: summary.boardName,
            sharePointPath: sharePointSummaryPath(staffName, asOf),
            summary,
        });
    }
    staff.sort(function (a, b) { return a.staffName.localeCompare(b.staffName); });
    return { configured: true, asOf, windowDays, generatedAt, timeZone: TIME_ZONE, staff };
}
function parseLooseDate(value) {
    const text = String(value || '').trim();
    const iso = text.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (iso)
        return new Date(Date.UTC(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3])));
    const us = text.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
    if (!us)
        return null;
    let year = Number(us[3]);
    if (year < 100)
        year += 2000;
    const month = Number(us[1]);
    const day = Number(us[2]);
    if (month < 1 || month > 12 || day < 1 || day > 31)
        return null;
    return new Date(Date.UTC(year, month - 1, day));
}
function formatLooseDate(value) {
    if (!value || Number.isNaN(value.getTime()))
        return '';
    const month = String(value.getUTCMonth() + 1).padStart(2, '0');
    const day = String(value.getUTCDate()).padStart(2, '0');
    return month + '/' + day + '/' + value.getUTCFullYear();
}
function turnsThree(dob) {
    const date = parseLooseDate(dob);
    if (!date)
        return null;
    date.setUTCFullYear(date.getUTCFullYear() + 3);
    return date;
}
function isoFromDate(value) {
    return value.toISOString().slice(0, 10);
}
/**
 * Clients whose third birthday or PAR end falls in the next N days.
 * Those dates free the linked schedule slot for referrals.
 */
async function upcomingSpotsFromWorkspaces(windowDays = 30) {
    const loaded = await loadStaffWorkspaces();
    const asOf = denverToday();
    const end = addDays(asOf, Math.max(1, windowDays));
    const spots = [];
    if (!loaded.configured)
        return { asOf, windowDays, spots: [], parExpiring: [] };
    for (let i = 0; i < loaded.workspaces.length; i++) {
        const row = loaded.workspaces[i];
        const staffEmail = row.email;
        const staffName = (0, graphClient_1.graphIsConfigured)() ? await (0, graphClient_1.getUserDisplayName)(staffEmail) : staffEmail;
        const board = currentBoard(row.workspace.boards);
        const clients = row.workspace.clients || [];
        clients.forEach(function (client) {
            const name = String(client.name || '').trim();
            if (!name)
                return;
            const third = turnsThree(String(client.dob || ''));
            const par = parseLooseDate(String(client.parExpires || ''));
            const candidates = [];
            if (third)
                candidates.push({ date: third, reason: 'Third birthday' });
            if (par)
                candidates.push({ date: par, reason: 'PAR expiration' });
            if (!candidates.length)
                return;
            candidates.sort(function (a, b) { return a.date.getTime() - b.date.getTime(); });
            const chosen = candidates[0];
            const opensIso = isoFromDate(chosen.date);
            if (opensIso < asOf || opensIso > end)
                return;
            let reason = chosen.reason;
            if (third && par && isoFromDate(third) === isoFromDate(par))
                reason = 'Third birthday or PAR';
            let day = '';
            let time = '';
            ((board && board.days) || []).forEach(function (boardDay) {
                ((boardDay.slots) || []).forEach(function (slot) {
                    if (day)
                        return;
                    const notes = String(slot.notes || '').toLowerCase();
                    if (notes && notes.indexOf(name.toLowerCase()) !== -1) {
                        day = String(boardDay.name || '');
                        time = String(slot.time || '');
                    }
                });
            });
            spots.push({
                staffName,
                staffEmail,
                client: name,
                day,
                time,
                reason,
                opensOn: formatLooseDate(chosen.date),
                thirdBirthday: formatLooseDate(third),
                parExpires: formatLooseDate(par),
            });
        });
    }
    spots.sort(function (a, b) {
        return a.opensOn.localeCompare(b.opensOn) || a.staffName.localeCompare(b.staffName);
    });
    const parExpiring = spots.filter(function (row) {
        return row.reason === 'PAR expiration' || row.reason === 'Third birthday or PAR';
    });
    return { asOf, windowDays, spots, parExpiring };
}
