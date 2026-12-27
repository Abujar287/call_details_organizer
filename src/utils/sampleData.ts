import { DatasetMeta } from '../types/schema';

export function buildSamplePayload(): { meta: DatasetMeta; headers: string[]; rows: string[][] } {
  const headers = [
    'Universal_Date_time',
    'Hour',
    'Date',
    'MSISDN',
    'Status',
    'Campaign ID',
    'Agent Id',
    'Agent Name',
    'Talktime_In_Sec',
    'Wrap-up Description',
    'talktime_mapping',
    'Time_Period',
    'Talk Time (H:i:s)',
    'Lead_Status',
    'Final',
  ];

  // Rows include Talktime_In_Sec = 0 (Dial Only), Status = "-" (Dial Only), Talktime > 0 with null Wrap-up (Wrap-up Missing), Hour mismatches, and Date mismatches.
  const rows: string[][] = [
    ['2026-01-14 02:15:10', '2', '2026-01-14', '1711223344', 'ANSWERED', 'CAMP_01', '101', 'Rakib Hasan', '145', 'Interested', '2-3 min', '', '00:02:25', 'Hot', 'Qualified'],
    ['2026-01-14 06:42:05', '6', '2026-01-15', '1811223355', '-', 'CAMP_01', '102', 'Nadia Islam', '0', 'No Answer', '0 sec', '', '00:00:00', 'New', 'Retry'],
    ['2026-01-15 10:18:33', '11', '2026-01-15', '1911223366', 'ANSWERED', 'CAMP_02', '103', 'Tariq Ahmed', '64', '', '1-2 min', '', '00:01:04', 'Warm', 'Follow Up'],
    ['2026-01-15 13:05:44', '13', '2026-01-15', '1611223377', 'ANSWERED', 'CAMP_02', '104', 'Sadia Afrin', '312', 'Sale Closed', '5+ min', '', '00:05:12', 'Closed', 'Success'],
    ['2026-01-16 16:50:12', '16', '2026-01-16', '1511223388', '-', 'CAMP_03', '105', 'Imran Khan', '0', '', '0 sec', '', '00:00:00', 'Open', 'Retry'],
    ['2026-01-16 23:52:09', '23', '2026-01-17', '1411223399', 'ANSWERED', 'CAMP_03', '106', 'Farhana Akter', '95', 'Info Shared', '1-2 min', '', '00:01:35', 'Warm', 'Follow Up'],
    ['2026-01-17 22:10:00', '21', '2026-01-17', '1311223300', 'ANSWERED', 'CAMP_04', '107', 'Mahmud Karim', '210', 'null', '3-5 min', '', '00:03:30', 'Hot', 'Qualified'],
    ['2026-01-17 08:30:00', '8', '2026-01-17', '1722334477', 'ANSWERED', 'CAMP_04', '108', 'Jannat Ara', '18', 'Short Call', '<1 min', '', '00:00:18', 'Cold', 'Drop'],
    ['2026-01-18 14:40:19', '14', '2026-01-18', '1822334488', 'FAILED', 'CAMP_05', '109', 'Arif Billah', '0', 'Unreachable', '0 sec', '', '00:00:00', 'Invalid', 'Dial Only'],
    ['2026-01-18 17:05:54', '17', '2026-01-18', '1922334499', 'ANSWERED', 'CAMP_05', '110', 'Lamia Chowdhury', '480', 'Sale Closed', '5+ min', '', '00:08:00', 'Closed', 'Success'],
  ];

  const meta: DatasetMeta = {
    fileName: 'call_raw_sample.csv',
    fileSize: 18432,
    fileExt: 'csv',
    sheetNames: ['CSV'],
    sheetSummaries: [{ name: 'CSV', rowCount: rows.length, colCount: headers.length }],
    activeSheet: 'CSV',
    headers,
    rowCount: rows.length,
    hasBom: false,
  };

  return { meta, headers, rows };
}
