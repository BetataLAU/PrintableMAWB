import { mkdir, readFile, readdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { auditLot, type LotAudit } from '../src/shared/audit';
import type { LotRecord } from '../src/server/storage';

const DATA_DIR = process.env.DATA_DIR ?? join(process.cwd(), 'data');
const REPORT_DIR = join(process.cwd(), 'reports');
/** Bases the shop needs; anything missing is listed in the report. */
const EXPECTED_BASES = ['CNEE_ORANGE', 'SHIPPER_ORIGINAL3', 'PLAIN'];

interface Environment {
  bases: string[];
  missingBases: string[];
  notes: string[];
}

function isoNow(): string {
  const now = new Date();
  const pad = (value: number): string => String(value).padStart(2, '0');
  return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())} ${pad(now.getHours())}:${pad(now.getMinutes())}`;
}

async function listLotIds(): Promise<string[]> {
  const entries = await readdir(join(DATA_DIR, 'lots'), { withFileTypes: true }).catch(() => []);
  return entries.filter((entry) => entry.isDirectory()).map((entry) => entry.name);
}

async function readLotFile(id: string): Promise<LotRecord> {
  return JSON.parse(await readFile(join(DATA_DIR, 'lots', id, 'lot.json'), 'utf8')) as LotRecord;
}

/** Picks the most recently updated LOT when no id is supplied. */
async function resolveLotId(argument: string | undefined): Promise<string> {
  if (argument) return argument;
  const ids = await listLotIds();
  if (ids.length === 0) throw new Error('data/lots 沒有任何 LOT，請先匯入航班計劃表');
  const lots = await Promise.all(ids.map((id) => readLotFile(id).catch(() => null)));
  const newest = lots
    .filter((lot): lot is LotRecord => lot !== null)
    .sort((a, b) => b.updatedAt.localeCompare(a.updatedAt))[0];
  if (!newest) throw new Error('找不到可讀取的 LOT');
  return newest.id;
}

async function listBases(): Promise<string[]> {
  const files = await readdir(join(DATA_DIR, 'bases')).catch(() => [] as string[]);
  return files
    .filter((file) => file.toLowerCase().endsWith('.pdf'))
    .map((file) => file.replace(/\.pdf$/iu, ''))
    .sort();
}

function checkEnvironment(lot: LotRecord, bases: string[], audit: LotAudit): Environment {
  const notes: string[] = [];
  if (!lot.source.listing) {
    notes.push('這個 LOT 沒有上傳 HC HIN LISTING，所有 MAWB 都沒有 ULD／LISTING 件數與重量。');
  } else if (audit.totals.withListing === 0) {
    notes.push(
      `已上傳 LISTING「${lot.source.listing}」，但 0 張 MAWB 對到；可能是月份／航班不符或尚未入 LISTING。`,
    );
  }
  const available = new Set(bases);
  for (const mawb of audit.mawbs) {
    const revisions = lot.revisions[mawb.digits] ?? [];
    const revision = revisions[revisions.length - 1];
    if (revision && !available.has(revision.base)) {
      notes.push(`MAWB ${mawb.mawb} 的版本使用不存在的底圖 ${revision.base}。`);
    }
  }
  return {
    bases,
    missingBases: EXPECTED_BASES.filter((id) => !available.has(id)),
    notes,
  };
}

function markdownCell(value: string): string {
  return value.replace(/\|/gu, '\\|').replace(/\n/gu, '<br>');
}

function renderSummary(audit: LotAudit): string[] {
  const { totals } = audit;
  return [
    '## 摘要',
    '',
    '| 項目 | 數量 |',
    '|---|---|',
    `| MAWB | ${totals.mawbs} |`,
    `| 有 LISTING | ${totals.withListing} |`,
    `| 有手動修改 | ${totals.withOverrides} |`,
    `| 已產生版本 | ${totals.generated} |`,
    `| 建置失敗 | ${totals.failed} |`,
    `| 有警告的 MAWB | ${totals.withWarnings} |`,
    `| 警告總數 | ${totals.warningCount} |`,
    '',
  ];
}

function renderEnvironment(lot: LotRecord, env: Environment): string[] {
  const lines = [
    '## 待補資料 / 環境',
    '',
    `- 航班計劃表：\`${lot.source.flightPlan}\``,
    `- HC HIN LISTING：${lot.source.listing ? `\`${lot.source.listing}\`` : '（未上傳）'}`,
    `- 可用底圖：${env.bases.length ? env.bases.map((id) => `\`${id}\``).join('、') : '（無）'}`,
  ];
  if (env.missingBases.length) {
    lines.push(`- [ ] 缺少底圖：${env.missingBases.map((id) => `\`${id}.pdf\``).join('、')}`);
  }
  for (const note of env.notes) lines.push(`- [ ] ${note}`);
  lines.push('');
  return lines;
}

function renderGroups(audit: LotAudit): string[] {
  if (audit.groups.length === 0) return ['## 警告彙總', '', '沒有任何警告。', ''];
  const lines = ['## 警告彙總', ''];
  audit.groups.forEach((group, index) => {
    lines.push(`### ${index + 1}. ${group.message}（${group.count} 張）`, '');
    lines.push(group.mawbs.join('、'), '');
  });
  return lines;
}

function renderRows(audit: LotAudit): string[] {
  const lines = [
    '## 逐張結果',
    '',
    '| # | MAWB | Dest | PCS | GW | LISTING | 版本 | 狀態 | 警告數 |',
    '|---|---|---|---|---|---|---|---|---|',
  ];
  audit.mawbs.forEach((mawb, index) => {
    const status = mawb.error ? '失敗' : mawb.warnings.length ? '警告' : '正常';
    const rev = mawb.rev ? `+${String(mawb.rev).padStart(3, '0')}` : '—';
    lines.push(
      `| ${index + 1} | ${markdownCell(mawb.mawb)} | ${mawb.destination} | ${mawb.pieces} | ${mawb.grossWeight} | ${mawb.hasListing ? '✓' : '—'} | ${rev} | ${status} | ${mawb.warnings.length} |`,
    );
  });
  lines.push('');
  return lines;
}

function renderMarkdown(lot: LotRecord, audit: LotAudit, env: Environment): string {
  return [
    `# ${audit.lot.label} — 檢查報告`,
    '',
    `> 產生時間：${isoNow()}（本機時間）`,
    `> LOT：\`${audit.lot.id}\` · ${audit.lot.flightNo} · ${audit.lot.flightDate}`,
    '',
    ...renderSummary(audit),
    ...renderEnvironment(lot, env),
    ...renderGroups(audit),
    ...renderRows(audit),
  ].join('\n');
}


function csvCell(value: string | number): string {
  const text = String(value);
  return /[",\n]/u.test(text) ? `"${text.replace(/"/gu, '""')}"` : text;
}

function renderCsv(audit: LotAudit): string {
  const lines = ['MAWB,DEST,PCS,GW,LISTING,REV,STATUS,WARNINGS'];
  for (const mawb of audit.mawbs) {
    const status = mawb.error ? '失敗' : mawb.warnings.length ? '警告' : '正常';
    const warnings = [mawb.error, ...mawb.warnings].filter(Boolean).join(' | ');
    lines.push(
      [
        mawb.mawb,
        mawb.destination,
        mawb.pieces,
        mawb.grossWeight,
        mawb.hasListing ? 'Y' : 'N',
        mawb.rev,
        status,
        warnings,
      ]
        .map(csvCell)
        .join(','),
    );
  }
  return `\uFEFF${lines.join('\n')}\n`;
}

async function main(): Promise<void> {
  const id = await resolveLotId(process.argv[2]);
  const lot = await readLotFile(id);
  const audit = auditLot(lot);
  const env = checkEnvironment(lot, await listBases(), audit);
  await mkdir(REPORT_DIR, { recursive: true });

  const markdownPath = join(REPORT_DIR, `${id}-audit.md`);
  const csvPath = join(REPORT_DIR, `${id}-audit.csv`);
  await writeFile(markdownPath, renderMarkdown(lot, audit, env), 'utf8');
  await writeFile(csvPath, renderCsv(audit), 'utf8');

  console.log(`LOT ${audit.lot.label}（${audit.lot.id}）`);
  console.log(
    `MAWB ${audit.totals.mawbs}｜LISTING ${audit.totals.withListing}｜手動修改 ${audit.totals.withOverrides}｜` +
      `已產生 ${audit.totals.generated}｜失敗 ${audit.totals.failed}｜` +
      `有警告 ${audit.totals.withWarnings}（${audit.totals.warningCount} 筆）`,
  );
  console.log('警告類型：');
  for (const group of audit.groups) console.log(`  ${group.count} × ${group.message}`);
  if (env.missingBases.length) {
    console.log(`缺少底圖：${env.missingBases.map((base) => `${base}.pdf`).join('、')}`);
  }
  for (const note of env.notes) console.log(`注意：${note}`);
  console.log(`報告：${markdownPath}`);
  console.log(`      ${csvPath}`);
}

main().catch((error: unknown) => {
  console.error(error instanceof Error ? error.message : error);
  process.exitCode = 1;
});

