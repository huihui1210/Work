import { bitable, FieldType } from '@lark-base-open/js-sdk';
import type { IGridView, IRecord } from '@lark-base-open/js-sdk';

/** 批量读取记录的批次大小（接口单次上限 1000） */
const CHUNK_SIZE = 500;

export class ExportError extends Error {
  code: string;

  constructor(code: string) {
    super(code);
    this.code = code;
  }
}

/** 动态导入失败重试：插件刚更新或网络抖动时按需加载的模块可能偶发拉取失败 */
export async function importWithRetry<T>(loader: () => Promise<T>, attempts = 3): Promise<T> {
  let lastError: unknown;
  for (let attempt = 1; attempt <= attempts; attempt += 1) {
    try {
      return await loader();
    } catch (error) {
      lastError = error;
      if (attempt < attempts) {
        await new Promise((resolve) => setTimeout(resolve, 400 * attempt));
      }
    }
  }
  throw lastError;
}

export interface ExportColumn {
  id: string;
  name: string;
  type: FieldType;
}

export interface ExportData {
  columns: ExportColumn[];
  rows: IRecord[];
  tableName: string;
  viewName: string;
  /** 读取失败被跳过的记录数（宿主对个别异常单元格序列化报错时逐条兜底） */
  failedRecordCount: number;
}

export interface SelectionInfo {
  /** 当前选中的记录数 */
  count: number;
  tableName: string;
  viewName: string;
  /** 当前视图是否支持读取多选记录（仅表格视图支持） */
  multiSelectSupported: boolean;
}

/**
 * 读取当前选中状态（用于面板上的实时提示）
 */
export async function getSelectionInfo(): Promise<SelectionInfo> {
  const selection = await bitable.base.getSelection();
  if (!selection.tableId || !selection.viewId) {
    throw new ExportError('NO_CONTEXT');
  }

  const table = await bitable.base.getTableById(selection.tableId);
  const view = await table.getViewById(selection.viewId);
  const gridView = view as unknown as IGridView;

  let count = 0;
  let multiSelectSupported = false;
  if (typeof gridView.getSelectedRecordIdList === 'function') {
    multiSelectSupported = true;
    const recordIds = await gridView.getSelectedRecordIdList();
    count = recordIds.length;
  } else if (selection.recordId) {
    count = 1;
  }

  const [tableName, viewName] = await Promise.all([table.getName(), view.getName()]);
  return { count, tableName, viewName, multiSelectSupported };
}

/**
 * 读取选中的记录及当前视图的可见列（按视图列顺序）
 */
export async function getSelectedData(): Promise<ExportData> {
  const selection = await bitable.base.getSelection();
  if (!selection.tableId || !selection.viewId) {
    throw new ExportError('NO_CONTEXT');
  }

  const table = await bitable.base.getTableById(selection.tableId);
  const view = await table.getViewById(selection.viewId);
  const gridView = view as unknown as IGridView;

  let recordIds: string[] = [];
  if (typeof gridView.getSelectedRecordIdList === 'function') {
    recordIds = await gridView.getSelectedRecordIdList();
  } else if (selection.recordId) {
    recordIds = [selection.recordId];
  }

  const [tableName, viewName, fieldMetas, visibleFieldIds] = await Promise.all([
    table.getName(),
    view.getName(),
    view.getFieldMetaList(),
    view.getVisibleFieldIdList(),
  ]);

  const visibleSet = new Set(visibleFieldIds);
  // 以视图表头字段为标准：可见字段全部先保留（含未命名的），取完记录后再按规则裁剪
  const columns: ExportColumn[] = fieldMetas
    .filter((field) => visibleSet.has(field.id))
    .map((field) => ({ id: field.id, name: field.name, type: field.type }));

  const rows: IRecord[] = [];
  let failedRecordCount = 0;
  for (let i = 0; i < recordIds.length; i += CHUNK_SIZE) {
    const chunkIds = recordIds.slice(i, i + CHUNK_SIZE);
    let values: Awaited<ReturnType<typeof table.getRecordsByIds>>;
    try {
      values = await table.getRecordsByIds(chunkIds);
    } catch {
      // 宿主对个别异常单元格序列化时会整批报错：逐条兜底，跳过读取失败的记录
      for (const recordId of chunkIds) {
        try {
          const single = await table.getRecordsByIds([recordId]);
          rows.push({ recordId, fields: single[0]?.fields ?? {} });
        } catch {
          failedRecordCount += 1;
        }
      }
      continue;
    }
    values.forEach((value, index) => {
      rows.push({ recordId: chunkIds[index], fields: value.fields });
    });
  }

  // 按表头标准裁剪数据矩阵：
  // 有表头名称的列无条件保留（无论有无数据）；仅剔除「无表头且无内容」的空白列
  const cleanHeader = (name: string) =>
    name.replace(/[\s\u200B-\u200F\u2028-\u202E\u2060-\u206F\uFEFF]/g, '');
  const hasContent = (raw: unknown) =>
    raw !== null &&
    raw !== undefined &&
    raw !== '' &&
    !(Array.isArray(raw) && raw.length === 0);
  const finalColumns = columns.filter((col) => {
    if (cleanHeader(col.name).length > 0) return true;
    return rows.some((record) => hasContent(record.fields[col.id]));
  });

  return { columns: finalColumns, rows, tableName, viewName, failedRecordCount };
}

export interface ViewOption {
  id: string;
  name: string;
  tableId: string;
  tableName: string;
}

export interface ViewPickerData {
  views: ViewOption[];
}

/**
 * 列出当前 Base 下所有表的视图（供自动同步选择）
 * 不依赖用户当前停留在哪张表，切换到别的表后已选视图仍然有效
 */
export async function getViewOptions(): Promise<ViewPickerData> {
  const tables = await bitable.base.getTableMetaList();
  const groups = await Promise.all(
    tables.map(async (t) => {
      try {
        const table = await bitable.base.getTableById(t.id);
        const views = await table.getViewMetaList();
        return views.map((v) => ({
          id: v.id,
          name: v.name,
          tableId: t.id,
          tableName: t.name,
        }));
      } catch {
        return [] as ViewOption[];
      }
    }),
  );
  return { views: groups.flat() };
}

/**
 * 读取当前表中指定视图的全部可见记录（按视图排序），用于自动同步
 * 与 getSelectedData 的区别：不依赖用户手动框选，直接跟随视图的筛选/排序
 */
export async function getViewData(viewId: string, tableId?: string | null): Promise<ExportData> {
  let tid = tableId ?? null;
  if (!tid) {
    const selection = await bitable.base.getSelection();
    if (!selection.tableId) {
      throw new ExportError('NO_CONTEXT');
    }
    tid = selection.tableId;
  }

  const table = await bitable.base.getTableById(tid);
  const view = await table.getViewById(viewId);
  const gridView = view as unknown as IGridView;

  let recordIds: string[] = [];
  if (typeof gridView.getVisibleRecordIdList === 'function') {
    const ids = await gridView.getVisibleRecordIdList();
    recordIds = ids.filter((id): id is string => typeof id === 'string' && id.length > 0);
  }

  const [tableName, viewName, fieldMetas, visibleFieldIds] = await Promise.all([
    table.getName(),
    view.getName(),
    view.getFieldMetaList(),
    view.getVisibleFieldIdList(),
  ]);

  const visibleSet = new Set(visibleFieldIds);
  const columns: ExportColumn[] = fieldMetas
    .filter((field) => visibleSet.has(field.id))
    .map((field) => ({ id: field.id, name: field.name, type: field.type }));

  const rows: IRecord[] = [];
  let failedRecordCount = 0;
  for (let i = 0; i < recordIds.length; i += CHUNK_SIZE) {
    const chunkIds = recordIds.slice(i, i + CHUNK_SIZE);
    let values: Awaited<ReturnType<typeof table.getRecordsByIds>>;
    try {
      values = await table.getRecordsByIds(chunkIds);
    } catch {
      for (const recordId of chunkIds) {
        try {
          const single = await table.getRecordsByIds([recordId]);
          rows.push({ recordId, fields: single[0]?.fields ?? {} });
        } catch {
          failedRecordCount += 1;
        }
      }
      continue;
    }
    values.forEach((value, index) => {
      rows.push({ recordId: chunkIds[index], fields: value.fields });
    });
  }

  const cleanHeader = (name: string) =>
    name.replace(/[\s\u200B-\u200F\u2028-\u202E\u2060-\u206F\uFEFF]/g, '');
  const hasContent = (raw: unknown) =>
    raw !== null &&
    raw !== undefined &&
    raw !== '' &&
    !(Array.isArray(raw) && raw.length === 0);
  const finalColumns = columns.filter((col) => {
    if (cleanHeader(col.name).length > 0) return true;
    return rows.some((record) => hasContent(record.fields[col.id]));
  });

  return { columns: finalColumns, rows, tableName, viewName, failedRecordCount };
}

export interface TableViewsData {
  tableId: string;
  tableName: string;
  /** 每个视图一份数据（按视图在表中的顺序），无可见记录的视图已跳过 */
  sheets: ExportData[];
  /** 因无可见记录或读取失败被跳过的视图数 */
  skippedEmptyViews: number;
}

/**
 * 读取当前表的全部视图数据（整表分视图导出）：
 * 每个视图对应一个工作表，内容跟随该视图的筛选/排序与可见列
 */
export async function getCurrentTableViewsData(): Promise<TableViewsData> {
  const selection = await bitable.base.getSelection();
  if (!selection.tableId) {
    throw new ExportError('NO_CONTEXT');
  }
  const tableId = selection.tableId;
  const table = await bitable.base.getTableById(tableId);
  const [tableName, viewMetas] = await Promise.all([table.getName(), table.getViewMetaList()]);

  const sheets: ExportData[] = [];
  let skippedEmptyViews = 0;
  for (const meta of viewMetas) {
    try {
      const data = await getViewData(meta.id, tableId);
      if (data.rows.length === 0) {
        skippedEmptyViews += 1;
        continue;
      }
      sheets.push(data);
    } catch {
      // 单个视图读取失败（如非表格视图）时跳过，不影响其余视图导出
      skippedEmptyViews += 1;
    }
  }
  return { tableId, tableName, sheets, skippedEmptyViews };
}

interface RawAttachment {
  name: string;
  size: number;
  token: string;
}

export interface AttachmentInfo {
  name: string;
  url: string;
}

/** fieldId -> recordId -> 该单元格的附件信息 */
export type AttachmentMap = Record<string, Record<string, AttachmentInfo[]>>;

function extractAttachments(value: unknown): RawAttachment[] {
  if (!Array.isArray(value)) return [];
  return value.filter(
    (item): item is RawAttachment =>
      !!item &&
      typeof item === 'object' &&
      typeof (item as RawAttachment).token === 'string' &&
      typeof (item as RawAttachment).size === 'number',
  );
}

/**
 * 收集所有附件单元格的可下载 URL（用于 Excel 内嵌图片）。
 * urlCache 用于多视图导出时跨工作表复用同一单元格的取 URL 结果。
 */
export async function getAttachmentMap(
  columns: ExportColumn[],
  rows: IRecord[],
  tableId?: string,
  urlCache?: Map<string, string[]>,
): Promise<AttachmentMap> {
  const attachmentColumns = columns.filter((col) => col.type === FieldType.Attachment);
  if (attachmentColumns.length === 0 || rows.length === 0) return {};

  const tid = tableId ?? (await bitable.base.getSelection()).tableId;
  if (!tid) return {};
  const table = await bitable.base.getTableById(tid);

  const result: AttachmentMap = {};
  for (const col of attachmentColumns) {
    const perRecord: Record<string, AttachmentInfo[]> = {};
    for (const record of rows) {
      const attachments = extractAttachments(record.fields[col.id]);
      if (attachments.length === 0) continue;
      const cacheKey = `${col.id}:${record.recordId}`;
      try {
        let urls = urlCache?.get(cacheKey);
        if (!urls) {
          urls = await table.getCellAttachmentUrls(
            attachments.map((item) => item.token),
            col.id,
            record.recordId,
          );
          urlCache?.set(cacheKey, urls);
        }
        perRecord[record.recordId] = urls.map((url, index) => ({
          name: attachments[index]?.name ?? `图片${index + 1}`,
          url,
        }));
      } catch {
        // 单格取 URL 失败时忽略，导出时该格降级为文件名文本
      }
    }
    result[col.id] = perRecord;
  }
  return result;
}

const SEGMENT_TYPES = new Set(['text', 'url', 'mention']);
const DATE_FIELD_TYPES = new Set<FieldType>([
  FieldType.DateTime,
  FieldType.CreatedTime,
  FieldType.ModifiedTime,
]);

/**
 * 将单元格的值转换为可读文本（用于 CSV / Excel / 剪贴板）
 */
export function cellToText(value: unknown, type: FieldType): string {
  if (value === null || value === undefined) return '';

  if (typeof value === 'boolean') return value ? '是' : '否';

  if (typeof value === 'number') {
    if (DATE_FIELD_TYPES.has(type)) return formatDate(value);
    return String(value);
  }

  if (typeof value === 'string') return value;

  if (Array.isArray(value)) return stringifyArray(value, type);

  return stringifyObject(value);
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null;
}

function asRecordArray(arr: unknown[]): Record<string, unknown>[] | null {
  return arr.every(isRecord) ? (arr as Record<string, unknown>[]) : null;
}

function stringifyArray(arr: unknown[], type: FieldType): string {
  if (arr.length === 0) return '';

  const records = asRecordArray(arr);
  if (records) {
    // 多行文本 / 超链接字段：文本片段数组
    if (records.every((item) => SEGMENT_TYPES.has(String(item.type)))) {
      return records
        .map((item) => {
          if (item.type === 'url') {
            const text = String(item.text ?? '');
            const link = String(item.link ?? '');
            return text && link && text !== link ? `${text} ${link}` : text || link;
          }
          return String(item.text ?? '');
        })
        .join('');
    }

    // 附件：名称列表
    if (records.every((item) => 'token' in item && 'size' in item)) {
      return records.map((item) => String(item.name ?? '')).filter(Boolean).join(', ');
    }

    // 多选：选项文本列表
    if (records.every((item) => 'text' in item && 'id' in item && !('recordIds' in item))) {
      return records.map((item) => String(item.text ?? '')).filter(Boolean).join(', ');
    }

    // 人员
    if (records.every((item) => 'email' in item || 'enName' in item)) {
      return records.map((item) => String(item.name ?? '')).filter(Boolean).join(', ');
    }

    // 群组
    if (records.every((item) => 'avatarUrl' in item)) {
      return records.map((item) => String(item.name ?? '')).filter(Boolean).join(', ');
    }
  }

  // 公式 / 查找引用等：递归展开
  return arr.map((item) => cellToText(item, type)).filter(Boolean).join(', ');
}

function stringifyObject(obj: unknown): string {
  if (!isRecord(obj)) return String(obj ?? '');

  // 自动编号 { value, status }
  if ('value' in obj && 'status' in obj) return String(obj.value ?? '');

  // 关联记录 { text, recordIds, tableId }
  if ('recordIds' in obj && 'tableId' in obj) return String(obj.text ?? '');

  // 单选 { id, text }
  if ('text' in obj && 'id' in obj) return String(obj.text ?? '');

  // 地理位置
  if ('fullAddress' in obj || 'location' in obj) {
    return String(obj.fullAddress || obj.name || obj.location || '');
  }

  // 文本片段作为单值出现
  if (SEGMENT_TYPES.has(String(obj.type))) {
    return String(obj.text ?? obj.link ?? '');
  }

  // 其它对象兜底
  if ('text' in obj) return String(obj.text);
  if ('name' in obj) return String(obj.name);
  return '';
}

function pad2(value: number): string {
  return String(value).padStart(2, '0');
}

function formatDate(ms: number): string {
  const date = new Date(ms);
  const datePart = `${date.getFullYear()}-${pad2(date.getMonth() + 1)}-${pad2(date.getDate())}`;
  if (date.getHours() || date.getMinutes() || date.getSeconds()) {
    return `${datePart} ${pad2(date.getHours())}:${pad2(date.getMinutes())}`;
  }
  return datePart;
}
