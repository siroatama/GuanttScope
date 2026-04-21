import { Injectable } from '@angular/core';

import {
  type GuanttScopeTask,
  type GuanttScopeTaskType,
  type CsvParseError,
  type CsvParseResult,
} from '../models/guantt-scope.models';

/**
 * Lv 列の列番号情報です。
 */
interface CsvLevelColumnDefinition {
  /** 1 始まりのレベル番号です。 */
  readonly level: number;

  /** 列番号です。 */
  readonly index: number;
}

/**
 * CSV ヘッダー名と列番号の対応を保持する内部インタフェースです。
 */
interface CsvColumnIndexMap {
  id?: number;
  name?: number;
  start?: number;
  end?: number;
  progress?: number;
  dependencies?: number;
  customClass?: number;
  effort?: number;
  note?: number;
  assignee?: number;
  parentId?: number;
  sortOrder?: number;
  isExpanded?: number;
  type?: number;
  section?: number;
  levelColumns?: readonly CsvLevelColumnDefinition[];
}

/**
 * Lv 形式の 1 行から解決した階層情報です。
 */
interface ResolvedLevelPath {
  /** 現在行の階層パスです。 */
  readonly path: readonly string[];

  /** 祖先ノードを含む階層ノード ID 一覧です。 */
  readonly nodeIds: readonly string[];
}

/**
 * CSV テキストを解析し、ガントチャート表示用のデータへ変換するサービスです。
 */
@Injectable({ providedIn: 'root' })
export class GuanttScopeService {
  /** 標準形式で必須にする列の一覧です。 */
  private readonly requiredColumns = ['id', 'name', 'start', 'end'] as const;

  /** Lv 形式で必須にする列の一覧です。 */
  private readonly requiredColumnsForLevelHierarchy = ['id', 'start', 'end'] as const;

  /** 背景色の表示名や旧内部値を、現在の表示クラス値へ寄せるための対応表です。 */
  private readonly displayClassAliasMap: Readonly<Record<string, string>> = {
    '灰': 'color-slate',
    '青': 'color-blue',
    '水色': 'color-sky',
    '青緑': 'color-teal',
    '緑': 'color-green',
    '黄緑': 'color-lime',
    '黄': 'color-yellow',
    '黄土': 'color-amber',
    '橙': 'color-orange',
    '赤': 'color-red',
    '紅': 'color-rose',
    '紫': 'color-purple',
    'すみれ': 'color-violet',
    'phase-planning': 'color-blue',
    'phase-requirements': 'color-green',
    'phase-design': 'color-purple',
    'phase-build': 'color-teal',
    'phase-environment': 'color-sky',
    'phase-test': 'color-orange',
    'phase-deploy': 'color-red',
  };

  /**
   * CSV 文字列を解析して、ガントチャート用のタスク一覧を返します。
   *
   * @param csvText 解析対象の CSV 文字列
   * @returns 解析結果
   */
  public parse(csvText: string): CsvParseResult {
    // BOM と改行コードを正規化し、以降の解析を安定化させます。
    const normalizedText = this.normalizeText(csvText);

    // CSV を 2 次元配列へ分解します。
    const rows = this.parseRows(normalizedText);

    // 行が 1 件もない場合は即時にエラーを返します。
    if (rows.length === 0) {
      return {
        tasks: [],
        errors: [{ rowNumber: 1, message: 'CSV が空です。' }],
        warnings: [],
      };
    }

    // ヘッダー行を正規化し、列インデックスを解決します。
    const headerRow = rows[0].map((value) => this.normalizeHeader(value));
    const columnIndexMap = this.createColumnIndexMap(headerRow);
    const levelColumns = columnIndexMap.levelColumns ?? [];
    const usesLevelHierarchy = levelColumns.length > 0;

    // 必須列の不足を判定します。
    const missingColumns: string[] = (usesLevelHierarchy ? this.requiredColumnsForLevelHierarchy : this.requiredColumns)
      .filter((columnName) => columnIndexMap[columnName] === undefined)
      .map((columnName) => `${columnName}`);

    if (missingColumns.length > 0) {
      return {
        tasks: [],
        errors: [
          {
            rowNumber: 1,
            message: `必須列が不足しています: ${missingColumns.join(', ')}`,
          },
        ],
        warnings: [],
      };
    }

    if (usesLevelHierarchy) {
      return this.parseLevelHierarchyRows(rows, columnIndexMap);
    }

    const tasks: GuanttScopeTask[] = [];
    const errors: CsvParseError[] = [];

    // データ行を 1 行ずつ検証しながらタスクへ変換します。
    for (let rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
      const row = rows[rowIndex];

      // 空行は無視します。
      if (this.isEmptyRow(row)) {
        continue;
      }

      const rowNumber = rowIndex + 1;
      const task = this.toTask(row, rowNumber, columnIndexMap);

      // 変換結果がエラーなら収集し、正常ならタスク一覧へ追加します。
      if ('message' in task) {
        errors.push(task);
      } else {
        tasks.push(task);
      }
    }

    const warnings: string[] = [];

    // タスクが 1 件も取り込めない場合は補足メッセージを返します。
    if (tasks.length === 0 && errors.length === 0) {
      warnings.push('有効なデータ行が見つかりませんでした。');
    }

    return {
      tasks,
      errors,
      warnings,
    };
  }

  /**
   * Lv1〜LvN 形式の行を解析し、必要に応じて不足している親ノードを補完します。
   *
   * @param rows 解析対象行一覧
   * @param columnIndexMap 列インデックス対応表
   * @returns 解析結果
   */
  private parseLevelHierarchyRows(rows: readonly string[][], columnIndexMap: CsvColumnIndexMap): CsvParseResult {
    const tasks: GuanttScopeTask[] = [];
    const errors: CsvParseError[] = [];
    const warnings: string[] = [];
    const taskIndexById = new Map<string, number>();
    const syntheticTaskIds = new Set<string>();
    const taskIdByPathKey = new Map<string, string>();

    for (let rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
      const row = rows[rowIndex];

      if (this.isEmptyRow(row)) {
        continue;
      }

      const rowNumber = rowIndex + 1;
      const resolvedPath = this.resolveLevelPath(row, rowNumber, columnIndexMap);

      if ('message' in resolvedPath) {
        errors.push(resolvedPath);
        continue;
      }

      const resolvedName = resolvedPath.path[resolvedPath.path.length - 1] ?? this.getCell(row, columnIndexMap.name);
      const explicitId = this.getCell(row, columnIndexMap.id);
      const currentPathKey = this.buildLevelPathKey(resolvedPath.path);
      const fallbackId = resolvedPath.nodeIds[resolvedPath.nodeIds.length - 1] ?? this.buildLevelNodeId([resolvedName]);
      const resolvedId = explicitId || fallbackId;
      const resolvedParentId = resolvedPath.path.length > 1
        ? taskIdByPathKey.get(this.buildLevelPathKey(resolvedPath.path.slice(0, -1)))
          ?? resolvedPath.nodeIds[resolvedPath.nodeIds.length - 2]
        : undefined;

      const task = this.buildTaskFromResolvedFields({
        row,
        rowNumber,
        columnIndexMap,
        id: resolvedId,
        name: resolvedName,
        parentId: resolvedParentId,
      });

      if ('message' in task) {
        errors.push(task);
        continue;
      }

      // 祖先ノードが明示行として存在しない場合は、親タスクとして自動補完します。
      resolvedPath.path.slice(0, -1).forEach((_, pathIndex) => {
        const ancestorPath = resolvedPath.path.slice(0, pathIndex + 1);
        const ancestorPathKey = this.buildLevelPathKey(ancestorPath);
        const ancestorId = taskIdByPathKey.get(ancestorPathKey) ?? resolvedPath.nodeIds[pathIndex];

        if (!ancestorId || taskIndexById.has(ancestorId)) {
          return;
        }

        const parentAncestorPath = pathIndex > 0 ? resolvedPath.path.slice(0, pathIndex) : [];
        const syntheticTask = this.buildSyntheticParentTask(
          ancestorId,
          ancestorPath,
          task.start,
          task.end,
          parentAncestorPath.length > 0
            ? taskIdByPathKey.get(this.buildLevelPathKey(parentAncestorPath)) ?? resolvedPath.nodeIds[pathIndex - 1]
            : undefined,
        );

        taskIndexById.set(ancestorId, tasks.length);
        taskIdByPathKey.set(ancestorPathKey, ancestorId);
        syntheticTaskIds.add(ancestorId);
        tasks.push(syntheticTask);
      });

      const previousTaskId = taskIdByPathKey.get(currentPathKey);
      const existingTaskIndex = previousTaskId ? taskIndexById.get(previousTaskId) : taskIndexById.get(task.id);

      if (existingTaskIndex === undefined) {
        taskIndexById.set(task.id, tasks.length);
        taskIdByPathKey.set(currentPathKey, task.id);
        tasks.push(task);
      } else if (previousTaskId && syntheticTaskIds.has(previousTaskId)) {
        // 先に自動補完していた親ノードを、実データ行の内容で置き換えます。
        tasks[existingTaskIndex] = {
          ...tasks[existingTaskIndex],
          ...task,
        };

        if (previousTaskId !== task.id) {
          taskIndexById.delete(previousTaskId);
          syntheticTaskIds.delete(previousTaskId);
          taskIndexById.set(task.id, existingTaskIndex);
          tasks.forEach((existingTask, existingTaskIndexInList) => {
            const nextParentId = existingTask.parentId === previousTaskId ? task.id : existingTask.parentId;
            const nextDependencies = existingTask.dependencies
              ? existingTask.dependencies
                .split(',')
                .map((dependencyId) => dependencyId.trim())
                .filter((dependencyId) => dependencyId.length > 0)
                .map((dependencyId) => dependencyId === previousTaskId ? task.id : dependencyId)
                .join(',')
              : existingTask.dependencies;

            if (nextParentId === existingTask.parentId && nextDependencies === existingTask.dependencies) {
              return;
            }

            tasks[existingTaskIndexInList] = {
              ...existingTask,
              parentId: nextParentId,
              dependencies: nextDependencies,
            };
          });
        } else {
          syntheticTaskIds.delete(task.id);
        }

        taskIdByPathKey.set(currentPathKey, task.id);
      } else {
        warnings.push(`${rowNumber} 行目の階層パスが重複しているため、ID を「${resolvedId}」として取り込みました。`);
        taskIndexById.set(resolvedId, tasks.length);
        taskIdByPathKey.set(`${currentPathKey}__row${rowNumber}`, resolvedId);
        tasks.push({
          ...task,
          id: resolvedId,
        });
      }
    }

    if (tasks.length === 0 && errors.length === 0) {
      warnings.push('有効なデータ行が見つかりませんでした。');
    }

    return {
      tasks,
      errors,
      warnings,
    };
  }

  /**
   * Lv 列から階層パスを解決します。
   *
   * @param row 対象行
   * @param rowNumber 行番号
   * @param columnIndexMap 列インデックス対応表
   * @returns 階層パス、またはエラー情報
   */
  private resolveLevelPath(
    row: readonly string[],
    rowNumber: number,
    columnIndexMap: CsvColumnIndexMap,
  ): ResolvedLevelPath | CsvParseError {
    const levelColumns = [...(columnIndexMap.levelColumns ?? [])].sort((left, right) => left.level - right.level);
    const levelValues = levelColumns.map((column) => this.normalizeLevelCellValue(this.getCell([...row], column.index)));
    const lastFilledIndex = levelValues.reduce((currentMax, value, index) => value ? index : currentMax, -1);

    if (lastFilledIndex < 0) {
      const fallbackName = this.getCell([...row], columnIndexMap.name);

      if (!fallbackName) {
        return {
          rowNumber,
          message: 'Lv 列のいずれか、または name / タスク名 を入力してください。',
        };
      }

      return {
        path: [fallbackName],
        nodeIds: [this.buildLevelNodeId([fallbackName])],
      };
    }

    for (let index = 0; index <= lastFilledIndex; index += 1) {
      if (!levelValues[index]) {
        return {
          rowNumber,
          message: 'Lv 列は左詰めで入力してください。途中のレベルを空欄にできません。',
        };
      }
    }

    const path = levelValues.slice(0, lastFilledIndex + 1);

    return {
      path,
      nodeIds: path.map((_, index) => this.buildLevelNodeId(path.slice(0, index + 1))),
    };
  }

  /**
   * 自動補完した親タスクを構築します。
   *
   * @param id 親タスク ID
   * @param path 親タスク階層パス
   * @param start 子孫から引き継ぐ開始日
   * @param end 子孫から引き継ぐ終了日
   * @param parentId 上位親タスク ID
   * @returns 自動補完タスク
   */
  private buildSyntheticParentTask(
    id: string,
    path: readonly string[],
    start: string,
    end: string,
    parentId: string | undefined,
  ): GuanttScopeTask {
    return {
      id,
      name: path[path.length - 1] ?? id,
      start,
      end,
      progress: 0,
      parentId,
      isExpanded: true,
      type: 'task',
    };
  }

  /**
   * Lv 形式のパスから内部 ID を生成します。
   *
   * @param path 階層パス
   * @returns 生成した内部 ID
   */
  private buildLevelNodeId(path: readonly string[]): string {
    return `__lv__${path.map((segment) => this.encodeLevelNodeSegment(segment)).join('--')}`;
  }

  /**
   * Lv 形式の階層パスを、比較用の一意キーへ変換します。
   *
   * @param path 階層パス
   * @returns パス比較用キー
   */
  private buildLevelPathKey(path: readonly string[]): string {
    return path.join('');
  }

  /**
   * Lv 形式タスク ID 用に階層名を安全な 16 進文字列へ変換します。
   *
   * @param segment 階層名
   * @returns 16 進文字列
   */
  private encodeLevelNodeSegment(segment: string): string {
    return Array.from(new TextEncoder().encode(segment))
      .map((byte) => byte.toString(16).padStart(2, '0'))
      .join('');
  }

  /**
   * Lv 列セル値を正規化します。
   *
   * @param value 元セル値
   * @returns 正規化後セル値
   */
  private normalizeLevelCellValue(value: string): string {
    const trimmedValue = value.trim();

    if (!trimmedValue) {
      return '';
    }

    return /^[-‐‑–—ー－―─]+$/u.test(trimmedValue) ? '' : trimmedValue;
  }

  /**
   * BOM と改行コードを正規化します。
   *
   * @param value 生の CSV 文字列
   * @returns 正規化済み文字列
   */
  private normalizeText(value: string): string {
    // UTF-8 BOM を除去し、CRLF / CR を LF へ統一します。
    return value.replace(/^\uFEFF/, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  }

  /**
   * CSV 文字列を行・列の 2 次元配列へ変換します。
   * ダブルクォートおよび改行入りセルにも対応します。
   *
   * @param value CSV 文字列
   * @returns 2 次元配列
   */
  private parseRows(value: string): string[][] {
    const rows: string[][] = [];
    let currentRow: string[] = [];
    let currentCell = '';
    let inQuotes = false;

    // 文字単位で走査し、CSV ルールに従ってセルを切り出します。
    for (let index = 0; index < value.length; index += 1) {
      const currentChar = value[index];
      const nextChar = value[index + 1];

      if (currentChar === '"') {
        // 連続ダブルクォートはエスケープ文字として扱います。
        if (inQuotes && nextChar === '"') {
          currentCell += '"';
          index += 1;
          continue;
        }

        // それ以外のダブルクォートは引用状態の切り替えです。
        inQuotes = !inQuotes;
        continue;
      }

      // 引用外のカンマはセル区切りです。
      if (currentChar === ',' && !inQuotes) {
        currentRow.push(currentCell);
        currentCell = '';
        continue;
      }

      // 引用外の改行は行区切りです。
      if (currentChar === '\n' && !inQuotes) {
        currentRow.push(currentCell);
        rows.push(currentRow);
        currentRow = [];
        currentCell = '';
        continue;
      }

      // 通常文字はそのまま現在セルへ追加します。
      currentCell += currentChar;
    }

    // 末尾セル・末尾行を確定します。
    currentRow.push(currentCell);
    rows.push(currentRow);

    // 末尾の完全空行は不要なので取り除きます。
    while (rows.length > 0 && this.isEmptyRow(rows[rows.length - 1])) {
      rows.pop();
    }

    return rows;
  }

  /**
   * 正規化済みヘッダー行から列インデックスを解決します。
   *
   * @param headerRow ヘッダー行
   * @returns 列インデックス対応表
   */
  private createColumnIndexMap(headerRow: string[]): CsvColumnIndexMap {
    const indexMap: Partial<CsvColumnIndexMap> = {};
    const levelColumns: CsvLevelColumnDefinition[] = [];

    // 定義済みの別名も含めて列を認識します。section 列は CSV ヘッダーとして解釈しません。
    headerRow.forEach((headerName, index) => {
      const levelColumn = this.resolveLevelColumn(headerName, index);

      if (levelColumn) {
        levelColumns.push(levelColumn);
        return;
      }

      switch (headerName) {
        case 'id':
          indexMap.id = index;
          break;
        case 'name':
        case '名前':
        case 'タスク名':
        case 'タスク':
          indexMap.name = index;
          break;
        case 'start':
        case 'startdate':
        case '開始':
        case '開始日':
          indexMap.start = index;
          break;
        case 'end':
        case 'enddate':
        case '終了':
        case '終了日':
          indexMap.end = index;
          break;
        case 'progress':
        case '進捗':
        case '進捗率':
          indexMap.progress = index;
          break;
        case 'dependencies':
        case 'dependency':
        case '依存':
        case '依存タスク':
        case '先行':
        case '先行タスク':
          indexMap.dependencies = index;
          break;
        case 'customclass':
        case 'class':
        case '背景色':
        case '色':
          indexMap.customClass = index;
          break;
        case 'effort':
        case 'estimate':
        case 'hours':
        case '工数':
          indexMap.effort = index;
          break;
        case 'note':
        case 'notes':
        case 'memo':
        case 'remark':
        case 'remarks':
        case '備考':
        case 'メモ':
        case 'コメント':
          indexMap.note = index;
          break;
        case 'assignee':
        case 'owner':
        case 'person':
        case '担当':
        case '担当者':
          indexMap.assignee = index;
          break;
        case 'parentid':
        case 'parent':
        case 'parenttaskid':
        case 'parenttask':
        case '親':
        case '親タスク':
          indexMap.parentId = index;
          break;
        case 'sortorder':
        case 'order':
        case 'sequence':
        case '表示順':
        case '順序':
          indexMap.sortOrder = index;
          break;
        case 'isexpanded':
        case 'expanded':
        case 'open':
        case '展開':
        case '展開状態':
          indexMap.isExpanded = index;
          break;
        case 'type':
        case 'tasktype':
        case 'kind':
        case 'category':
        case '種別':
        case '分類':
          indexMap.type = index;
          break;
        default:
          break;
      }
    });

    if (levelColumns.length > 0) {
      indexMap.levelColumns = levelColumns.sort((left, right) => left.level - right.level);
    }

    return indexMap as CsvColumnIndexMap;
  }

  /**
   * Lv 列見出しを解決します。
   *
   * @param headerName 正規化済み見出し名
   * @param index 列番号
   * @returns Lv 列定義。非該当時は null
   */
  private resolveLevelColumn(headerName: string, index: number): CsvLevelColumnDefinition | null {
    const matched = headerName.match(/^(?:lv|level|l|階層)(10|[1-9])$/u);

    if (!matched) {
      return null;
    }

    return {
      level: Number(matched[1]),
      index,
    };
  }

  /**
   * ヘッダー名を比較しやすい形式へ正規化します。
   *
   * @param value ヘッダー名
   * @returns 正規化済みヘッダー名
   */
  private normalizeHeader(value: string): string {
    // 大文字小文字・スペース・アンダースコア・ハイフンの差異を吸収します。
    return value.trim().toLowerCase().replace(/[\s_-]+/g, '');
  }

  /**
   * 行が空行かどうかを判定します。
   *
   * @param row 1 行分のセル配列
   * @returns 空行なら true
   */
  private isEmptyRow(row: string[] | undefined): boolean {
    // undefined も空行扱いにして安全に処理します。
    return (row ?? []).every((cell) => cell.trim() === '');
  }

  /**
   * 1 行分の CSV データをタスクへ変換します。
   *
   * @param row 1 行分のセル配列
   * @param rowNumber CSV 上の行番号
   * @param columnIndexMap 列インデックス対応表
   * @returns 変換したタスク、またはエラー情報
   */
  private toTask(
    row: string[],
    rowNumber: number,
    columnIndexMap: CsvColumnIndexMap,
  ): GuanttScopeTask | CsvParseError {
    return this.buildTaskFromResolvedFields({
      row,
      rowNumber,
      columnIndexMap,
      id: this.getCell(row, columnIndexMap.id),
      name: this.getCell(row, columnIndexMap.name),
      parentId: this.getCell(row, columnIndexMap.parentId) || undefined,
    });
  }

  /**
   * 解決済みの基本項目からタスクを構築します。
   *
   * @param params 構築に必要な情報
   * @returns 構築したタスク、またはエラー情報
   */
  private buildTaskFromResolvedFields(params: {
    readonly row: readonly string[];
    readonly rowNumber: number;
    readonly columnIndexMap: CsvColumnIndexMap;
    readonly id: string;
    readonly name: string;
    readonly parentId?: string;
  }): GuanttScopeTask | CsvParseError {
    const { row, rowNumber, columnIndexMap, id, name, parentId } = params;
    const start = this.getCell([...row], columnIndexMap.start);
    const end = this.getCell([...row], columnIndexMap.end);
    const progressText = this.getCell([...row], columnIndexMap.progress);
    const dependenciesText = this.getCell([...row], columnIndexMap.dependencies);
    const customClass = this.normalizeCustomClassValue(this.getCell([...row], columnIndexMap.customClass));
    const effortText = this.getCell([...row], columnIndexMap.effort);
    const note = this.getCell([...row], columnIndexMap.note);
    const assignee = this.getCell([...row], columnIndexMap.assignee);
    const sortOrderText = this.getCell([...row], columnIndexMap.sortOrder);
    const isExpandedText = this.getCell([...row], columnIndexMap.isExpanded);
    const typeText = this.getCell([...row], columnIndexMap.type);
    const section = this.getCell([...row], columnIndexMap.section);

    // 必須値の未入力を検出します。
    if (!id || !name || !start || !end) {
      return {
        rowNumber,
        message: 'id, name, start, end は必須です。',
      };
    }

    // 日付形式の妥当性を確認します。
    if (!this.isValidDateString(start) || !this.isValidDateString(end)) {
      return {
        rowNumber,
        message: 'start / end は YYYY-MM-DD 形式で指定してください。',
      };
    }

    // 終了日が開始日より前の場合はエラーにします。
    if (end < start) {
      return {
        rowNumber,
        message: 'end は start 以降の日付を指定してください。',
      };
    }

    // タスク種別を正規化します。
    const taskType = this.normalizeTaskType(typeText);

    // 進捗率は未指定なら 0、指定ありなら 0〜100 へ丸めます。
    const progress = this.parseProgress(progressText, rowNumber);

    if (typeof progress !== 'number') {
      return progress;
    }

    // 依存タスク列を Frappe Gantt 形式へ変換します。
    const dependencies = this.normalizeDependencies(dependenciesText);

    // 工数列は未指定を許容し、指定時のみ数値へ変換します。
    const effort = this.parseEffort(effortText, rowNumber);

    if (typeof effort !== 'number' && effort !== undefined) {
      return effort;
    }

    const normalizedEffort: number | undefined = typeof effort === 'number' ? effort : undefined;
    const sortOrder = this.parseSortOrder(sortOrderText, rowNumber);

    if (typeof sortOrder !== 'number' && sortOrder !== undefined) {
      return sortOrder;
    }

    const normalizedSortOrder: number | undefined = typeof sortOrder === 'number' ? sortOrder : undefined;

    return {
      id,
      name,
      start,
      end: taskType === 'milestone' ? start : end,
      progress,
      dependencies,
      custom_class: customClass || undefined,
      effort: normalizedEffort,
      note: note || undefined,
      assignee: assignee || undefined,
      parentId: parentId || undefined,
      sortOrder: normalizedSortOrder,
      isExpanded: this.parseExpanded(isExpandedText),
      type: taskType,
      section: section || undefined,
    };
  }

  /**
   * タスク種別を画面内部で扱う値へ正規化します。
   *
   * @param value 生のタスク種別文字列
   * @returns 正規化済みタスク種別
   */
  private normalizeTaskType(value: string): GuanttScopeTaskType {
    const normalizedValue = value.trim().toLowerCase();

    if (!normalizedValue) {
      return 'task';
    }

    if (['milestone', 'ms', 'mile', 'マイルストーン'].includes(normalizedValue)) {
      return 'milestone';
    }

    return 'task';
  }

  /**
   * 指定列のセル値を安全に取得します。
   *
   * @param row 1 行分のセル配列
   * @param index 列番号
   * @returns トリム済みセル値
   */
  private getCell(row: readonly string[], index: number | undefined): string {
    // 列が存在しない場合は空文字を返して必須判定へ委ねます。
    if (index === undefined || index < 0 || index >= row.length) {
      return '';
    }

    return row[index]?.trim() ?? '';
  }

  /**
   * 背景色列の値を画面内部で扱う表示クラス値へ正規化します。
   *
   * @param value 生の背景色列値
   * @returns 正規化済み表示クラス値
   */
  private normalizeCustomClassValue(value: string): string {
    const trimmedValue = value.trim();

    if (!trimmedValue) {
      return '';
    }

    return this.displayClassAliasMap[trimmedValue] ?? trimmedValue;
  }

  /**
   * 進捗率列を数値へ変換します。
   *
   * @param value 生の進捗率文字列
   * @param rowNumber CSV 上の行番号
   * @returns 進捗率、またはエラー情報
   */
  private parseProgress(value: string, rowNumber: number): number | CsvParseError {
    // 未指定なら 0 として扱います。
    if (!value) {
      return 0;
    }

    const progress = Number(value);

    // 数値変換できない場合はエラーです。
    if (Number.isNaN(progress)) {
      return {
        rowNumber,
        message: 'progress は数値で指定してください。',
      };
    }

    // 0〜100 に丸めて返します。
    return Math.min(100, Math.max(0, Math.round(progress)));
  }

  /**
   * 工数列を数値へ変換します。
   *
   * @param value 生の工数文字列
   * @param rowNumber CSV 上の行番号
   * @returns 工数、またはエラー情報
   */
  private parseEffort(value: string, rowNumber: number): number | undefined | CsvParseError {
    // 未指定なら空欄のまま保持します。
    if (!value) {
      return undefined;
    }

    const effort = Number(value);

    // 数値へ変換できない場合はエラーです。
    if (Number.isNaN(effort)) {
      return {
        rowNumber,
        message: 'effort / 工数 は数値で指定してください。',
      };
    }

    // 工数は負数を許可しません。
    if (effort < 0) {
      return {
        rowNumber,
        message: 'effort / 工数 は 0 以上の数値で指定してください。',
      };
    }

    return effort;
  }

  /**
   * 表示順列を数値へ変換します。
   *
   * @param value 生の表示順文字列
   * @param rowNumber CSV 上の行番号
   * @returns 表示順、またはエラー情報
   */
  private parseSortOrder(value: string, rowNumber: number): number | undefined | CsvParseError {
    if (!value) {
      return undefined;
    }

    const sortOrder = Number(value);

    if (!Number.isFinite(sortOrder) || !Number.isInteger(sortOrder)) {
      return {
        rowNumber,
        message: 'sort_order / 表示順 は整数で指定してください。',
      };
    }

    if (sortOrder < 0) {
      return {
        rowNumber,
        message: 'sort_order / 表示順 は 0 以上の整数で指定してください。',
      };
    }

    return sortOrder;
  }

  /**
   * 展開状態列を真偽値へ変換します。
   *
   * @param value 生の展開状態文字列
   * @returns 展開状態。未指定時は true
   */
  private parseExpanded(value: string): boolean {
    const normalizedValue = value.trim().toLowerCase();

    if (!normalizedValue) {
      return true;
    }

    if (['0', 'false', 'off', 'closed', 'close', 'collapsed', 'no', 'n', '非表示', '折り畳み'].includes(normalizedValue)) {
      return false;
    }

    return true;
  }

  /**
   * 依存タスク列を Frappe Gantt 用のカンマ区切り文字列へ正規化します。
   *
   * @param value 生の依存タスク列
   * @returns 正規化済み依存タスク文字列
   */
  private normalizeDependencies(value: string): string | undefined {
    // 未指定時は undefined を返し、プロパティ自体を省略します。
    if (!value) {
      return undefined;
    }

    const dependencyIds = value
      .split(/[|;、,]/g)
      .map((dependencyId) => dependencyId.trim())
      .filter((dependencyId) => dependencyId.length > 0);

    return dependencyIds.length > 0 ? dependencyIds.join(', ') : undefined;
  }

  /**
   * 日付文字列が YYYY-MM-DD として妥当か検証します。
   *
   * @param value 検証対象の日付文字列
   * @returns 妥当なら true
   */
  private isValidDateString(value: string): boolean {
    // まず書式をチェックします。
    if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) {
      return false;
    }

    const date = new Date(`${value}T00:00:00`);

    // Date 変換できない場合は不正です。
    if (Number.isNaN(date.getTime())) {
      return false;
    }

    // 日付の繰り上がりを防ぐため、再フォーマットした結果と一致するか確認します。
    const year = date.getFullYear().toString().padStart(4, '0');
    const month = (date.getMonth() + 1).toString().padStart(2, '0');
    const day = date.getDate().toString().padStart(2, '0');

    return `${year}-${month}-${day}` === value;
  }
}
