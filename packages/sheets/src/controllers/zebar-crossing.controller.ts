/**
 * Copyright 2023-present DreamNum Co., Ltd.
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *     http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

import type { ICellDataForSheetInterceptor, IRange, Nullable, Workbook } from '@univerjs/core';
import {
    composeStyles,
    Disposable,
    ICommandService,
    Inject,
    InterceptorEffectEnum,
    IUniverInstanceService,
    Optional,
} from '@univerjs/core';
import { ISheetRowFilteredService } from '@univerjs/engine-formula';
import type { IRangeThemeStyleItem } from '../models/range-theme-util';
import { InsertRowMutation } from '../commands/mutations/insert-row-col.mutation';
import { RemoveRowMutation } from '../commands/mutations/remove-row-col.mutation';
import { SetRowHiddenMutation, SetRowVisibleMutation } from '../commands/mutations/set-row-visible.mutation';
import { SetWorksheetRowHeightMutation } from '../commands/mutations/set-worksheet-row-height.mutation';
import { SheetRangeThemeModel } from '../models/range-theme-model';
import { ZebraCrossingCache } from '../models/zebra-crossing-cache';
import { INTERCEPTOR_POINT, RangeThemeInterceptorId } from '../services/sheet-interceptor/interceptor-const';
import { SheetInterceptorService } from '../services/sheet-interceptor/sheet-interceptor.service';

const ROW_VISIBILITY_MUTATIONS = new Set([
    InsertRowMutation.id,
    RemoveRowMutation.id,
    SetRowVisibleMutation.id,
    SetRowHiddenMutation.id,
    SetWorksheetRowHeightMutation.id,
]);

export class ZebraCrossingCacheController extends Disposable {
    private readonly _zebraCrossingCacheMap = new Map<string, Map<string, Map<string, ZebraCrossingCache>>>();
    private readonly _dirtySheets = new Map<string, Set<string>>();

    constructor(
        @Inject(ICommandService) commandService: ICommandService,
        @Inject(SheetRangeThemeModel) private readonly _sheetRangeThemeModel: SheetRangeThemeModel,
        @Inject(SheetInterceptorService) private readonly _sheetInterceptorService: SheetInterceptorService,
        @Inject(IUniverInstanceService) private readonly _univerInstanceService: IUniverInstanceService,
        @Optional(ISheetRowFilteredService) private readonly _sheetRowFilteredService?: ISheetRowFilteredService
    ) {
        super();
        this.disposeWithMe(commandService.onCommandExecuted(({ id, params }) => {
            if (ROW_VISIBILITY_MUTATIONS.has(id)) {
                const { unitId, subUnitId } = params as { unitId: string; subUnitId: string };
                if (unitId && subUnitId) {
                    this.updateZebraCrossingCache(unitId, subUnitId);
                }
            }
        }));
        this.disposeWithMe(this._sheetRangeThemeModel.ruleChange$.subscribe((event) => {
            if (event.type === 'deleteUnit') {
                this._zebraCrossingCacheMap.delete(event.unitId);
                this._dirtySheets.delete(event.unitId);
                return;
            }

            const { unitId, subUnitId, id } = event;
            const cache = this._zebraCrossingCacheMap.get(unitId)?.get(subUnitId);
            if (cache?.delete(id) && cache.size === 0) {
                this._deleteSheetCache(unitId, subUnitId);
            }
        }));
        this._registerIntercept();
    }

    /** Invalidate the zebra crossing cache for a specific worksheet. */
    public updateZebraCrossingCache(unitId: string, subUnitId: string): void {
        if (!this._zebraCrossingCacheMap.get(unitId)?.get(subUnitId)?.size) {
            return;
        }
        let dirtySheets = this._dirtySheets.get(unitId);
        if (!dirtySheets) {
            dirtySheets = new Set();
            this._dirtySheets.set(unitId, dirtySheets);
        }
        dirtySheets.add(subUnitId);
    }

    public getCellStyle(unitId: string, subUnitId: string, row: number, col: number): Nullable<IRangeThemeStyleItem> {
        const match = this._sheetRangeThemeModel.getCellRangeThemeRule(unitId, subUnitId, row, col);
        if (!match) {
            return undefined;
        }
        const { id, rule: { rangeInfo: { range }, themeName } } = match;
        const theme = this._sheetRangeThemeModel.getRangeThemeStyle(unitId, themeName);
        if (!theme) {
            return undefined;
        }
        if (this._dirtySheets.get(unitId)?.has(subUnitId)) {
            this._deleteSheetCache(unitId, subUnitId);
        }

        let unitCache = this._zebraCrossingCacheMap.get(unitId);
        if (!unitCache) {
            unitCache = new Map();
            this._zebraCrossingCacheMap.set(unitId, unitCache);
        }
        let sheetCache = unitCache.get(subUnitId);
        if (!sheetCache) {
            sheetCache = new Map();
            unitCache.set(subUnitId, sheetCache);
        }
        let cache = sheetCache.get(id);
        if (!cache) {
            cache = this._buildRuleCache(unitId, subUnitId, range);
            sheetCache.set(id, cache);
        }

        return theme.getStyle(
            row - range.startRow,
            col - range.startColumn,
            row === cache.getLastVisibleRow(),
            col === range.endColumn,
            cache.getIsToggled(row)
        );
    }

    private _buildRuleCache(unitId: string, subUnitId: string, range: IRange): ZebraCrossingCache {
        const sheet = this._univerInstanceService.getUnit<Workbook>(unitId)?.getSheetBySheetId(subUnitId);
        const cache = new ZebraCrossingCache();
        if (!sheet) {
            cache.refresh(range, () => true);
            return cache;
        }

        const rowCount = sheet.getRowCount();
        const rowManager = sheet.getRowManager();
        cache.refresh(range, (row) => row >= rowCount || (
            sheet.getRowVisible(row) &&
            rowManager.getRowHeight(row) !== 0 &&
            !this._sheetRowFilteredService?.getRowFiltered(unitId, subUnitId, row)
        ));
        return cache;
    }

    private _deleteSheetCache(unitId: string, subUnitId: string): void {
        const unitCache = this._zebraCrossingCacheMap.get(unitId);
        unitCache?.delete(subUnitId);
        if (unitCache?.size === 0) {
            this._zebraCrossingCacheMap.delete(unitId);
        }

        const dirtySheets = this._dirtySheets.get(unitId);
        dirtySheets?.delete(subUnitId);
        if (dirtySheets?.size === 0) {
            this._dirtySheets.delete(unitId);
        }
    }

    private _registerIntercept(): void {
        this.disposeWithMe(this._sheetInterceptorService.intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
            id: RangeThemeInterceptorId,
            effect: InterceptorEffectEnum.Style,
            handler: (cell, context, next) => {
                const { row, col, unitId, subUnitId } = context;

                const style = this.getCellStyle(unitId, subUnitId, row, col);

                if (style) {
                    const newCell: ICellDataForSheetInterceptor = (!cell || cell === context.rawData) ? { ...context.rawData } : cell;
                    const inheritedStyle = newCell.themeStyle;
                    if (!inheritedStyle) {
                        newCell.themeStyle = style;
                        return next(newCell);
                    }
                    newCell.themeStyle = composeStyles(style, inheritedStyle);
                    if (style.bd && inheritedStyle?.bd) {
                        newCell.themeStyle.bd = { ...style.bd, ...inheritedStyle.bd };
                    }
                    return next(newCell);
                }

                return next(cell);
            },
        }));
    }

    override dispose(): void {
        super.dispose();
        this._zebraCrossingCacheMap.clear();
        this._dirtySheets.clear();
    }
}
