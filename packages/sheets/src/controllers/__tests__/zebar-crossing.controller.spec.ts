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

import type { Dependency, IWorkbookData, Workbook, Worksheet } from '@univerjs/core';
import { ICommandService, Tools, Univer, UniverInstanceType } from '@univerjs/core';
import { ISheetRowFilteredService, SheetRowFilteredService } from '@univerjs/engine-formula';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { RemoveRowMutation } from '../../commands/mutations/remove-row-col.mutation';
import { SetRowHiddenMutation, SetRowVisibleMutation } from '../../commands/mutations/set-row-visible.mutation';
import { SetWorksheetRowHeightMutation } from '../../commands/mutations/set-worksheet-row-height.mutation';
import { SheetRangeThemeModel } from '../../models/range-theme-model';
import { RangeThemeStyle } from '../../models/range-theme-util';
import { TEST_WORKBOOK_DATA_DEMO } from '../../services/__tests__/util';
import { SheetInterceptorService } from '../../services/sheet-interceptor/sheet-interceptor.service';
import { ZebraCrossingCacheController } from '../zebar-crossing.controller';

describe('ZebraCrossingCacheController', () => {
    const target = { unitId: 'test', subUnitId: 'sheet1' };
    const range = { startRow: 10, endRow: 14, startColumn: 0, endColumn: 1 };
    const themeName = 'striped';
    let univer: Univer;
    let commands: ICommandService;
    let model: SheetRangeThemeModel;
    let sheet: Worksheet;

    beforeEach(() => {
        univer = new Univer();
        const injector = univer.__getInjector();
        const dependencies: Dependency[] = [
            [SheetInterceptorService],
            [ISheetRowFilteredService, { useClass: SheetRowFilteredService }],
            [SheetRangeThemeModel],
            [ZebraCrossingCacheController],
        ];
        dependencies.forEach((dependency) => injector.add(dependency));
        injector.get(SheetInterceptorService);
        const workbook = univer.createUnit<IWorkbookData, Workbook>(UniverInstanceType.UNIVER_SHEET, Tools.deepClone(TEST_WORKBOOK_DATA_DEMO));
        commands = injector.get(ICommandService);
        commands.registerCommand(RemoveRowMutation);
        commands.registerCommand(SetRowHiddenMutation);
        commands.registerCommand(SetRowVisibleMutation);
        commands.registerCommand(SetWorksheetRowHeightMutation);
        model = injector.get(SheetRangeThemeModel);
        sheet = workbook.getActiveSheet();
        model.registerRangeThemeStyle(target.unitId, new RangeThemeStyle(themeName, {
            firstRowStyle: { bg: { rgb: '#ffffff' } },
            secondRowStyle: { bg: { rgb: '#eeeeee' } },
            lastRowStyle: { bd: { b: { s: 1, cl: { rgb: '#000000' } } } },
        }));
    });

    afterEach(() => {
        univer.dispose();
    });

    function setRowHidden(row: number, hidden: boolean) {
        const mutation = hidden ? SetRowHiddenMutation : SetRowVisibleMutation;
        return commands.syncExecuteCommand(mutation.id, { ...target, ranges: [{ ...range, startRow: row, endRow: row }] });
    }

    it('does no visibility work on a worksheet without a rule', () => {
        const zebra = univer.__getInjector().get(ZebraCrossingCacheController);
        const scan = vi.spyOn(sheet, 'getRowVisible');

        expect(setRowHidden(11, true)).toBe(true);
        expect(commands.syncExecuteCommand(RemoveRowMutation.id, { ...target, range })).toBe(true);
        zebra.updateZebraCrossingCache(target.unitId, target.subUnitId);

        expect(sheet.getCellStyleOnly(11, 0)?.themeStyle).toBeUndefined();
        expect(scan).not.toHaveBeenCalled();
    });

    it('intercepts styles after late initialization and only scans the rule being read', () => {
        const scan = vi.spyOn(sheet, 'getRowVisible');
        model.registerRangeThemeRule(themeName, { ...target, range });
        model.registerRangeThemeRule(themeName, { ...target, range: { ...range, startRow: 30, endRow: 35 } });
        univer.__getInjector().get(ZebraCrossingCacheController);
        expect(setRowHidden(11, true)).toBe(true);
        expect(setRowHidden(14, true)).toBe(true);
        expect(scan).not.toHaveBeenCalled();

        expect(sheet.getCellStyleOnly(12, 0)?.themeStyle?.bg?.rgb).toBe('#ffffff');
        expect(sheet.getCellStyleOnly(13, 0)?.themeStyle?.bd?.b).toBeDefined();
        expect(sheet.getCellStyleOnly(14, 0)?.themeStyle?.bd?.b).toBeUndefined();
        expect(scan).toHaveBeenCalledTimes(5);
        expect(new Set(scan.mock.calls.map(([row]) => row))).toEqual(new Set([10, 11, 12, 13, 14]));

        scan.mockClear();
        expect(setRowHidden(11, false)).toBe(true);
        expect(setRowHidden(14, false)).toBe(true);
        expect(scan).not.toHaveBeenCalled();
        expect(sheet.getCellStyleOnly(12, 0)?.themeStyle?.bg?.rgb).toBe('#eeeeee');
        expect(sheet.getCellStyleOnly(14, 0)?.themeStyle?.bd?.b).toBeDefined();
        expect(scan).toHaveBeenCalledTimes(5);
        expect(sheet.getCellStyleOnly(31, 0)?.themeStyle).toBeDefined();
        expect(scan).toHaveBeenCalledTimes(11);
    });

    it('accounts for a filtered last row and a zero-height row', () => {
        const injector = univer.__getInjector();
        const zebra = injector.get(ZebraCrossingCacheController);
        model.registerRangeThemeRule(themeName, { ...target, range });
        expect(sheet.getCellStyleOnly(14, 0)?.themeStyle?.bd?.b).toBeDefined();

        const filter = injector.get(ISheetRowFilteredService).register((unitId, subUnitId, row) =>
            unitId === target.unitId && subUnitId === target.subUnitId && row === 14
        );
        try {
            zebra.updateZebraCrossingCache(target.unitId, target.subUnitId);
            expect(sheet.getCellStyleOnly(13, 0)?.themeStyle?.bd?.b).toBeDefined();
            expect(commands.syncExecuteCommand(SetWorksheetRowHeightMutation.id, {
                ...target,
                ranges: [{ ...range, startRow: 13, endRow: 13 }],
                rowHeight: 0,
            })).toBe(true);
            expect(sheet.getCellStyleOnly(12, 0)?.themeStyle?.bd?.b).toBeDefined();
            expect(sheet.getCellStyleOnly(13, 0)?.themeStyle?.bd?.b).toBeUndefined();
            expect(sheet.getCellStyleOnly(14, 0)?.themeStyle?.bd?.b).toBeUndefined();
        } finally {
            filter.dispose();
        }
    });

    it('skips visibility reads for an unregistered theme', () => {
        const zebra = univer.__getInjector().get(ZebraCrossingCacheController);
        model.registerRangeThemeRule('missing', { ...target, range });
        const scan = vi.spyOn(sheet, 'getRowVisible');

        expect(zebra.getCellStyle(target.unitId, target.subUnitId, 11, 0)).toBeUndefined();
        expect(scan).not.toHaveBeenCalled();
    });

    it.each(['rule', 'unit'])('discards a dirty cache when its %s is removed', (owner) => {
        const zebra = univer.__getInjector().get(ZebraCrossingCacheController);
        model.registerRangeThemeRule(themeName, { ...target, range });
        expect(sheet.getCellStyleOnly(14, 0)?.themeStyle?.bd?.b).toBeDefined();
        expect(setRowHidden(14, true)).toBe(true);

        if (owner === 'rule') {
            model.removeRangeThemeRule(themeName, { ...target, range });
        } else {
            model.deleteUnitId(target.unitId);
        }
        const scan = vi.spyOn(sheet, 'getRowVisible');
        zebra.updateZebraCrossingCache(target.unitId, target.subUnitId);
        expect(sheet.getCellStyleOnly(13, 0)?.themeStyle).toBeUndefined();
        expect(scan).not.toHaveBeenCalled();

        model.registerRangeThemeStyle(target.unitId, new RangeThemeStyle(themeName, {
            lastRowStyle: { bd: { b: { s: 1, cl: { rgb: '#000000' } } } },
        }));
        model.registerRangeThemeRule(themeName, { ...target, range });
        expect(sheet.getCellStyleOnly(13, 0)?.themeStyle?.bd?.b).toBeDefined();
        expect(scan).toHaveBeenCalledTimes(5);
    });
});
