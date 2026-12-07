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

import type { IRange, Univer } from '@univerjs/core';
import { Tools } from '@univerjs/core';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { createTestBase, TEST_WORKBOOK_DATA_DEMO } from '../../services/__tests__/util';
import { SheetRangeThemeModel } from '../range-theme-model';
import { RangeThemeStyle } from '../range-theme-util';

describe('SheetRangeThemeModel', () => {
    let univer: Univer;
    let model: SheetRangeThemeModel;
    let unitId: string;
    let subUnitId: string;

    beforeEach(() => {
        const testBed = createTestBase(Tools.deepClone(TEST_WORKBOOK_DATA_DEMO), [[SheetRangeThemeModel]]);
        univer = testBed.univer;
        model = testBed.get(SheetRangeThemeModel);
        const workbook = testBed.sheet;
        unitId = workbook.getUnitId();
        subUnitId = workbook.getActiveSheet()!.getSheetId();
    });

    afterEach(() => {
        univer.dispose();
    });

    it('should initialize default themes and support default theme unregister/register', () => {
        const defaultThemes = model.getRegisteredRangeThemes();
        expect(defaultThemes.length).toBeGreaterThan(0);
        expect(model.getDefaultRangeThemeStyle(defaultThemes[0])).toBeDefined();

        model.unRegisterDefaultRangeTheme(defaultThemes[0]);
        expect(model.getRegisteredRangeThemes().includes(defaultThemes[0])).toBe(false);

        model.registerDefaultRangeTheme(new RangeThemeStyle(defaultThemes[0]));
        expect(model.getRegisteredRangeThemes().includes(defaultThemes[0])).toBe(true);
    });

    it('should register custom theme style and notify changes', () => {
        const events: Array<{ type: 'add' | 'remove'; styleName: string }> = [];
        const sub = model.rangeThemeMapChange$.subscribe((event) => {
            events.push(event);
        });

        const customTheme = new RangeThemeStyle('custom-theme', {
            wholeStyle: { bg: { rgb: '#ffeeee' } },
            firstRowStyle: { bg: { rgb: '#aaffaa' } },
        });

        model.registerRangeThemeStyle(unitId, customTheme);
        expect(model.getCustomRangeThemeStyle(unitId, 'custom-theme')?.getName()).toBe('custom-theme');
        expect(model.getALLRegisteredTheme(unitId)).toContain('custom-theme');

        model.unregisterRangeThemeStyle(unitId, 'custom-theme');
        expect(model.getCustomRangeThemeStyle(unitId, 'custom-theme')).toBeUndefined();
        expect(events.some((event) => event.type === 'add' && event.styleName === 'custom-theme')).toBe(true);
        expect(events.some((event) => event.type === 'remove' && event.styleName === 'custom-theme')).toBe(true);
        sub.unsubscribe();
    });

    it('finds a worksheet rule by cell and emits its ID when removed', () => {
        const customTheme = new RangeThemeStyle('rule-theme', {
            wholeStyle: { bg: { rgb: '#ccccff' } },
        });
        model.registerRangeThemeStyle(unitId, customTheme);

        const range: IRange = { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 };
        model.registerRangeThemeRule('rule-theme', {
            unitId,
            subUnitId,
            range,
        });

        expect(model.getRegisteredRangeThemeStyle({ unitId, subUnitId, range })).toBe('rule-theme');
        const match = model.getCellRangeThemeRule(unitId, subUnitId, 1, 1);
        expect(match?.rule).toEqual({ themeName: 'rule-theme', rangeInfo: { unitId, subUnitId, range } });
        expect(model.getCellRangeThemeRule(unitId, subUnitId, 3, 1)).toBeUndefined();
        expect(model.getCellRangeThemeRule(unitId, 'sheet2', 1, 1)).toBeUndefined();
        const events: unknown[] = [];
        const subscription = model.ruleChange$.subscribe((event) => events.push(event));

        model.removeRangeThemeRule('rule-theme', {
            unitId,
            subUnitId,
            range,
        });
        expect(model.getRegisteredRangeThemeStyle({ unitId, subUnitId, range })).toBeUndefined();
        expect(model.getCellRangeThemeRule(unitId, subUnitId, 1, 1)).toBeUndefined();
        expect(events).toEqual([{ type: 'remove', unitId, subUnitId, id: match?.id }]);
        subscription.unsubscribe();
    });

    it('should serialize/deserialize and remove unit resources', () => {
        const customTheme = new RangeThemeStyle('json-theme', {
            wholeStyle: { bg: { rgb: '#ddddee' } },
        });
        model.registerRangeThemeStyle(unitId, customTheme);

        const range: IRange = { startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 };
        model.registerRangeThemeRule('json-theme', { unitId, subUnitId, range });

        const jsonText = model.toJson(unitId);
        const json = JSON.parse(jsonText);
        expect(json.rangeThemeStyleRuleMap).toBeDefined();
        expect(json.rangeThemeStyleMapJson).toBeDefined();

        const events: unknown[] = [];
        const subscription = model.ruleChange$.subscribe((event) => events.push(event));
        model.deleteUnitId(unitId);
        expect(model.toJson(unitId)).toBe('{}');
        expect(model.getCellRangeThemeRule(unitId, subUnitId, 1, 1)).toBeUndefined();
        expect(events).toEqual([{ type: 'deleteUnit', unitId }]);
        subscription.unsubscribe();

        model.fromJSON(unitId, json);
        expect(model.getCustomRangeThemeStyle(unitId, 'json-theme')?.toJson()).toEqual(customTheme.toJson());
        expect(model.getCellRangeThemeRule(unitId, subUnitId, 1, 1)?.rule).toEqual({
            themeName: 'json-theme',
            rangeInfo: { unitId, subUnitId, range },
        });
    });
});
