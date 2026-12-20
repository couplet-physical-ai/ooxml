// @vitest-environment jsdom
// The command surface a host's own toolbar drives: runCommand, commandState and addSheet.
import { describe, expect, it } from 'vitest';
import { createEditSession, createWorkbook } from 'ooxml-core/xlsx';

const { defineXlsxEditor } = await import('./index');
const flush = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

async function editor(readOnly = false) {
	defineXlsxEditor();
	const element = document.createElement('xlsx-editor') as import('./component').XlsxEditorElement;
	element.showToolbar = false;
	document.body.append(element);
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setCellInput(0, 0, 0, '1');
	edit.setCellInput(0, 0, 1, '=A1*2');
	edit.addSheet('Two');
	workbook.activeSheet = 0;
	element.workbook = workbook;
	element.readOnly = readOnly;
	await flush();
	return element;
}

describe('host commands', () => {
	it('runs a command by id and reports its state', async () => {
		const element = await editor();
		element.select('A3:B3');
		expect(element.commandState('home.merge-center')).toEqual({ available: true, enabled: true, checked: false });
		expect(await element.runCommand('home.merge-center')).toBe(true);
		expect(element.workbook!.sheets[0]!.merges).toHaveLength(1);
		expect(element.commandState('home.merge-center').checked).toBe(true);

		element.select('A1');
		expect(await element.runCommand('cells.insert-rows')).toBe(true);
		expect(element.workbook!.sheets[0]!.rows.get(1)?.get(1)?.formula).toBe('A2*2');
		element.remove();
	});

	it('refuses unknown, hidden and read-only commands', async () => {
		const element = await editor(true);
		expect(element.commandState('no.such-command')).toEqual({ available: false, enabled: false, checked: false });
		expect(await element.runCommand('no.such-command')).toBe(false);
		element.select('A1');
		expect(element.commandState('cells.insert-rows').enabled).toBe(false);
		expect(await element.runCommand('cells.insert-rows')).toBe(false);
		expect(element.workbook!.sheets[0]!.rows.get(0)?.get(1)?.formula).toBe('A1*2');
		expect(element.addSheet()).toBe(-1);
		element.hiddenActions = ['view.freeze-panes'];
		expect(element.commandState('view.freeze-panes').available).toBe(false);
		element.remove();
	});

	it('adds a sheet after the shown one, as the tabs + button does', async () => {
		const element = await editor();
		expect(element.addSheet()).toBe(1);
		expect(element.workbook!.sheets.map((sheet) => sheet.name)).toEqual(['Sheet1', 'Sheet3', 'Two']);
		expect(element.activeSheet).toBe(1);
		element.remove();
	});
});
