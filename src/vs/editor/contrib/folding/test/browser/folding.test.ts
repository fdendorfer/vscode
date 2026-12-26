/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { DisposableStore } from '../../../../../base/common/lifecycle.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../base/test/common/utils.js';
import { runWithFakedTimers } from '../../../../../base/test/common/virtualScheduling/runWithFakedTimers.js';
import { CoreEditingCommands } from '../../../../browser/coreCommands.js';
import { Position } from '../../../../common/core/position.js';
import { ILanguageService } from '../../../../common/languages/language.js';
import { ILanguageConfigurationService } from '../../../../common/languages/languageConfigurationRegistry.js';
import { createCodeEditorServices, instantiateTestCodeEditor } from '../../../../test/browser/testCodeEditor.js';
import { instantiateTextModel } from '../../../../test/common/testTextModel.js';
import { FoldingController } from '../../browser/folding.js';
import { setCollapseStateLevelsDown } from '../../browser/foldingModel.js';

suite('Folding controller', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	test('deleting the closing bracket a fold shows from the next line unfolds that fold', () => runWithFakedTimers({ useFakeTimers: true }, async () => {
		const disposables = store.add(new DisposableStore());
		const instantiationService = createCodeEditorServices(disposables);
		const languageId = 'foldingControllerSharedClosingPrefix';
		disposables.add(instantiationService.get(ILanguageService).registerLanguage({ id: languageId }));
		disposables.add(instantiationService.get(ILanguageConfigurationService).register(languageId, { brackets: [['{', '}']] }));
		const textModel = disposables.add(instantiateTextModel(instantiationService, ['if (a) {', '\tb;', '} else {', '\tc;', '}'].join('\n'), languageId));
		const editor = disposables.add(instantiateTestCodeEditor(instantiationService, textModel, { foldingStrategy: 'indentation', foldingClosingLine: 'inline' }));
		const controller = editor.registerAndInstantiateContribution(FoldingController.ID, FoldingController);
		const foldingModel = (await controller.getFoldingModel())!;
		setCollapseStateLevelsDown(foldingModel, true);
		const collapsed = () => [0, 1].map(index => foldingModel.regions.isCollapsed(index));
		const before = collapsed();

		editor.setPosition(new Position(3, 3));
		editor.runCommand(CoreEditingCommands.DeleteLeft, null);
		await Promise.resolve();

		assert.deepStrictEqual({ before, after: collapsed(), line: textModel.getLineContent(3) }, { before: [true, true], after: [false, true], line: '}else {' });
	}));
});
