'use strict';

const vscode = require('vscode');
const fs = require('node:fs');
const path = require('node:path');
const native = require('./vstest');

function activate(context) {
	const folder = vscode.workspace.workspaceFolders?.find(item =>
		fs.existsSync(path.join(item.uri.fsPath, 'UnitTest', 'UnitTest.vcxproj')));
	if (!folder) return;
	const controller = vscode.tests.createTestController('mfcmapi.native-tests', 'MFCMAPI Native Tests');
	const output = vscode.window.createOutputChannel('MFCMAPI Native Tests');
	context.subscriptions.push(controller, output);
	let discovered;
	let watcher;
	let refreshTimer;
	let queue = Promise.resolve();
	let tests = new Map();
	function configuration() {
		const settings = vscode.workspace.getConfiguration('mfcmapi.nativeTests', folder.uri);
		const configuration = settings.get('configuration', 'Release_Unicode');
		const platform = settings.get('platform', 'x64');
		return {
			repository: folder.uri.fsPath,
			testDll: path.join(folder.uri.fsPath, 'bin', platform, 'UnitTest', configuration, 'UnitTest.dll'),
			label: `UnitTest (${configuration} ${platform})`
		};
	}

	async function refresh() {
		const config = configuration();
		const root = controller.createTestItem('UnitTest', config.label);
		controller.items.replace([root]);
		tests = new Map();
		try {
			const result = await native.invoke(context.extensionPath, { ...config, operation: 'discover' }, text => output.append(text));
			if (new Set(result.tests).size !== result.tests.length) throw new Error('VSTest discovered duplicate test identifiers.');
			const groups = new Map();
			for (const name of result.tests) {
				const parts = name.split('::');
				let parent = root;
				for (let i = 1; i < parts.length; i++) {
					const id = `group:${parts.slice(0, i).join('::')}`;
					if (!groups.has(id)) {
						const group = controller.createTestItem(id, parts[i - 1]);
						parent.children.add(group);
						groups.set(id, group);
					}

					parent = groups.get(id);
				}

				const item = controller.createTestItem(name, parts[parts.length - 1]);
				parent.children.add(item);
				tests.set(name, item);
			}

			output.appendLine(`Discovered ${tests.size} individual native tests.`);
		} catch (error) {
			root.error = error.message;
			output.appendLine(error.stack || error.message);
			vscode.window.showErrorMessage(`Native test discovery failed: ${error.message}`);
		}
	}

	function scheduleRefresh() {
		clearTimeout(refreshTimer);
		refreshTimer = setTimeout(() => {
			queue = queue.then(refresh);
			discovered = queue;
		}, 250);
	}

	function watch() {
		watcher?.dispose();
		const relative = path.relative(folder.uri.fsPath, configuration().testDll);
		watcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(folder, relative));
		watcher.onDidCreate(scheduleRefresh);
		watcher.onDidChange(scheduleRefresh);
		watcher.onDidDelete(scheduleRefresh);
	}

	controller.refreshHandler = () => {
		queue = queue.then(refresh);
		discovered = queue;
		return queue;
	};
	controller.resolveHandler = () => discovered;
	controller.createRunProfile('Run Native Tests', vscode.TestRunProfileKind.Run, (request, token) => {
		const run = controller.createTestRun(request);
		queue = queue.then(async () => {
			let selected = [];
			const completed = new Set();
			const runLabel = new Date().toISOString();
			const logHint = 'Full unfiltered runner log: Output > MFCMAPI Native Tests';
			output.appendLine(`\n=== Native test run ${runLabel} ===`);
			run.appendOutput(`${logHint} (run ${runLabel}).\r\n`);
			try {
				if (!tests.size) throw new Error('No native tests are available. Refresh discovery after building UnitTest and MrMAPI.');
				selected = native.selectTests(request.include || [...controller.items].map(([, item]) => item), request.exclude);
				selected = selected.map(item => {
					const current = tests.get(item.id);
					if (!current) throw new Error(`Test no longer exists: ${item.id}. Refresh native tests.`);
					return current;
				});
				if (!selected.length) return;
				for (const item of selected) run.enqueued(item);
				if (token.isCancellationRequested) return;
				const names = selected.map(item => item.id);
				for (const item of selected) run.started(item);
				run.appendOutput(`Running ${names.length} selected native test(s) in one VSTest batch.\r\n`);
				const result = await native.invoke(context.extensionPath,
					{ ...configuration(), operation: 'run', filter: native.filterTests(names) },
					text => output.append(text), token);
				for (const resultItem of result.results) {
					const item = tests.get(resultItem.name);
					for (const diagnostic of resultItem.diagnostics) {
						const text = `[${diagnostic.stream}]\n${diagnostic.text}\n`;
						output.appendLine(`\n=== ${resultItem.name} ===\n${text}`);
						if (item) run.appendOutput(text.replace(/\r?\n/g, '\r\n'), undefined, item);
					}
				}

				for (const diagnostic of result.diagnostics) {
					output.appendLine(`\n=== Unassociated run diagnostics: ${diagnostic.stream} ===\n${diagnostic.text}`);
				}

				for (const message of result.runMessages) {
					output.appendLine(`[VSTest ${message.level}] ${message.text}`);
					if (message.level !== 'Information') {
						run.appendOutput(`[VSTest ${message.level}] ${message.text.replace(/\r?\n/g, '\r\n')}\r\n`);
					}
				}

				for (const resultItem of native.validateResults(names, result)) {
					const item = tests.get(resultItem.name);
					if (resultItem.outcome === 'Passed') run.passed(item, resultItem.duration);
					else if (resultItem.outcome === 'Failed') run.failed(item, new vscode.TestMessage(resultItem.message || 'Native test failed.'), resultItem.duration);
					else run.skipped(item);
					run.appendOutput(`${resultItem.outcome} ${resultItem.name} [${resultItem.duration} ms]\r\n`, undefined, item);
					completed.add(item.id);
				}

				const passed = result.results.filter(item => item.outcome === 'Passed').length;
				const failed = result.results.filter(item => item.outcome === 'Failed').length;
				const skipped = result.results.filter(item => item.outcome === 'NotExecuted').length;
				run.appendOutput(`Results: ${passed} passed, ${failed} failed, ${skipped} skipped.\r\n`);
				if (result.diagnostics.length) {
					run.appendOutput(`Unassociated run diagnostics were retained in the full runner log.\r\n`);
				}

				if (failed) output.show(true);
			} catch (error) {
				if (!token.isCancellationRequested) {
					output.appendLine(error.stack || error.message);
					run.appendOutput(`${error.stack || error.message}\r\n`);
					output.show(true);
					for (const item of selected) {
						if (!completed.has(item.id)) run.errored(item, new vscode.TestMessage(error.message));
					}

					vscode.window.showErrorMessage(`Native test run failed: ${error.message}`);
				}
			} finally {
				for (const item of selected) {
					if (!completed.has(item.id) && token.isCancellationRequested) run.skipped(item);
				}

				output.appendLine(`\n=== End native test run ${runLabel} ===`);
				run.end();
			}
		});
		return queue;
	}, true);
	context.subscriptions.push(vscode.workspace.onDidChangeConfiguration(event => {
		if (event.affectsConfiguration('mfcmapi.nativeTests')) {
			watch();
			scheduleRefresh();
		}
	}), { dispose() { clearTimeout(refreshTimer); watcher?.dispose(); } });
	watch();
	discovered = controller.refreshHandler();
}

module.exports = { activate };
