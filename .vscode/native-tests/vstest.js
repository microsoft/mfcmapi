'use strict';

const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const { spawn } = require('node:child_process');

function selectTests(items, excluded = []) {
	const selected = new Map();
	const exclusions = new Set(excluded.map(item => item.id));
	function visit(item) {
		if (exclusions.has(item.id)) return;
		if (item.children.size) {
			item.children.forEach(visit);
		} else {
			selected.set(item.id, item);
		}
	}

	items.forEach(visit);
	return [...selected.values()];
}

function filterTests(names) {
	if (!names.length) throw new Error('No native tests were selected.');
	return names.map(name => `FullyQualifiedName=${name.replace(/[\\()&|=!]/g, '\\$&')}`).join('|');
}

function validateResults(names, result) {
	const expected = new Set(names);
	const actual = new Set();
	for (const test of result.results) {
		if (!expected.has(test.name) || actual.has(test.name)) {
			throw new Error(`Unexpected or duplicate VSTest result: ${test.name}`);
		}

		if (!['Passed', 'Failed', 'NotExecuted'].includes(test.outcome)) {
			throw new Error(`Unsupported VSTest outcome for ${test.name}: ${test.outcome}`);
		}

		actual.add(test.name);
	}

	const missing = names.filter(name => !actual.has(name));
	if (missing.length) throw new Error(`VSTest did not report ${missing.length} selected test(s): ${missing.join(', ')}`);
	if (result.runMessages.some(message => message.level === 'Error') || !['Completed', 'Passed', 'Failed'].includes(result.outcome)) {
		throw new Error(`VSTest reported a run error (${result.outcome}). See the full runner log.`);
	}

	if (result.outcome === 'Failed' && !result.results.some(test => test.outcome === 'Failed')) {
		throw new Error('VSTest reported a failed run without a failed test. See the full runner log.');
	}

	if (result.exitCode !== 0 && !(result.exitCode === 1 && result.results.some(test => test.outcome === 'Failed'))) {
		throw new Error(`VSTest failed with exit code ${result.exitCode}.`);
	}

	return result.results;
}

async function invoke(extensionPath, request, output, token) {
	const directory = await fs.mkdtemp(path.join(os.tmpdir(), 'mfcmapi-native-tests-'));
	let cancellation;
	try {
		if (token?.isCancellationRequested) throw new Error('Native test operation cancelled.');
		const requestPath = path.join(directory, 'request.json');
		await fs.writeFile(requestPath, JSON.stringify(request));
		await new Promise((resolve, reject) => {
			const child = spawn('pwsh', ['-NoProfile', '-File', path.join(extensionPath, 'vstest.ps1'), requestPath], {
				cwd: request.repository,
				windowsHide: true
			});
			child.stdout.setEncoding('utf8').on('data', output);
			child.stderr.setEncoding('utf8').on('data', output);
			child.once('error', reject);
			child.once('close', code => code === 0 ? resolve() : reject(new Error(`Native test operation exited with ${code}. See test output.`)));
			cancellation = token?.onCancellationRequested(() => {
				if (!child.pid || child.exitCode !== null) return;
				// Stop only this operation and its descendants, not other test sessions.
				const command = `$ids = @(${child.pid}); $all = Get-CimInstance Win32_Process; for ($i = 0; $i -lt $ids.Count; $i++) { $ids += @($all | Where-Object ParentProcessId -EQ $ids[$i] | Select-Object -ExpandProperty ProcessId) }; [array]::Reverse($ids); foreach ($id in $ids) { if (Get-Process -Id $id -ErrorAction SilentlyContinue) { Stop-Process -Id $id -Force -ErrorAction Stop } }`;
				const stop = spawn('pwsh', ['-NoProfile', '-Command', command], { windowsHide: true });
				stop.stderr.on('data', data => output(data.toString()));
				stop.once('error', error => output(`Unable to cancel native tests: ${error.message}\n`));
				stop.once('close', code => {
					if (code !== 0) output(`Unable to cancel native tests (exit ${code}).\n`);
				});
			});
		});
		return JSON.parse(await fs.readFile(path.join(directory, 'result.json'), 'utf8'));
	} finally {
		cancellation?.dispose();
		await fs.rm(directory, { recursive: true, force: true });
	}
}

module.exports = { selectTests, filterTests, validateResults, invoke };
