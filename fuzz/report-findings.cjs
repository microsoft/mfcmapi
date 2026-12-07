const { createHash } = require('node:crypto');
const fs = require('node:fs/promises');
const path = require('node:path');

module.exports = async ({ github, context, core, artifactsPath, runAttempt }) => {
  const findings = new Map();
  const attempt = String(runAttempt);
  if (!/^\d+$/.test(attempt)) {
    throw new Error('GITHUB_RUN_ATTEMPT must be a run attempt number.');
  }

  for (const artifact of await fs.readdir(artifactsPath, { withFileTypes: true })) {
    const match = /^fuzz-(x64|x86)-(\d+)-(\d+)$/.exec(artifact.name);
    if (!artifact.isDirectory() || !match ||
        match[2] !== String(context.runId) || match[3] !== attempt) {
      continue;
    }

    const directory = path.join(artifactsPath, artifact.name, 'fuzz', 'artifacts');
    let entries;
    try {
      entries = await fs.readdir(directory, { withFileTypes: true });
    }
    catch (error) {
      if (error.code !== 'ENOENT') {
        throw error;
      }

      continue;
    }

    for (const entry of entries) {
      const finding = /^(crash|timeout|oom|leak)-[0-9a-f]{40}$/.exec(entry.name);
      if (!entry.isFile() || !finding) {
        continue;
      }

      const input = await fs.readFile(path.join(directory, entry.name));
      const hash = createHash('sha256').update(input).digest('hex');
      const key = `${finding[1]}:${hash}`;
      if (!findings.has(key)) {
        findings.set(key, { kind: finding[1], hash, input, occurrences: [] });
      }

      findings.get(key).occurrences.push({ arch: match[1], filename: entry.name });
    }
  }

  if (findings.size === 0) {
    core.info('No saved fuzz findings; no bug issues to create.');
    return;
  }

  const repo = context.repo;
  const issues = await github.paginate(github.rest.issues.listForRepo, {
    ...repo, creator: 'github-actions[bot]', labels: 'bug', state: 'all', per_page: 100,
  });
  const runUrl = `${context.serverUrl}/${repo.owner}/${repo.repo}/actions/runs/${context.runId}`;
  const runMarker = `<!-- mfcmapi-fuzz-run:${context.runId}:${attempt} -->`;

  for (const [key, finding] of findings) {
    const marker = `<!-- mfcmapi-fuzz:${key} -->`;
    const occurrences = finding.occurrences.map(({ arch, filename }) =>
      `- **${arch}**: \`${filename}\``).join('\n');
    const details = `${runMarker}\n[Workflow run and downloadable artifacts](${runUrl})\n\n` +
      `Commit: \`${context.sha}\`\n\n${occurrences}`;
    const issue = issues.find(item => !item.pull_request && item.body?.includes(marker));
    if (issue) {
      const comments = issue.body.includes(runMarker) ? [] :
        await github.paginate(github.rest.issues.listComments, {
          ...repo, issue_number: issue.number, per_page: 100,
        });
      if (issue.body.includes(runMarker) || comments.some(comment => comment.body?.includes(runMarker))) {
        core.info(`Finding already reported in #${issue.number} for this run attempt.`);
        continue;
      }

      if (issue.state === 'closed') {
        await github.rest.issues.update({ ...repo, issue_number: issue.number, state: 'open' });
      }

      if (!(issue.assignees ?? []).some(assignee => assignee.login === 'stephenegriffin')) {
        await github.rest.issues.addAssignees({
          ...repo, issue_number: issue.number, assignees: ['stephenegriffin'],
        });
      }

      await github.rest.issues.createComment({
        ...repo, issue_number: issue.number, body: `Fuzzing found this input again.\n\n${details}`,
      });
      core.info(`Updated fuzz bug #${issue.number}.`);
      continue;
    }

    const { arch, filename } = finding.occurrences[0];
    const inputDetails = finding.input.length <= 16384 ?
      `Reproducer bytes (hex, ${finding.input.length} bytes):\n\n\`\`\`text\n${finding.input.toString('hex')}\n\`\`\`` :
      `The ${finding.input.length}-byte reproducer is too large to inline. Download it from the run artifacts.`;
    const body = `${marker}\nSmart View fuzzing found a **${finding.kind}**.\n\n${details}\n\n` +
      `Download the reproducer, executable, PDBs, and fuzzer log within 14 days. ` +
      `Use the matching commit and architecture to replay the input:\n\n` +
      `\`\`\`powershell\n.\\scripts\\run-fuzz.ps1 -Arch ${arch} ` +
      `-CorpusPath 'fuzz\\artifacts\\${filename}' ` +
      `-AdditionalArgs '-runs=1', '-timeout=60', '-rss_limit_mb=4096'\n\`\`\`\n\n${inputDetails}`;
    const { data: created } = await github.rest.issues.create({
      ...repo,
      title: `Smart View fuzzing: ${finding.kind} (${finding.hash.slice(0, 12)})`,
      body, labels: ['bug'], assignees: ['stephenegriffin'],
    });
    issues.push(created);
    core.info(`Created fuzz bug #${created.number}.`);
  }
};
