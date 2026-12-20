/**
 * Technical Design Document → Word (.docx) and Markdown generator.
 * Section order follows the current Cursor TDD rule:
 * Purpose → Business Rules → Database Design → API Design → Validation Rules
 * → Processing Flow → Integrations → Error Handling → Security.
 */
const fs = require('fs');
const path = require('path');
const { Document } = require('docx');
const {
  PAGE,
  heading1,
  heading2,
  bodyText,
  bullet,
  mutedText,
  titleBlock,
  createTable,
  documentChrome,
  saveDocument,
} = require('../styles');
const { validateTdd } = require('../schemas/tdd');

function purposeSummary(purpose) {
  return typeof purpose === 'string' ? purpose : purpose.summary;
}

function purposeObjective(purpose) {
  return typeof purpose === 'object' && purpose ? purpose.objective : '';
}

function hasItems(value) {
  return Array.isArray(value) && value.length > 0;
}

/**
 * Renders required bullet sections.
 * Empty confirmed content is marked To be confirmed instead of inventing rules.
 */
function renderBulletSection(items) {
  if (!hasItems(items)) return [mutedText('To be confirmed')];
  return items.map(bullet);
}

/**
 * Converts processingFlow into named numbered lists.
 * A flat string list is treated as one flow starting from the module entry point.
 */
function normalizeFlows(processingFlow) {
  if (!hasItems(processingFlow)) return [];

  if (processingFlow.every((item) => typeof item === 'string')) {
    return [{ name: '', steps: processingFlow }];
  }

  return processingFlow.map((flow) => ({
    name: flow.name || '',
    steps: Array.isArray(flow.steps) ? flow.steps : [],
  }));
}

function renderWordFlows(processingFlow) {
  const flows = normalizeFlows(processingFlow);
  if (!flows.length) return [mutedText('To be confirmed')];

  return flows.flatMap((flow, index) => {
    const blocks = [];
    if (flow.name) {
      blocks.push(heading2(`${index + 1}. ${flow.name}`));
    }
    flow.steps.forEach((step, stepIndex) => {
      blocks.push(bullet(`${stepIndex + 1}. ${step}`));
    });
    return blocks;
  });
}

function markdownTable(headers, rows) {
  const headerLine = `| ${headers.join(' | ')} |`;
  const divider = `| ${headers.map(() => '---').join(' | ')} |`;
  const body = rows.map((row) => `| ${row.map((cell) => String(cell || '').replace(/\|/g, '\\|')).join(' | ')} |`);
  return [headerLine, divider, ...body].join('\n');
}

function markdownBullets(items) {
  if (!hasItems(items)) return 'To be confirmed';
  return items.map((item) => `- ${item}`).join('\n');
}

/**
 * Builds the Markdown TDD required by the current documentation rule.
 * Optional Integrations and Security sections are omitted when not applicable.
 */
function renderMarkdown(content) {
  const lines = [`# ${content.title}`, '', '## 1. Purpose', '', purposeSummary(content.purpose)];

  const objective = purposeObjective(content.purpose);
  if (objective) {
    lines.push('', objective);
  }

  lines.push('', '## 2. Business Rules', '', markdownBullets(content.businessRules));

  lines.push('', '## 3. Database Design', '');
  if (hasItems(content.database)) {
    lines.push(
      markdownTable(
        ['Table', 'Operation', 'Purpose'],
        content.database.map((row) => [row.table, row.operation, row.purpose])
      )
    );
  } else {
    lines.push('To be confirmed');
  }

  lines.push('', '## 4. API Design', '');
  if (hasItems(content.apis)) {
    lines.push(
      markdownTable(
        ['Method', 'Endpoint', 'Purpose'],
        content.apis.map((api) => [api.method, api.endpoint, api.purpose])
      )
    );
  } else {
    lines.push('To be confirmed');
  }

  lines.push('', '## 5. Validation Rules', '', markdownBullets(content.validationRules));

  lines.push('', '## 6. Processing Flow', '');
  const flows = normalizeFlows(content.processingFlow);
  if (!flows.length) {
    lines.push('To be confirmed');
  } else {
    flows.forEach((flow, index) => {
      if (flow.name) {
        lines.push(`### ${index + 1}. ${flow.name}`, '');
      }
      flow.steps.forEach((step, stepIndex) => {
        lines.push(`${stepIndex + 1}. ${step}`);
      });
      lines.push('');
    });
  }

  // Omit Integrations when the implementation has no confirmed external dependency.
  if (hasItems(content.integrations)) {
    lines.push('## 7. Integrations', '');
    lines.push(
      markdownTable(
        ['Service', 'Communication', 'Purpose'],
        content.integrations.map((item) => [item.service, item.communication, item.purpose])
      )
    );
    lines.push('');
  }

  lines.push('## 8. Error Handling', '', markdownBullets(content.errorHandling), '');

  // Omit Security when no confirmed auth, access, or sensitive-data handling exists.
  if (hasItems(content.security)) {
    lines.push('## 9. Security', '', markdownBullets(content.security), '');
  }

  return `${lines.join('\n').replace(/\n{3,}/g, '\n\n').trim()}\n`;
}

/**
 * Converts validated TDD JSON into Word and Markdown files.
 * Markdown is the rule output; Word keeps the existing branded hand-off format.
 */
async function generateTdd(content, outputPath) {
  const errors = validateTdd(content);
  if (errors.length) {
    const err = new Error(`Invalid tdd content:\n- ${errors.join('\n- ')}`);
    err.validationErrors = errors;
    throw err;
  }

  const children = [
    ...titleBlock({
      title: content.title,
    }),

    heading1('1. Purpose'),
    bodyText(purposeSummary(content.purpose)),
    ...(purposeObjective(content.purpose) ? [bodyText(purposeObjective(content.purpose))] : []),

    heading1('2. Business Rules'),
    ...renderBulletSection(content.businessRules),

    heading1('3. Database Design'),
    ...(hasItems(content.database)
      ? [
          createTable(
            ['Table', 'Operation', 'Purpose'],
            content.database.map((row) => [row.table, row.operation, row.purpose])
          ),
        ]
      : [mutedText('To be confirmed')]),

    heading1('4. API Design'),
    ...(hasItems(content.apis)
      ? [
          createTable(
            ['Method', 'Endpoint', 'Purpose'],
            content.apis.map((api) => [api.method, api.endpoint, api.purpose])
          ),
        ]
      : [mutedText('To be confirmed')]),

    heading1('5. Validation Rules'),
    ...renderBulletSection(content.validationRules),

    heading1('6. Processing Flow'),
    ...renderWordFlows(content.processingFlow),
  ];

  if (hasItems(content.integrations)) {
    children.push(
      heading1('7. Integrations'),
      createTable(
        ['Service', 'Communication', 'Purpose'],
        content.integrations.map((item) => [item.service, item.communication, item.purpose])
      )
    );
  }

  children.push(heading1('8. Error Handling'), ...renderBulletSection(content.errorHandling));

  if (hasItems(content.security)) {
    children.push(heading1('9. Security'), ...renderBulletSection(content.security));
  }

  const doc = new Document({
    ...documentChrome({ title: content.title }),
    sections: [
      {
        properties: {
          page: {
            size: {
              width: PAGE.width,
              height: PAGE.height,
            },
            margin: {
              top: PAGE.margin,
              right: PAGE.margin,
              bottom: PAGE.margin,
              left: PAGE.margin,
            },
          },
        },
        children,
      },
    ],
  });

  const docxPath = await saveDocument(doc, outputPath);

  // Keep a Markdown twin so the generated artifact matches the TDD rule output format.
  const markdownPath = docxPath.replace(/\.docx$/i, '.md');
  fs.mkdirSync(path.dirname(markdownPath), { recursive: true });
  fs.writeFileSync(markdownPath, renderMarkdown(content), 'utf8');

  return { docxPath, markdownPath };
}

module.exports = {
  generateTdd,
  renderMarkdown,
};
