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
  DOCUMENT_NUMBERING,
  heading1,
  heading2,
  bodyText,
  bulletList,
  numberedList,
  mutedText,
  titleBlock,
  createTable,
  documentChrome,
  pageProperties,
  saveDocument,
} = require('../styles');
const { validateTdd } = require('../schemas/tdd');

const DATABASE_COLUMN_WIDTHS = [0.24, 0.26, 0.5];
const API_COLUMN_WIDTHS = [0.14, 0.4, 0.46];
const INTEGRATION_COLUMN_WIDTHS = [0.24, 0.38, 0.38];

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
 * Assigns sequential section numbers as optional sections are included or omitted.
 * This keeps Error Handling and Security from jumping over a missing Integrations section.
 */
function createSectionNumberer() {
  let sectionNumber = 0;
  return (title) => {
    sectionNumber += 1;
    return `${sectionNumber}. ${title}`;
  };
}

/**
 * Renders required bullet sections.
 * Empty confirmed content is marked To be confirmed instead of inventing rules.
 */
function renderBulletSection(items) {
  if (!hasItems(items)) return [mutedText('To be confirmed')];
  return bulletList(items);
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
      // Flow titles stay unnumbered so they do not collide with the step list.
      blocks.push(heading2(flow.name));
    }
    blocks.push(...numberedList(flow.steps, index));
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
  const nextSection = createSectionNumberer();
  const lines = [`# ${content.title}`, '', `## ${nextSection('Purpose')}`, '', purposeSummary(content.purpose)];

  const objective = purposeObjective(content.purpose);
  if (objective) {
    lines.push('', objective);
  }

  lines.push('', `## ${nextSection('Business Rules')}`, '', markdownBullets(content.businessRules));

  lines.push('', `## ${nextSection('Database Design')}`, '');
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

  lines.push('', `## ${nextSection('API Design')}`, '');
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

  lines.push('', `## ${nextSection('Validation Rules')}`, '', markdownBullets(content.validationRules));

  lines.push('', `## ${nextSection('Processing Flow')}`, '');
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
    lines.push(`## ${nextSection('Integrations')}`, '');
    lines.push(
      markdownTable(
        ['Service', 'Communication', 'Purpose'],
        content.integrations.map((item) => [item.service, item.communication, item.purpose])
      )
    );
    lines.push('');
  }

  lines.push(`## ${nextSection('Error Handling')}`, '', markdownBullets(content.errorHandling), '');

  // Omit Security when no confirmed auth, access, or sensitive-data handling exists.
  if (hasItems(content.security)) {
    lines.push(`## ${nextSection('Security')}`, '', markdownBullets(content.security), '');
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

  const nextSection = createSectionNumberer();
  const chrome = documentChrome({ title: content.title });

  const children = [
    ...titleBlock({
      title: content.title,
    }),

    heading1(nextSection('Purpose')),
    bodyText(purposeSummary(content.purpose)),
    ...(purposeObjective(content.purpose) ? [bodyText(purposeObjective(content.purpose))] : []),

    heading1(nextSection('Business Rules')),
    ...renderBulletSection(content.businessRules),

    heading1(nextSection('Database Design')),
    ...(hasItems(content.database)
      ? [
          createTable(
            ['Table', 'Operation', 'Purpose'],
            content.database.map((row) => [row.table, row.operation, row.purpose]),
            { columnWidths: DATABASE_COLUMN_WIDTHS }
          ),
        ]
      : [mutedText('To be confirmed')]),

    heading1(nextSection('API Design')),
    ...(hasItems(content.apis)
      ? [
          createTable(
            ['Method', 'Endpoint', 'Purpose'],
            content.apis.map((api) => [api.method, api.endpoint, api.purpose]),
            { columnWidths: API_COLUMN_WIDTHS }
          ),
        ]
      : [mutedText('To be confirmed')]),

    heading1(nextSection('Validation Rules')),
    ...renderBulletSection(content.validationRules),

    heading1(nextSection('Processing Flow')),
    ...renderWordFlows(content.processingFlow),
  ];

  if (hasItems(content.integrations)) {
    children.push(
      heading1(nextSection('Integrations')),
      createTable(
        ['Service', 'Communication', 'Purpose'],
        content.integrations.map((item) => [item.service, item.communication, item.purpose]),
        { columnWidths: INTEGRATION_COLUMN_WIDTHS }
      )
    );
  }

  children.push(heading1(nextSection('Error Handling')), ...renderBulletSection(content.errorHandling));

  if (hasItems(content.security)) {
    children.push(heading1(nextSection('Security')), ...renderBulletSection(content.security));
  }

  const doc = new Document({
    numbering: DOCUMENT_NUMBERING,
    sections: [
      {
        // Footers belong on the section. The title header stays empty so it does not repeat on every page.
        headers: chrome.headers,
        footers: chrome.footers,
        properties: pageProperties(),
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
