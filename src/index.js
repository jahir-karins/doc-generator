/**
 * Public API for doc-generator.
 * Register document types here so CLI and other callers share one entry point.
 */
const path = require('path');
const { generateTdd } = require('./generators/tdd');

const GENERATORS = {
  tdd: generateTdd,
  // Alias keeps older generate commands working after the TDD contract switch.
  'backend-design': generateTdd,
};

function listTypes() {
  return Object.keys(GENERATORS);
}

/**
 * Picks the right generator by type and writes TDD files under outputDir.
 * File name defaults to a slug of the document title when not provided.
 */
async function generate({ type, content, outputDir = 'output', fileName }) {
  const generator = GENERATORS[type];
  if (!generator) {
    throw new Error(
      `Unknown document type "${type}". Supported: ${listTypes().join(', ')}`
    );
  }

  const safeTitle = String(content.title || type)
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-|-$/g, '');

  const finalName = fileName || `${safeTitle || type}.docx`;
  const outputPath = path.resolve(outputDir, finalName.endsWith('.docx') ? finalName : `${finalName}.docx`);

  return generator(content, outputPath);
}

module.exports = {
  generate,
  listTypes,
  GENERATORS,
};
