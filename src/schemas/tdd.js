/**
 * Validates Technical Design Document JSON before Word/Markdown generation.
 * Shape follows the current Cursor TDD rule so incomplete or invented
 * sections fail early instead of producing a non-matching document.
 */

const REQUIRED_TOP_LEVEL = [
  'title',
  'purpose',
  'businessRules',
  'database',
  'apis',
  'validationRules',
  'processingFlow',
  'errorHandling',
];

const DATABASE_OPERATIONS = ['CREATE', 'UPDATE', 'READ', 'DELETE'];

function assert(condition, message, errors) {
  if (!condition) errors.push(message);
}

function isNonEmptyString(value) {
  return typeof value === 'string' && value.trim().length > 0;
}

/**
 * Purpose may be a short paragraph or a summary plus primary objective.
 * Both forms keep the document concise without forcing unused metadata.
 */
function validatePurpose(purpose, errors) {
  if (isNonEmptyString(purpose)) return;

  assert(purpose && typeof purpose === 'object' && !Array.isArray(purpose), 'purpose must be a string or object', errors);
  if (!purpose || typeof purpose !== 'object' || Array.isArray(purpose)) return;

  assert(isNonEmptyString(purpose.summary), 'purpose.summary is required', errors);
  if (purpose.objective != null) {
    assert(isNonEmptyString(purpose.objective), 'purpose.objective must be a non-empty string when provided', errors);
  }
}

/**
 * Operation values stay limited to the TDD table contract.
 * Combined values such as "CREATE / UPDATE" are allowed when one table has multiple confirmed operations.
 */
function isValidOperation(operation) {
  if (!isNonEmptyString(operation)) return false;
  const parts = operation.split('/').map((part) => part.trim().toUpperCase());
  return parts.length > 0 && parts.every((part) => DATABASE_OPERATIONS.includes(part));
}

function validateStringList(value, fieldName, errors, { required = false } = {}) {
  if (value == null) {
    if (required) errors.push(`Missing required field: ${fieldName}`);
    return;
  }

  assert(Array.isArray(value), `${fieldName} must be an array`, errors);
  if (!Array.isArray(value)) return;

  value.forEach((item, index) => {
    assert(isNonEmptyString(item), `${fieldName}[${index}] must be a non-empty string`, errors);
  });
}

/**
 * Processing flow accepts a single numbered list or named flows.
 * Cron-only modules and multi-entry features both need a traceable step sequence.
 */
function validateProcessingFlow(processingFlow, errors) {
  assert(Array.isArray(processingFlow), 'processingFlow must be an array', errors);
  if (!Array.isArray(processingFlow)) return;

  processingFlow.forEach((item, index) => {
    if (isNonEmptyString(item)) return;

    assert(item && typeof item === 'object', `processingFlow[${index}] must be a step string or flow object`, errors);
    if (!item || typeof item !== 'object') return;

    assert(isNonEmptyString(item.name), `processingFlow[${index}].name is required`, errors);
    assert(Array.isArray(item.steps) && item.steps.length, `processingFlow[${index}].steps must be a non-empty array`, errors);
    (item.steps || []).forEach((step, stepIndex) => {
      assert(
        isNonEmptyString(step),
        `processingFlow[${index}].steps[${stepIndex}] must be a non-empty string`,
        errors
      );
    });
  });
}

/**
 * Validates TDD content shape.
 * Integrations and security stay optional because the TDD rule omits them when not applicable.
 */
function validateTdd(content) {
  const errors = [];

  assert(content && typeof content === 'object', 'Content must be a JSON object', errors);
  if (errors.length) return errors;

  REQUIRED_TOP_LEVEL.forEach((key) => {
    assert(content[key] != null, `Missing required field: ${key}`, errors);
  });

  if (content.title != null) {
    assert(isNonEmptyString(content.title), 'title must be a non-empty string', errors);
  }

  if (content.purpose != null) {
    validatePurpose(content.purpose, errors);
  }

  validateStringList(content.businessRules, 'businessRules', errors);
  validateStringList(content.validationRules, 'validationRules', errors);
  validateStringList(content.errorHandling, 'errorHandling', errors);

  if (content.database != null) {
    assert(Array.isArray(content.database), 'database must be an array of { table, operation, purpose }', errors);
    // Skip row checks when the old nested tables object is supplied.
    if (Array.isArray(content.database)) {
      content.database.forEach((row, index) => {
        assert(row && typeof row === 'object', `database[${index}] must be an object`, errors);
        if (!row || typeof row !== 'object') return;
        assert(isNonEmptyString(row.table), `database[${index}].table is required`, errors);
        assert(isValidOperation(row.operation), `database[${index}].operation must use CREATE, UPDATE, READ, and/or DELETE`, errors);
        assert(isNonEmptyString(row.purpose), `database[${index}].purpose is required`, errors);
      });
    }
  }

  if (content.apis != null) {
    assert(Array.isArray(content.apis), 'apis must be an array of { method, endpoint, purpose }', errors);
    if (Array.isArray(content.apis)) {
      content.apis.forEach((api, index) => {
        assert(api && typeof api === 'object', `apis[${index}] must be an object`, errors);
        if (!api || typeof api !== 'object') return;
        assert(isNonEmptyString(api.method), `apis[${index}].method is required`, errors);
        assert(isNonEmptyString(api.endpoint), `apis[${index}].endpoint is required`, errors);
        assert(isNonEmptyString(api.purpose), `apis[${index}].purpose is required`, errors);
      });
    }
  }

  if (content.processingFlow != null) {
    validateProcessingFlow(content.processingFlow, errors);
  }

  if (content.integrations != null) {
    assert(Array.isArray(content.integrations), 'integrations must be an array', errors);
    if (Array.isArray(content.integrations)) {
      content.integrations.forEach((item, index) => {
        assert(item && typeof item === 'object', `integrations[${index}] must be an object`, errors);
        if (!item || typeof item !== 'object') return;
        assert(isNonEmptyString(item.service), `integrations[${index}].service is required`, errors);
        assert(
          isNonEmptyString(item.communication),
          `integrations[${index}].communication is required`,
          errors
        );
        assert(isNonEmptyString(item.purpose), `integrations[${index}].purpose is required`, errors);
      });
    }
  }

  if (content.security != null) {
    validateStringList(content.security, 'security', errors);
  }

  return errors;
}

module.exports = {
  validateTdd,
};
