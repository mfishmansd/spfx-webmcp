import { Validator, type OutputUnit, type Schema } from '@cfworker/json-schema';
import { ToolRegistrationError } from './errors';
import type { ToolInputSchema } from './types';

export type InputValidator = (input: unknown) => string | undefined;

const MAX_REPORTED_ERRORS = 5;

// These only report that something nested failed, and the nested error is reported as well.
const CONTAINER_KEYWORDS: ReadonlySet<string> = new Set(['properties', 'items', 'prefixItems', '$ref']);

/**
 * Compiles a schema into a validator that returns a description of the problems, or `undefined`.
 * Uses an interpreting validator because code-generating ones need `unsafe-eval` in the page's CSP.
 */
export function compileSchema(toolName: string, schema: ToolInputSchema): InputValidator {
  if (typeof schema !== 'object' || schema === null || schema.type !== 'object') {
    throw new ToolRegistrationError(`Tool "${toolName}" needs an inputSchema with type "object".`);
  }

  let validator: Validator;
  try {
    const copy = JSON.parse(JSON.stringify(schema)) as Schema;
    validator = new Validator(copy, '2020-12', false);
    // References are resolved on first use, so run once to surface broken ones at registration.
    validator.validate({});
  } catch {
    throw new ToolRegistrationError(`Tool "${toolName}" has an inputSchema that is not valid JSON Schema.`);
  }

  return (input) => {
    const result = validator.validate(input);
    return result.valid ? undefined : describe(result.errors);
  };
}

function describe(errors: readonly OutputUnit[]): string {
  const specific = errors.filter((error) => !CONTAINER_KEYWORDS.has(error.keyword));
  const messages = (specific.length > 0 ? specific : errors).map((error) => {
    const path = error.instanceLocation.replace(/^#\/?/, '').replace(/\//g, '.');
    return path ? `${path}: ${error.error}` : error.error;
  });
  return Array.from(new Set(messages)).slice(0, MAX_REPORTED_ERRORS).join(' ');
}
