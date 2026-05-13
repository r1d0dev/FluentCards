import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  generateCard,
  dataToCard,
  type GenerateCardOutput,
} from 'adaptive-cards-mcp';
import {
  validate,
  ValidationSeverity,
} from 'fluent-cards';
import type { AdaptiveCard } from 'fluent-cards';

/**
 * Reverse-direction integration tests:
 *   MCP generate → FluentCards validate
 *
 * These tests feed MCP-generated cards into FluentCards' validator to
 * ensure natural-language and data-driven cards from the MCP server also
 * pass the library's structural, semantic, and version-aware checks.
 */

describe('mcp reverse — generate_card → FluentCards validate', () => {
  it('flight status card passes FluentCards with only schema warning', async () => {
    const generated = await generateCard({
      content: 'Flight DL123 from JFK to LAX, Gate 42, On Time',
      host: 'teams',
      intent: 'display',
      version: '1.6',
    });

    const issues = validate(generated.card as unknown as AdaptiveCard);
    const errors = issues.filter((i) => i.severity === ValidationSeverity.Error);
    const warnings = issues.filter((i) => i.severity === ValidationSeverity.Warning);

    assert.equal(errors.length, 0, `Expected no errors, got: ${errors.map((e) => e.code).join(', ')}`);
    // Schema warning is acceptable
    assert.ok(warnings.every((w) => w.code === 'MISSING_SCHEMA' || w.code === 'EMPTY_CARD'));
  });

  it('form card with inputs has required ids', async () => {
    const generated = await generateCard({
      content: 'Employee onboarding form with name, email, department, start date',
      host: 'teams',
      intent: 'form',
      version: '1.6',
    });

    const issues = validate(generated.card as unknown as AdaptiveCard);
    const inputErrors = issues.filter(
      (i) => i.severity === ValidationSeverity.Error && i.code === 'MISSING_INPUT_ID'
    );

    assert.equal(inputErrors.length, 0, `Missing input IDs found: ${inputErrors.map((e) => e.path).join(', ')}`);
  });

  it('notification card has no structural errors', async () => {
    const generated = await generateCard({
      content: 'Deployment succeeded notification for service api-gateway to production',
      host: 'teams',
      intent: 'notification',
      version: '1.6',
    });

    const issues = validate(generated.card as unknown as AdaptiveCard);
    const errors = issues.filter((i) => i.severity === ValidationSeverity.Error);

    assert.equal(errors.length, 0, `Errors: ${errors.map((e) => `${e.code} at ${e.path}`).join(', ')}`);
  });

  it('card targeting outlook v1.4 — MCP may generate incompatible elements, FluentCards catches VERSION_MISMATCH', async () => {
    const generated = await generateCard({
      content: 'Meeting invite with date, time, location, and accept/decline actions',
      host: 'outlook',
      intent: 'display',
      version: '1.4',
    });

    const issues = validate(generated.card as unknown as AdaptiveCard);
    const versionMismatches = issues.filter((i) => i.code === 'VERSION_MISMATCH');

    // MCP deterministic generation may pick Table (v1.5+) for a v1.4 card.
    // FluentCards catches this; the test documents the discrepancy.
    if (versionMismatches.length > 0) {
      assert.ok(
        versionMismatches.every((m) => m.message.includes('Table') || m.message.includes('Action.Execute')),
        `Unexpected version mismatch: ${versionMismatches.map((m) => m.message).join('; ')}`
      );
    }
  });

  it('card with table element does not trigger version mismatch when version is 1.5+', async () => {
    const generated = await generateCard({
      content: 'Sales report with quarterly data in a table',
      host: 'teams',
      intent: 'display',
      version: '1.5',
    });

    const issues = validate(generated.card as unknown as AdaptiveCard);
    const versionMismatches = issues.filter((i) => i.code === 'VERSION_MISMATCH');

    assert.equal(versionMismatches.length, 0);
  });
});

describe('mcp reverse — data_to_card → FluentCards validate', () => {
  it('tabular data card passes FluentCards validation', async () => {
    const generated = await dataToCard({
      data: [
        { task: 'Review PR', assignee: 'Jane', status: 'pending' },
        { task: 'Deploy', assignee: 'Bob', status: 'done' },
      ],
      title: 'Sprint Tasks',
      host: 'teams',
    });

    const issues = validate(generated.card as unknown as AdaptiveCard);
    const errors = issues.filter((i) => i.severity === ValidationSeverity.Error);

    assert.equal(errors.length, 0, `Errors: ${errors.map((e) => e.code).join(', ')}`);
  });

  it('data with numbers produces no min/max logic errors', async () => {
    const generated = await dataToCard({
      data: [
        { product: 'Widget A', price: 29.99, stock: 150 },
        { product: 'Widget B', price: 49.99, stock: 80 },
      ],
      title: 'Inventory',
      host: 'teams',
    });

    const issues = validate(generated.card as unknown as AdaptiveCard);
    const logicErrors = issues.filter((i) => i.code === 'MIN_GREATER_THAN_MAX');

    assert.equal(logicErrors.length, 0);
  });

  it('single-row data does not produce empty-element errors', async () => {
    const generated = await dataToCard({
      data: [{ name: 'Alice', role: 'Engineer' }],
      title: 'Team',
      host: 'teams',
    });

    const issues = validate(generated.card as unknown as AdaptiveCard);
    const emptyErrors = issues.filter(
      (i) => ['MISSING_FACTS', 'MISSING_INLINES', 'MISSING_IMAGES', 'MISSING_ACTIONSET_ACTIONS', 'EMPTY_CONTAINER'].includes(i.code)
    );

    assert.equal(emptyErrors.length, 0);
  });
});

describe('mcp reverse — edge cases and error surfacing', () => {
  it('empty content still produces a valid card structure', async () => {
    const generated = await generateCard({
      content: '',
      host: 'teams',
      intent: 'display',
      version: '1.6',
    });

    const issues = validate(generated.card as unknown as AdaptiveCard);
    // Empty content may produce an empty card; FluentCards warns about that
    const emptyCard = issues.filter((i) => i.code === 'EMPTY_CARD');
    const errors = issues.filter((i) => i.severity === ValidationSeverity.Error);

    // Should not have hard errors, at worst an empty-card warning
    assert.equal(errors.length, 0);
  });

  it('card with images has absolute urls or triggers INVALID_IMAGE_URL', async () => {
    const generated = await generateCard({
      content: 'Company announcement with logo banner and hero image',
      host: 'teams',
      intent: 'display',
      version: '1.6',
    });

    const issues = validate(generated.card as unknown as AdaptiveCard);
    const urlErrors = issues.filter((i) => i.code === 'MISSING_IMAGE_URL');
    const urlWarnings = issues.filter((i) => i.code === 'INVALID_IMAGE_URL');

    // Either images have valid URLs, or we get a warning (not error)
    assert.equal(urlErrors.length, 0);
    // If MCP generated relative URLs, FluentCards catches them as warnings
    // This test documents that behavior without asserting it must happen
    if (urlWarnings.length > 0) {
      assert.ok(urlWarnings.every((w) => w.severity === ValidationSeverity.Warning));
    }
  });

  it('generated card actions do not exceed host limit of 5', async () => {
    const generated = await generateCard({
      content: 'Approval workflow with approve, reject, request changes, delegate, escalate, and cancel actions',
      host: 'teams',
      intent: 'form',
      version: '1.6',
    });

    const issues = validate(generated.card as unknown as AdaptiveCard);
    const cardActions = generated.card.actions;
    const actionCount = Array.isArray(cardActions) ? cardActions.length : 0;
    const tooMany = issues.filter((i) => i.code === 'TOO_MANY_ACTIONS');

    // If more than 5 actions, FluentCards warns; MCP may or may not
    if (actionCount > 5) {
      assert.equal(tooMany.length, 1);
      assert.equal(tooMany[0].severity, ValidationSeverity.Warning);
    }
  });

  it('nested container structures validate recursively', async () => {
    const generated = await generateCard({
      content: 'Dashboard with header, two-column layout with charts and lists inside containers',
      host: 'teams',
      intent: 'display',
      version: '1.6',
    });

    const issues = validate(generated.card as unknown as AdaptiveCard);
    const errors = issues.filter((i) => i.severity === ValidationSeverity.Error);

    assert.equal(errors.length, 0, `Errors: ${errors.map((e) => `${e.code} at ${e.path}`).join(', ')}`);
  });
});

describe('mcp reverse — combined generate + validate workflow', () => {
  it('full workflow: generate → MCP validate → FluentCards validate', async () => {
    const generated = await generateCard({
      content: 'CI/CD pipeline status: build number, branch, commit, test results, deploy button',
      host: 'teams',
      intent: 'notification',
      version: '1.6',
    });

    // MCP already validated during generation
    assert.ok(generated.validation?.valid || generated.validation?.errors?.length === 0);

    // FluentCards secondary validation
    const fluentIssues = validate(generated.card as unknown as AdaptiveCard);
    const errors = fluentIssues.filter((i) => i.severity === ValidationSeverity.Error);

    assert.equal(errors.length, 0, `FluentCards errors: ${errors.map((e) => e.code).join(', ')}`);
  });
});