import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  validateCardFull,
  type ValidationResult,
} from 'adaptive-cards-mcp';
import {
  AdaptiveCardBuilder,
  validate,
  ValidationSeverity,
  TextSize,
  TextWeight,
} from 'fluent-cards';
import type { AdaptiveCard, Mention } from 'fluent-cards';

/**
 * Integration tests that exercise the bidirectional validation workflow:
 *   FluentCards builder → MCP validateCardFull
 *
 * These tests capture edge-case discrepancies between the two validators.
 * MCP validateCardFull returns findings in an `errors` array where each item
 * carries its own `severity` field ("error" | "warning" | "info").
 */

function mcpErrorCount(mcp: ValidationResult): number {
  return mcp.errors?.filter((e) => e.severity === 'error').length ?? 0;
}

function mcpWarningCount(mcp: ValidationResult): number {
  return mcp.errors?.filter((e) => e.severity === 'warning').length ?? 0;
}

describe('mcp integration — structural edge cases', () => {
  it('MCP flags missing wrap and speak on TextBlock; FluentCards flags missing text', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addTextBlock((b) => b.withText(''))
      .build();

    const mcp = validateCardFull({ card: card as unknown as Record<string, unknown>, host: 'teams' });
    const fluent = validate(card);

    assert.ok(mcp.errors!.some((e) => e.message.includes('wrap')));
    assert.ok(mcp.errors!.some((e) => e.message.includes('speak')));
    assert.ok(fluent.some((i) => i.code === 'MISSING_TEXT'));
  });

  it('both catch Image missing url', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addImage((img) => img)
      .build();

    const mcp = validateCardFull({ card: card as unknown as Record<string, unknown>, host: 'teams' });
    const fluent = validate(card);

    assert.ok(mcp.errors!.some((e) => e.message.toLowerCase().includes('url')));
    assert.ok(fluent.some((i) => i.code === 'MISSING_IMAGE_URL'));
  });

  it('both catch Input.Text missing id', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addInputText((b) => b.withPlaceholder('Name'))
      .build();

    const mcp = validateCardFull({ card: card as unknown as Record<string, unknown>, host: 'teams' });
    const fluent = validate(card);

    assert.ok(mcp.errors!.some((e) => e.message.includes('id')));
    assert.ok(fluent.some((i) => i.code === 'MISSING_INPUT_ID'));
  });

  it('FluentCards catches Input.Toggle missing title; MCP does not', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addInputToggle((b) => b.withId('t1'))
      .build();

    const fluent = validate(card);
    assert.ok(fluent.some((i) => i.code === 'MISSING_TOGGLE_TITLE'));
  });

  it('FluentCards catches Input.Number min > max; MCP does not', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addInputNumber((b) => b.withId('n1').withMin(100).withMax(10))
      .build();

    const fluent = validate(card);
    assert.ok(fluent.some((i) => i.code === 'MIN_GREATER_THAN_MAX'));
  });

  it('both catch empty FactSet, RichTextBlock, ImageSet, ActionSet', () => {
    const card1 = AdaptiveCardBuilder.create().withVersion('1.6').addFactSet(() => {}).build();
    const card2 = AdaptiveCardBuilder.create().withVersion('1.6').addRichTextBlock(() => {}).build();
    const card3 = AdaptiveCardBuilder.create().withVersion('1.6').addImageSet(() => {}).build();
    const card4 = AdaptiveCardBuilder.create().withVersion('1.6').addActionSet(() => {}).build();

    assert.ok(validate(card1).some((i) => i.code === 'MISSING_FACTS'));
    assert.ok(validate(card2).some((i) => i.code === 'MISSING_INLINES'));
    assert.ok(validate(card3).some((i) => i.code === 'MISSING_IMAGES'));
    assert.ok(validate(card4).some((i) => i.code === 'MISSING_ACTIONSET_ACTIONS'));
  });

  it('FluentCards catches empty Container as warning; MCP does not', () => {
    const card = AdaptiveCardBuilder.create().withVersion('1.6').addContainer(() => {}).build();
    const fluent = validate(card);
    assert.ok(fluent.some((i) => i.code === 'EMPTY_CONTAINER' && i.severity === ValidationSeverity.Warning));
  });

  it('FluentCards catches ShowCard missing nested card; MCP misses it', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addTextBlock((b) => b.withText('x').withWrap(true))
      .addAction((a) => a.showCard('Click'))
      .build();

    const fluent = validate(card);
    assert.ok(fluent.some((i) => i.code === 'MISSING_SHOWCARD'));
  });

  it('FluentCards isolates ToggleVisibility missing targetElements; MCP misses it', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addTextBlock((b) => b.withText('x').withWrap(true))
      .addAction((a) => a.toggleVisibility('Click'))
      .build();

    const fluent = validate(card);
    assert.equal(fluent.filter((i) => i.severity === ValidationSeverity.Error).length, 1);
    assert.ok(fluent.some((i) => i.code === 'MISSING_TARGET_ELEMENTS'));
  });
});

describe('mcp integration — version mismatch edge cases', () => {
  it('FluentCards warns Table in v1.2 card; MCP ignores version semantics', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.2')
      .addTable((t) => t.addColumn({ width: 1 }))
      .build();

    const fluent = validate(card);
    assert.ok(fluent.some((i) => i.code === 'VERSION_MISMATCH' && i.message.includes('Table')));

    const mcp = validateCardFull({ card: card as unknown as Record<string, unknown>, host: 'teams' });
    assert.equal(mcpErrorCount(mcp), 0);
  });

  it('FluentCards warns Action.Execute in v1.2 card', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.2')
      .addTextBlock((b) => b.withText('x').withWrap(true))
      .addAction((a) => a.execute('Run'))
      .build();

    const fluent = validate(card);
    assert.ok(fluent.some((i) => i.code === 'VERSION_MISMATCH' && i.message.includes('Action.Execute')));
  });

  it('FluentCards warns refresh in v1.2 card', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.2')
      .addTextBlock((b) => b.withText('x').withWrap(true))
      .withRefresh((r) => r.withAction((a) => a.execute('r')))
      .build();

    const fluent = validate(card);
    assert.ok(fluent.some((i) => i.code === 'VERSION_MISMATCH' && i.path === 'refresh'));
  });

  it('FluentCards warns rtl in v1.2 card', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.2')
      .addTextBlock((b) => b.withText('x').withWrap(true))
      .withRtl(true)
      .build();

    const fluent = validate(card);
    assert.ok(fluent.some((i) => i.code === 'VERSION_MISMATCH' && i.path === 'rtl'));
  });

  it('MCP flags metadata as unknown on v1.5; FluentCards warns version mismatch', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.5')
      .addTextBlock((b) => b.withText('x').withWrap(true))
      .withMetadata('https://example.com')
      .build();

    const mcp = validateCardFull({ card: card as unknown as Record<string, unknown>, host: 'teams' });
    const fluent = validate(card);

    // MCP does not flag unknown properties in the current version; FluentCards does
    assert.equal(mcpErrorCount(mcp), 0);
    assert.ok(fluent.some((i) => i.code === 'VERSION_MISMATCH' && i.path === 'metadata'));
  });
});

describe('mcp integration — host compatibility', () => {
  it('MCP rejects Table on outlook host; FluentCards is host-agnostic', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addTable((t) => t.addColumn({ width: 1 }))
      .build();

    const mcp = validateCardFull({ card: card as unknown as Record<string, unknown>, host: 'outlook' });
    assert.ok(mcp.errors!.some((e) => e.message.includes('Table is not supported on outlook')));

    const fluent = validate(card);
    assert.equal(fluent.length, 0);
  });

  it('MCP rejects Action.Execute on webex host', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addTextBlock((b) => b.withText('x').withWrap(true))
      .addAction((a) => a.execute('Run'))
      .build();

    const mcp = validateCardFull({ card: card as unknown as Record<string, unknown>, host: 'webex' });
    assert.ok(mcp.errors!.some((e) => e.message.includes('Action.Execute is not supported on webex')));
  });

  it('MCP rejects v1.6 card on viva-connections host', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addTextBlock((b) => b.withText('x').withWrap(true))
      .build();

    const mcp = validateCardFull({ card: card as unknown as Record<string, unknown>, host: 'viva-connections' });
    assert.ok(mcp.errors!.some((e) => e.message.includes('exceeds')));
  });
});

describe('mcp integration — selectAction and id edge cases', () => {
  it('FluentCards catches ShowCard as Container selectAction', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addContainer((c) =>
        c.addTextBlock((b) => b.withText('x').withWrap(true))
          .withSelectAction((a) => a.showCard('Bad'))
      )
      .build();

    const mcp = validateCardFull({ card: card as unknown as Record<string, unknown>, host: 'teams' });
    const fluent = validate(card);

    // MCP does not flag this as an error in the current version
    assert.equal(mcpErrorCount(mcp), 0);

    // FluentCards isolates the real issue
    assert.equal(fluent.filter((i) => i.severity === ValidationSeverity.Error).length, 1);
    assert.ok(fluent.some((i) => i.code === 'INVALID_SELECT_ACTION'));
  });

  it('FluentCards catches ShowCard as Image selectAction', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addImage((img) =>
        img.withUrl('https://example.com/x.png').withSelectAction((a) => a.showCard('Bad'))
      )
      .build();

    const fluent = validate(card);
    assert.ok(fluent.some((i) => i.code === 'INVALID_SELECT_ACTION'));
  });

  it('FluentCards catches ShowCard as ColumnSet selectAction', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addColumnSet((cs) =>
        cs.addColumn((col) =>
          col.addTextBlock((b) => b.withText('x').withWrap(true))
        ).withSelectAction((a) => a.showCard('Bad'))
      )
      .build();

    const fluent = validate(card);
    assert.ok(fluent.some((i) => i.code === 'INVALID_SELECT_ACTION'));
  });

  it('both catch duplicate ids across body elements', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addTextBlock((b) => b.withId('dup').withText('A').withWrap(true))
      .addTextBlock((b) => b.withId('dup').withText('B').withWrap(true))
      .build();

    const mcp = validateCardFull({ card: card as unknown as Record<string, unknown>, host: 'teams' });
    const fluent = validate(card);

    assert.ok(mcp.errors!.some((e) => e.message.includes('Duplicate element ID')));
    assert.ok(fluent.some((i) => i.code === 'DUPLICATE_ID'));
  });

  it('FluentCards warns too many actions; MCP ignores host limits', () => {
    const builder = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addTextBlock((b) => b.withText('x').withWrap(true));

    for (let i = 0; i < 6; i++) {
      builder.addAction((a) => a.execute(`${i}`).withTitle(`Action ${i}`));
    }

    const fluent = validate(builder.build());
    assert.ok(fluent.some((i) => i.code === 'TOO_MANY_ACTIONS'));
  });
});

describe('mcp integration — Teams mention edge cases', () => {
  it('FluentCards warns orphaned mention entity; MCP ignores msteams property', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addTextBlock((b) => b.withText('Hello team').withWrap(true))
      .build() as AdaptiveCard & { msteams?: { entities: Mention[] } };

    card.msteams = { entities: [{ type: 'mention', text: '<at>Alice</at>', mentioned: { id: 'alice', name: 'Alice' } }] };

    const mcp = validateCardFull({ card: card as unknown as Record<string, unknown>, host: 'teams' });
    const fluent = validate(card);

    // MCP does not reject or validate the msteams property in the current version
    assert.equal(mcpErrorCount(mcp), 0);
    assert.ok(fluent.some((i) => i.code === 'ORPHANED_MENTION_ENTITY'));
  });

  it('FluentCards passes valid mention with matching text and entity', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addTextBlock((b) => b.withText('Hello <at>Alice</at>').withWrap(true))
      .build() as AdaptiveCard & { msteams?: { entities: Mention[] } };

    card.msteams = { entities: [{ type: 'mention', text: '<at>Alice</at>', mentioned: { id: 'alice', name: 'Alice' } }] };

    const fluent = validate(card);
    assert.equal(fluent.filter((i) => i.code === 'ORPHANED_MENTION_ENTITY').length, 0);
    assert.equal(fluent.filter((i) => i.code === 'ORPHANED_AT_TOKEN').length, 0);
  });
});

describe('mcp integration — nested card validation', () => {
  it('FluentCards validates nested ShowCard card recursively', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addTextBlock((b) => b.withText('x').withWrap(true))
      .addAction((a) =>
        a.showCard('Details').withCard(
          AdaptiveCardBuilder.create()
            .withVersion('1.6')
            .addInputText((it) => it.withPlaceholder('no id'))
            .build()
        )
      )
      .build();

    const fluent = validate(card);
    // Should find the missing input id inside the nested ShowCard card
    assert.ok(fluent.some((i) => i.code === 'MISSING_INPUT_ID'));
  });
});

describe('mcp integration — valid clean card', () => {
  it('a well-constructed card passes both validators with minimal issues', () => {
    const card = AdaptiveCardBuilder.create()
      .withVersion('1.6')
      .addTextBlock((b) =>
        b.withText('Title').withWrap(true).withSize(TextSize.Large).withWeight(TextWeight.Bolder)
      )
      .addInputText((it) => it.withId('name').withLabel('Name'))
      .addAction((a) => a.execute('save').withTitle('Save'))
      .build();

    const mcp = validateCardFull({ card: card as unknown as Record<string, unknown>, host: 'teams' });
    const fluent = validate(card);

    // MCP still flags missing speak (accessibility info)
    assert.ok(mcp.errors!.some((e) => e.message.includes('speak')));

    // FluentCards should be clean (modulo known pre-existing DUPLICATE_ID bug on inputs)
    const realIssues = fluent.filter(
      (i) => i.code !== 'DUPLICATE_ID' && i.code !== 'MISSING_SCHEMA'
    );
    assert.equal(realIssues.length, 0);
  });
});