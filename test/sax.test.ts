import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { OpcPackage, type SaxHandlers, SaxParser, XmlSyntaxError } from '../src/index.js';

type Event = ['open', string, Record<string, string>] | ['close', string] | ['text', string];

/** Parse and record events; text pieces are coalesced for comparison. */
function record(chunks: string[]): Event[] {
  const events: Event[] = [];
  const push = (e: Event) => {
    const last = events[events.length - 1];
    if (e[0] === 'text' && last?.[0] === 'text') last[1] += e[1];
    else events.push(e);
  };
  const handlers: SaxHandlers = {
    onOpenTag: (name, attrs) => push(['open', name, attrs]),
    onCloseTag: (name) => push(['close', name]),
    onText: (text) => push(['text', text]),
  };
  const parser = new SaxParser(handlers);
  for (const chunk of chunks) parser.write(chunk);
  parser.close();
  return events;
}

const parse = (xml: string) => record([xml]);

describe('SaxParser', () => {
  it('parses elements, attributes and text', () => {
    expect(parse('<a x="1" y=\'two\'><b/>hi</a>')).toEqual([
      ['open', 'a', { x: '1', y: 'two' }],
      ['open', 'b', {}],
      ['close', 'b'],
      ['text', 'hi'],
      ['close', 'a'],
    ]);
  });

  it('decodes predefined and numeric entities in text and attributes', () => {
    expect(parse('<a t="&lt;&amp;&quot;&#65;&#x1F600;">x &gt; y &apos;&#13;</a>')).toEqual([
      ['open', 'a', { t: '<&"A😀' }],
      ['text', "x > y '\r"],
      ['close', 'a'],
    ]);
  });

  it('handles CDATA, skips comments and processing instructions', () => {
    expect(parse('<?xml version="1.0"?><a><!-- no --><![CDATA[<raw & text>]]></a>')).toEqual([
      ['open', 'a', {}],
      ['text', '<raw & text>'],
      ['close', 'a'],
    ]);
  });

  it('allows ">" inside attribute values', () => {
    expect(parse('<c f="IF(A1>2,B1,C1)"/>')).toEqual([
      ['open', 'c', { f: 'IF(A1>2,B1,C1)' }],
      ['close', 'c'],
    ]);
  });

  it('normalizes line endings and strips the BOM', () => {
    expect(parse('﻿<a>l1\r\nl2\rl3</a>')).toEqual([
      ['open', 'a', {}],
      ['text', 'l1\nl2\nl3'],
      ['close', 'a'],
    ]);
  });

  it('preserves leading/trailing whitespace in text (xml:space matters)', () => {
    expect(parse('<t xml:space="preserve">  padded  </t>')).toEqual([
      ['open', 't', { 'xml:space': 'preserve' }],
      ['text', '  padded  '],
      ['close', 't'],
    ]);
  });

  it('rejects malformed input with specific errors', () => {
    expect(() => parse('<a><b></a>')).toThrow('expected </b>, got </a>');
    expect(() => parse('<a>')).toThrow('<a> was never closed');
    expect(() => parse('<a></a><b></b>')).toThrow('after the root element');
    expect(() => parse('<a>&nope;</a>')).toThrow('Unknown entity');
    expect(() => parse('<a>x & y</a>')).toThrow(XmlSyntaxError);
    expect(() => parse('<a b=1/>')).toThrow('must be quoted');
    expect(() => parse('<a b/>')).toThrow('missing its value');
    expect(() => parse('<a><b')).toThrow('Unexpected end');
  });

  it('rejects DOCTYPE by design', () => {
    expect(() => parse('<!DOCTYPE foo [<!ENTITY x "y">]><a/>')).toThrow('DOCTYPE is not supported');
  });

  it('produces identical events no matter how the input is chunked', () => {
    const docs = [
      '<a x="1&amp;2"><b t="&#x41;">text &amp; more</b><!-- c --><c/><![CDATA[<&>]]>\r\ntail</a>',
      '<r><c r="A1" t="s"><v>0</v></c><c r="B1"><v>3.14</v></c></r>',
      '<x><t xml:space="preserve"> a&#13;b </t></x>',
    ];
    for (const doc of docs) {
      const whole = record([doc]);
      // one char at a time — every construct gets split at every boundary
      expect(record([...doc]), doc).toEqual(whole);
      // and in 3-char chunks for good measure
      const threes = doc.match(/[\s\S]{1,3}/g)!;
      expect(record(threes), doc).toEqual(whole);
    }
  });

  it('parses genuine Excel parts identically whole vs chunked', () => {
    const pkg = OpcPackage.open(
      new Uint8Array(readFileSync(new URL('./fixtures/sample.xlsx', import.meta.url))),
    );
    for (const part of ['xl/sharedStrings.xml', 'xl/styles.xml', 'xl/workbook.xml']) {
      const xml = pkg.partText(part);
      const whole = record([xml]);
      const chunks = xml.match(/[\s\S]{1,7}/g)!;
      expect(record(chunks), part).toEqual(whole);
      expect(whole.length).toBeGreaterThan(2);
    }
  });
});
