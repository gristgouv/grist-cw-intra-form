// Smoke tests — minimal sanity checks that the runtime files load and look right.
// This widget runs in the browser via CDN-loaded Vue (no bundler), so most logic
// lives inside a single createApp({ setup() {...} }) and can't be unit-tested
// without a refactor. These tests serve mainly as a CI heartbeat to catch
// syntax errors / structural regressions, and as scaffolding for future
// per-feature tests as we extract testable helpers.
import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

const ROOT = resolve(__dirname, '..');
const read = (p) => readFileSync(resolve(ROOT, p), 'utf-8');

describe('app.js — structural sanity', () => {
  const src = read('app.js');

  it('parses as valid JavaScript', () => {
    // `new Function(...)` throws SyntaxError on malformed code.
    // Wrap to suppress runtime execution (we just want parsing).
    expect(() => new Function(src + '\nreturn true')).not.toThrow();
  });

  it('declares the grist.ready() entry point at top-level', () => {
    expect(src).toMatch(/grist\.ready\(\s*{/);
  });

  it('configures DOMPurify with a strict tag allow-list', () => {
    expect(src).toContain('ALLOWED_TAGS');
    // ensure script-ish tags are NOT in the allow-list
    const match = src.match(/ALLOWED_TAGS:\s*\[([^\]]*)\]/);
    expect(match).not.toBeNull();
    const allowed = match[1];
    expect(allowed).not.toMatch(/'script'/);
    expect(allowed).not.toMatch(/'iframe'/);
    expect(allowed).not.toMatch(/'object'/);
  });
});

describe('rich editor — HTML source toggle', () => {
  const src = read('app.js');
  const html = read('index.html');

  it('tracks source mode and content on the edit popup state', () => {
    expect(src).toMatch(/htmlSourceMode:\s*false/);
    expect(src).toMatch(/htmlSourceContent:\s*''/);
  });

  it('sanitizes source textarea content with DOMPurify on toggle back', () => {
    // The textarea → contenteditable round-trip must run DOMPurify so that
    // anything outside the sanitize config is stripped (same guarantees as save).
    expect(src).toMatch(/DOMPurify\.sanitize\(editPopup\.htmlSourceContent,\s*sanitizeConfig\)/);
  });

  it('exposes toggleHtmlSource to the template', () => {
    expect(src).toMatch(/\btoggleHtmlSource,/);
  });

  it('renders the textarea only in source mode, contenteditable only in WYSIWYG', () => {
    expect(html).toMatch(/v-show="editPopup\.htmlSourceMode"[\s\S]*?class="rich-editor-source"/);
    expect(html).toMatch(/v-show="!editPopup\.htmlSourceMode"[\s\S]*?contenteditable="true"/);
  });

  it('lives in the footer as a discreet pill, not a toolbar button', () => {
    // The toggle is pinned to the bottom-left of the popup (editor-mode-pill)
    // so it isn't mistaken for a format button that undo/redo would cover.
    expect(html).toMatch(/class="editor-mode-pill"/);
    expect(html).toMatch(/@click="toggleHtmlSource"/);
  });

  it('prettifies the HTML before showing it in the source textarea', () => {
    // prettifyHtml runs on the way to source mode so the textarea content
    // is broken onto readable lines instead of a single minified string.
    expect(src).toMatch(/function prettifyHtml\(/);
    expect(src).toMatch(/htmlSourceContent\s*=\s*prettifyHtml\(/);
  });
});

describe('rich editor — image support', () => {
  const src = read('app.js');

  it('allows <img> with external-URL attributes in the sanitize config', () => {
    const tagMatch = src.match(/ALLOWED_TAGS:\s*\[([^\]]*)\]/);
    expect(tagMatch?.[1]).toMatch(/'img'/);
    const attrMatch = src.match(/ALLOWED_ATTR:\s*\[([^\]]*)\]/);
    expect(attrMatch?.[1]).toMatch(/'src'/);
    expect(attrMatch?.[1]).toMatch(/'alt'/);
  });

  it('restricts URL schemes so data: / javascript: blobs cannot slip through', () => {
    // ALLOWED_URI_REGEXP must be set explicitly (DOMPurify's default allows
    // data: URIs on <img>, which would let base64 payloads bloat Grist storage).
    expect(src).toMatch(/ALLOWED_URI_REGEXP/);
  });
});

describe('index.html — structural sanity', () => {
  const src = read('index.html');

  it('loads Vue and DOMPurify from CDN', () => {
    expect(src).toMatch(/vue@3.*vue\.global\.js/);
    expect(src).toMatch(/dompurify@3/);
  });

  it('loads the Grist plugin API', () => {
    expect(src).toContain('grist-plugin-api.js');
  });

  it('declares the form container the Vue app mounts on', () => {
    expect(src).toMatch(/<div\s+id="app"/);
  });
});
