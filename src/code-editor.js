import {EditorState, Compartment} from '@codemirror/state';
import {EditorView, keymap, lineNumbers, highlightActiveLineGutter, highlightActiveLine, drawSelection, dropCursor, rectangularSelection, crosshairCursor, highlightSpecialChars} from '@codemirror/view';
import {defaultKeymap, history, historyKeymap, indentWithTab, undo, redo, indentMore, indentLess, selectAll, toggleComment} from '@codemirror/commands';
import {autocompletion, completionKeymap, closeBrackets, closeBracketsKeymap} from '@codemirror/autocomplete';
import {search, searchKeymap, openSearchPanel, findNext, findPrevious, replaceNext, replaceAll} from '@codemirror/search';
import {bracketMatching, indentOnInput, foldGutter, foldKeymap, codeFolding, syntaxHighlighting, defaultHighlightStyle, HighlightStyle, indentUnit} from '@codemirror/language';
import {javascript} from '@codemirror/lang-javascript';
import {html} from '@codemirror/lang-html';
import {css} from '@codemirror/lang-css';
import {json} from '@codemirror/lang-json';
import {markdown} from '@codemirror/lang-markdown';
import {python} from '@codemirror/lang-python';
import {tags} from '@lezer/highlight';

const language = new Compartment();
const theme = new Compartment();
const tabSize = new Compartment();

function langExtension(name) {
  switch ((name || '').toLowerCase()) {
    case 'js': case 'mjs': case 'cjs': return javascript();
    case 'jsx': return javascript({jsx: true});
    case 'ts': return javascript({typescript: true});
    case 'tsx': return javascript({jsx: true, typescript: true});
    case 'html': case 'htm': case 'vue': case 'svelte': return html();
    case 'css': case 'scss': case 'less': return css();
    case 'json': case 'webmanifest': return json();
    case 'md': case 'markdown': return markdown();
    case 'py': return python();
    default: return [];
  }
}

const lightTheme = EditorView.theme({
  '&': {height: '100%', fontSize: '14px', backgroundColor: '#ffffff', color: '#182230'},
  '.cm-content': {fontFamily: 'ui-monospace, SFMono-Regular, Menlo, Consolas, monospace', padding: '14px 0', caretColor: '#1456d9'},
  '.cm-gutters': {backgroundColor: '#f5f7fb', color: '#8a94a6', border: 'none', borderRight: '1px solid #e4e8f0'},
  '.cm-activeLineGutter': {backgroundColor: '#e8efff', color: '#1456d9'},
  '.cm-activeLine': {backgroundColor: '#f4f7ff'},
  '&.cm-focused .cm-selectionBackground, .cm-selectionBackground, ::selection': {backgroundColor: '#cfe0ff !important'},
  '.cm-cursor': {borderLeftColor: '#1456d9'},
  '.cm-tooltip': {border: '1px solid #d8dee9', backgroundColor: '#fff'},
  '.cm-panels': {backgroundColor: '#f5f7fb', color: '#182230'},
  '.cm-searchMatch': {backgroundColor: '#ffe58a'},
  '.cm-searchMatch.cm-searchMatch-selected': {backgroundColor: '#ffb84d'}
}, {dark: false});

const darkHighlight = HighlightStyle.define([
  {tag: tags.keyword, color: '#c792ea'},
  {tag: [tags.name, tags.deleted, tags.character, tags.propertyName, tags.macroName], color: '#f07178'},
  {tag: [tags.function(tags.variableName), tags.labelName], color: '#82aaff'},
  {tag: [tags.color, tags.constant(tags.name), tags.standard(tags.name)], color: '#f78c6c'},
  {tag: [tags.definition(tags.name), tags.separator], color: '#eeffff'},
  {tag: [tags.typeName, tags.className, tags.number, tags.changed, tags.annotation, tags.modifier, tags.self, tags.namespace], color: '#ffcb6b'},
  {tag: [tags.operator, tags.operatorKeyword, tags.url, tags.escape, tags.regexp, tags.link, tags.special(tags.string)], color: '#89ddff'},
  {tag: [tags.meta, tags.comment], color: '#7f8c98', fontStyle: 'italic'},
  {tag: tags.strong, fontWeight: 'bold'},
  {tag: tags.emphasis, fontStyle: 'italic'},
  {tag: tags.strikethrough, textDecoration: 'line-through'},
  {tag: tags.heading, fontWeight: 'bold', color: '#82aaff'},
  {tag: [tags.atom, tags.bool, tags.special(tags.variableName)], color: '#f78c6c'},
  {tag: [tags.processingInstruction, tags.string, tags.inserted], color: '#c3e88d'},
  {tag: tags.invalid, color: '#ff5370'}
]);

const darkTheme = EditorView.theme({
  '&': {height: '100%', fontSize: '14px', backgroundColor: '#111827', color: '#e6edf3'},
  '.cm-content': {fontFamily: 'ui-monospace, SFMono-Regular, Menlo, Consolas, monospace', padding: '14px 0', caretColor: '#7aa2ff'},
  '.cm-gutters': {backgroundColor: '#0d1422', color: '#5c6773', border: 'none', borderRight: '1px solid #202a3a'},
  '.cm-activeLineGutter': {backgroundColor: '#182235', color: '#9db7ff'},
  '.cm-activeLine': {backgroundColor: '#151e2e'},
  '&.cm-focused .cm-selectionBackground, .cm-selectionBackground, ::selection': {backgroundColor: '#264f78 !important'},
  '.cm-cursor': {borderLeftColor: '#7aa2ff'},
  '.cm-tooltip': {border: '1px solid #2b3648', backgroundColor: '#182235', color: '#e6edf3'},
  '.cm-tooltip-autocomplete > ul > li[aria-selected]': {backgroundColor: '#264f78', color: '#fff'},
  '.cm-panels': {backgroundColor: '#0d1422', color: '#e6edf3', borderColor: '#202a3a'},
  '.cm-textfield': {backgroundColor: '#111827', color: '#e6edf3', border: '1px solid #2b3648'},
  '.cm-button': {backgroundColor: '#1d283a', color: '#e6edf3', backgroundImage: 'none', border: '1px solid #2b3648'},
  '.cm-searchMatch': {backgroundColor: '#665c1e'},
  '.cm-searchMatch.cm-searchMatch-selected': {backgroundColor: '#9a6700'},
  '.cm-foldPlaceholder': {backgroundColor: '#1d283a', color: '#9db7ff', border: 'none'}
}, {dark: true});

export function createEditor(parent, options = {}) {
  const onChange = options.onChange || (() => {});
  const onCursor = options.onCursor || (() => {});
  const startState = EditorState.create({
    doc: options.doc || '',
    extensions: [
      lineNumbers(), highlightActiveLineGutter(), foldGutter(), highlightSpecialChars(),
      history(), drawSelection(), dropCursor(), EditorState.allowMultipleSelections.of(true),
      indentOnInput(), bracketMatching(), closeBrackets(), autocompletion(),
      rectangularSelection(), crosshairCursor(), highlightActiveLine(), search({top: true}),
      syntaxHighlighting(defaultHighlightStyle, {fallback: true}),
      keymap.of([...closeBracketsKeymap, ...defaultKeymap, ...searchKeymap, ...historyKeymap, ...foldKeymap, ...completionKeymap, indentWithTab]),
      language.of(langExtension(options.language)),
      tabSize.of([indentUnit.of('  '), EditorState.tabSize.of(2)]),
      theme.of(options.dark ? [darkTheme, syntaxHighlighting(darkHighlight)] : lightTheme),
      EditorView.lineWrapping,
      EditorView.contentAttributes.of({'aria-label': 'Code editor', autocorrect: 'off', autocapitalize: 'off', spellcheck: 'false'}),
      EditorView.updateListener.of(update => {
        if (update.docChanged) onChange(update.state.doc.toString());
        if (update.selectionSet || update.docChanged) {
          const pos = update.state.selection.main.head;
          const line = update.state.doc.lineAt(pos);
          onCursor({line: line.number, column: pos - line.from + 1, lines: update.state.doc.lines, length: update.state.doc.length});
        }
      })
    ]
  });
  const view = new EditorView({state: startState, parent});
  return {
    view,
    getValue: () => view.state.doc.toString(),
    setValue(text) { view.dispatch({changes: {from: 0, to: view.state.doc.length, insert: text || ''}}); },
    setLanguage(name) { view.dispatch({effects: language.reconfigure(langExtension(name))}); },
    setTheme(dark) { view.dispatch({effects: theme.reconfigure(dark ? [darkTheme, syntaxHighlighting(darkHighlight)] : lightTheme)}); },
    focus() { view.focus(); },
    command(name) {
      const commands = {undo, redo, indentMore, indentLess, selectAll, toggleComment, openSearchPanel, findNext, findPrevious, replaceNext, replaceAll};
      const fn = commands[name];
      if (fn) { fn(view); view.focus(); }
    },
    insertSnippet(text) {
      view.dispatch(view.state.replaceSelection(text)); view.focus();
    }
  };
}
