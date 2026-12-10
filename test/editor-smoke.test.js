import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import { parseHTML } from 'linkedom';
import { indexedDB, IDBKeyRange } from 'fake-indexeddb';
import { webcrypto } from 'node:crypto';

const source = fs.readFileSync(new URL('../script.js', import.meta.url), 'utf8');
const markup = fs.readFileSync(new URL('../index.html', import.meta.url), 'utf8');

test('home, create, edit commands, tutorial, theme, and navigation respond', async () => {
  const { document, window } = parseHTML(markup);
  const dialog = document.querySelector('#appDialog');
  dialog.showModal = function () { this.open = true; };
  dialog.close = function () { this.open = false; };
  window.getSelection = () => null;
  const preferences = new Map();
  const localStorage = { getItem: key => preferences.get(key) ?? null, setItem: (key, value) => preferences.set(key, value) };
  const executedCommands = [];
  document.execCommand = command => { executedCommands.push(command); return true; };
  const context = vm.createContext({
    document, window, indexedDB, IDBKeyRange, crypto: webcrypto, console,
    setTimeout, clearTimeout, localStorage, Date, Math, Intl,
    Node: window.Node, NodeFilter: window.NodeFilter, Blob, URL,
    Option: window.Option, DOMParser: window.DOMParser, getSelection: () => null
  });
  context.globalThis = context;
  vm.runInContext(source, context);
  await new Promise(resolve => setTimeout(resolve, 40));

  document.querySelector('#createBtn').dispatchEvent(new window.Event('click', { bubbles: true }));
  await new Promise(resolve => setTimeout(resolve, 40));
  assert.equal(document.querySelector('#editorView').hidden, false, 'new document opens the editor');

  document.querySelector('.tool-btn[data-command="bold"]').dispatchEvent(new window.Event('click', { bubbles: true }));
  assert.ok(executedCommands.includes('bold'), 'format toolbar dispatches bold');

  document.querySelector('#backBtn').dispatchEvent(new window.Event('click', { bubbles: true }));
  await new Promise(resolve => setTimeout(resolve, 40));
  assert.equal(document.querySelector('#homeView').hidden, false, 'back button returns to the library');

  document.querySelector('#tutorialBtn').dispatchEvent(new window.Event('click', { bubbles: true }));
  assert.equal(document.querySelector('#dialogTitle').textContent, 'Sua biblioteca de documentos');
  document.querySelector('#dialogActions button').dispatchEvent(new window.Event('click', { bubbles: true }));
  assert.equal(document.querySelector('#dialogTitle').textContent, 'Escreva e formate', 'tutorial advances');

  document.querySelector('#themeToggle').dispatchEvent(new window.Event('click', { bubbles: true }));
  assert.equal(document.body.classList.contains('dark'), true, 'theme button toggles dark mode');

  document.querySelector('.template-card[data-template="letter"]').dispatchEvent(new window.Event('click', { bubbles: true }));
  await new Promise(resolve => setTimeout(resolve, 40));
  assert.equal(document.querySelector('#docName').value, 'Carta', 'template button creates the chosen example');
  const untouchedExport = context.buildHtmlExport();
  assert.equal(untouchedExport.includes('[Seu nome e contato]'), false, 'unchanged template hints are excluded from export');
  const firstHint = document.querySelector('#editor [data-template-placeholder]');
  firstHint.textContent = 'Leonardo Marcelino';
  document.querySelector('#editor').dispatchEvent(new window.Event('input', { bubbles: true }));
  const editedExport = context.buildHtmlExport();
  assert.equal(editedExport.includes('Leonardo Marcelino'), true, 'edited template text is retained in export');
  assert.equal(editedExport.includes('[Seu nome e contato]'), false, 'other unchanged template hints remain excluded');
});
