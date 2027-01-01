// Resolve the test plug-in through the same Vite module graph as the editor.
// A separate copy of prosemirror-view cannot recognise its DecorationSet.
export { Editor } from '@tiptap/react';
export { closeHistory } from '@tiptap/pm/history';
export { Plugin, PluginKey } from '@tiptap/pm/state';
export { Decoration, DecorationSet } from '@tiptap/pm/view';
