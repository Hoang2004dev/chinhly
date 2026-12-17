import { mount } from 'svelte';
import App from './App.svelte';
import { applyDocumentTheme, readStoredTheme } from './lib/theme.js';
import './style.css';

applyDocumentTheme(readStoredTheme());
mount(App, {target: document.getElementById('app')});
