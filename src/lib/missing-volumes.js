import { classify } from './catalog-volume-key.js';

// Report gaps as ranges so an accidental large number cannot exhaust memory.
export function findMissingVolumes(tabs) {
  const numbers = new Set();
  const unrecognized = [];
  for (const tab of tabs) {
    const name = String(tab.name || '');
    const key = classify(name);
    if ((key.kind === 'bare' || key.kind === 'full') && key.dossier > 0n) {
      numbers.add(key.dossier.toString());
    } else if (/^\d/.test(name.trim())) {
      unrecognized.push(name);
    }
  }
  const present = [...numbers].map(BigInt).sort((a, b) => a < b ? -1 : a > b ? 1 : 0);
  const missing = [];
  let next = 1n;
  for (const number of present) {
    if (number > next) missing.push({from: next, to: number - 1n});
    next = number + 1n;
  }
  const count = missing.reduce((total, range) => total + range.to - range.from + 1n, 0n);
  return {present: present.length, max: present.at(-1) || null, missing, count, unrecognized};
}

export function formatMissingVolumes(report) {
  return report.missing.map(({from, to}) => from === to ? String(from) : `${from}–${to}`).join(', ');
}
