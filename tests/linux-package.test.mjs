import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
const read=p=>readFileSync(new URL('../'+p,import.meta.url),'utf8');
const json=p=>JSON.parse(read(p));
test('Linux overrides only bundle config; Windows NSIS remains available',()=>{
  const base=json('src-tauri/tauri.conf.json'), linux=json('src-tauri/tauri.linux.conf.json');
  assert.deepEqual(Object.keys(linux),['bundle']);
  assert.deepEqual(base.bundle.targets,['nsis']);
  assert.deepEqual(linux.bundle.targets,['deb']);
  assert.ok(linux.bundle.linux.deb.depends.includes('xdg-desktop-portal-gtk'));
  assert.equal(json('package.json').scripts['desktop:build'],'tauri build');
});
test('Linux build uses locked dependencies, tests and fresh release staging',()=>{
  const build=read('DONG_GOI_APP.sh'),common=read('scripts/linux-common.sh');
  assert.match(common,/npm ci --no-audit --no-fund/);
  assert.match(common,/sha256sum package.json package-lock.json/);
  assert.ok(build.indexOf('npm test')<build.indexOf('npm run tauri -- build'));
  assert.match(build,/cargo test --locked/);
  assert.match(build,/--bundles "\$bundles" -- --locked/);
  assert.match(build,/SHA256SUMS.txt/);
  assert.match(build,/mv -- "\$stage" "\$dest"/);
  assert.match(read('src-tauri/src/main.rs'),/target_os = "windows"/);
});
