import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const server = fs.readFileSync(path.join(ROOT, "server.mjs"), "utf8");
const plugin = fs.readFileSync(path.join(ROOT, "plugin", "code.js"), "utf8");

for (const tool of ["add_native_table", "update_native_table"]) {
  test(`${tool} is registered and dispatched`, () => {
    assert.match(server, new RegExp(`registerTool\\("${tool}"`));
    assert.match(plugin, new RegExp(`message\\.method === "${tool}"`));
  });
}

test("native tables are created through the official presentation API", () => {
  assert.match(plugin, /Api\.CreateTable\(dimensions\.rows, dimensions\.columns\)/);
  assert.match(plugin, /slides\[p\.slideIndex\]\.AddObject\(table\)/);
});

test("native table cells support content and visual formatting", () => {
  assert.match(plugin, /cell\.SetShd/);
  assert.match(plugin, /cell\.SetCellBorderBottom/);
  assert.match(plugin, /cell\.SetVerticalAlign/);
  assert.match(plugin, /content\.RemoveAllElements/);
  assert.match(plugin, /run\.SetFontFamily/);
  assert.match(plugin, /row\.SetHeight/);
  assert.match(server, /rowHeightsMm/);
});

test("native table updates use an exact geometry safety fingerprint", () => {
  assert.match(plugin, /Table safety fingerprint changed/);
  assert.match(server, /expectedWidth: z\.number\(\)\.finite\(\)\.positive\(\)/);
});
