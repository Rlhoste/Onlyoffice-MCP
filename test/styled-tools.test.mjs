import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const server = fs.readFileSync(path.join(ROOT, "server.mjs"), "utf8");
const plugin = fs.readFileSync(path.join(ROOT, "plugin", "code.js"), "utf8");

for (const tool of [
  "add_styled_shape",
  "update_drawing",
  "set_slide_background",
  "add_slide_notes",
]) {
  test(`${tool} is registered and dispatched`, () => {
    assert.match(server, new RegExp(`registerTool\\("${tool}"`));
    assert.match(plugin, new RegExp(`message\\.method === "${tool}"`));
  });
}

test("styled mutations require explicit confirmation", () => {
  const checks = plugin.match(/params\.confirm !== true/g) || [];
  assert.ok(checks.length >= 8);
});

test("styled shapes persist inspectable design metadata", () => {
  assert.match(plugin, /shape\.SetDescription/);
  assert.match(plugin, /description: safeCall\(drawing, "GetDescription"/);
});
