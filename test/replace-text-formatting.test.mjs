import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const plugin = fs.readFileSync(path.join(ROOT, "plugin", "code.js"), "utf8");

test("replace_shape_text updates a run to preserve native formatting", () => {
  assert.match(plugin, /textRange\.Replace\(currentText, p\.text, true, false\)/);
  assert.match(plugin, /run\.SetText\(p\.text\)/);
  assert.doesNotMatch(plugin, /paragraph\.SetText\(p\.text\)/);
});

test("replace_shape_text refuses destructive formatting fallbacks", () => {
  assert.match(plugin, /replacement was cancelled to preserve formatting/);
});
