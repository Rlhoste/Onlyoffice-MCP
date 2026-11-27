import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";

const server = fs.readFileSync(new URL("../server.mjs", import.meta.url), "utf8");
const plugin = fs.readFileSync(new URL("../plugin/code.js", import.meta.url), "utf8");

test("render_slide is registered as a read-only visual inspection tool", () => {
  assert.match(server, /registerTool\("render_slide"/);
  assert.match(server, /captureOnlyOfficeWindow/);
  assert.match(server, /type: "image"/);
  assert.match(server, /mimeType: "image\/png"/);
});

test("plugin activates a validated slide with the official GoToSlide method", () => {
  assert.match(plugin, /function activateSlide/);
  assert.match(plugin, /executeMethod\("GoToSlide", \[slideIndex \+ 1\]/);
  assert.match(plugin, /message\.method === "activate_slide"/);
  assert.match(plugin, /GetCurSlideIndex/);
});

test("copy_drawing preserves a native drawing through the official Copy method", () => {
  assert.match(server, /registerTool\("copy_drawing"/);
  assert.match(plugin, /function copyDrawing/);
  assert.match(plugin, /source\.Copy\(\)/);
  assert.match(plugin, /message\.method === "copy_drawing"/);
  assert.match(plugin, /Source drawing safety fingerprint changed/);
});
