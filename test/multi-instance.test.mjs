import assert from "node:assert/strict";
import net from "node:net";
import test from "node:test";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";

function reservePort() {
  return new Promise((resolve, reject) => {
    const server = net.createServer();
    server.once("error", reject);
    server.listen(0, "127.0.0.1", () => {
      const { port } = server.address();
      server.close(error => error ? reject(error) : resolve(port));
    });
  });
}

async function connectClient(name, port) {
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [new URL("../server.mjs", import.meta.url).pathname],
    env: { ONLYOFFICE_BRIDGE_PORT: String(port) },
    stderr: "pipe",
  });
  const client = new Client({ name, version: "1.0.0" });
  await client.connect(transport);
  return { client, transport };
}

test("multiple MCP processes share one loopback listener", async () => {
  const port = await reservePort();
  const first = await connectClient("first-test-client", port);
  const second = await connectClient("second-test-client", port);
  let firstClosed = false;

  try {
    const firstStatus = await first.client.callTool({ name: "connection_status", arguments: {} });
    const secondStatus = await second.client.callTool({ name: "connection_status", arguments: {} });

    assert.equal(firstStatus.structuredContent.bridgeProcess, "owner");
    assert.equal(secondStatus.structuredContent.bridgeProcess, "proxy");
    assert.equal(firstStatus.structuredContent.endpoint, `ws://127.0.0.1:${port}/plugin`);
    assert.equal(secondStatus.structuredContent.endpoint, firstStatus.structuredContent.endpoint);

    await first.transport.close();
    firstClosed = true;

    const promotedStatus = await second.client.callTool({ name: "connection_status", arguments: {} });
    assert.equal(promotedStatus.structuredContent.bridgeProcess, "owner");
  } finally {
    await second.transport.close();
    if (!firstClosed) await first.transport.close();
  }
});
