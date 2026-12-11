import assert from "node:assert/strict";
import { existsSync, readFileSync } from "node:fs";
import test from "node:test";

test("GitHub Pages export opens the production tools and resolves all local assets", () => {
  const output = new URL("../out/", import.meta.url);
  const html = readFileSync(new URL("index.html", output), "utf8");
  for (const tool of ["Excel Pro", "Slack Formatter", "Teams Formatter", "Email Template", "Taya Navi"]) {
    assert.ok(html.includes(tool), `Missing production tool: ${tool}`);
  }
  assert.doesNotMatch(html, /Enter Tester Password|Enter Test Version|codex-preview/);
  const repository = process.env.GITHUB_ACTIONS === "true"
    ? process.env.GITHUB_REPOSITORY?.split("/")[1] : "";
  const basePath = repository ? `/${repository}` : "";
  const assets = [...html.matchAll(/(?:src|href)="([^"]+)"/g)]
    .map(match => match[1]).filter(url => url.startsWith(`${basePath}/_next/`));
  assert.ok(assets.length > 0, "No exported JavaScript or stylesheet assets found");
  for (const asset of assets) {
    const path = asset.slice(basePath.length + 1).split("?")[0];
    assert.ok(existsSync(new URL(path, output)), `Missing exported asset: ${asset}`);
  }
  assert.ok(html.includes(`${basePath}/favicon.svg`), "Favicon must use the Pages base path");
  assert.ok(existsSync(new URL("favicon.svg", output)));
});
