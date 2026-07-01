import { describe, expect, it } from "vitest";
import { decodeHtmlEntities, stripHtml } from "./text";

describe("stripHtml", () => {
  it("turns Teams html into searchable text", () => {
    expect(stripHtml("<p>Hello&nbsp;<b>archive</b></p>")).toBe("Hello archive");
  });

  it("decodes Teams entity text including apostrophes and unicode code points", () => {
    expect(stripHtml("<p>I&apos;m trying to write chat exporter</p>")).toBe("I'm trying to write chat exporter");
    expect(stripHtml("<p>&#x7a0d;&#x7b49;&#x6211;</p>")).toBe("稍等我");
  });

  it("decodes double-escaped numeric entities from captured web html", () => {
    expect(decodeHtmlEntities("&amp;#x7a0d;&amp;#x7b49;")).toBe("稍等");
  });
});
