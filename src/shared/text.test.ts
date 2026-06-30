import { describe, expect, it } from "vitest";
import { stripHtml } from "./text";

describe("stripHtml", () => {
  it("turns Teams html into searchable text", () => {
    expect(stripHtml("<p>Hello&nbsp;<b>archive</b></p>")).toBe("Hello archive");
  });
});
