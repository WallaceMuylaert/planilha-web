import { describe, expect, it } from "vitest";
import { limitarZoom, proximoZoom } from "../src/zoom";

describe("zoom", () => {
  it("limita entre 25% e 400%", () => {
    expect(limitarZoom(0.1)).toBe(0.25);
    expect(limitarZoom(9)).toBe(4);
    expect(limitarZoom(1.234)).toBe(1.23);
    expect(limitarZoom(NaN)).toBe(1);
  });
  it("sobe e desce pelos níveis do Excel", () => {
    expect(proximoZoom(1, 1)).toBe(1.1);
    expect(proximoZoom(1, -1)).toBe(0.9);
    expect(proximoZoom(1.05, 1)).toBe(1.1);
    expect(proximoZoom(1.05, -1)).toBe(1);
  });
  it("no limite, fica onde está", () => {
    expect(proximoZoom(4, 1)).toBe(4);
    expect(proximoZoom(0.25, -1)).toBe(0.25);
  });
});
