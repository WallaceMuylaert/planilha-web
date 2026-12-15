import { describe, expect, it } from "vitest";
import { EN_US, formatarValor as f, formatoEhData } from "../src/numfmt";

describe("numfmt", () => {
  it("General", () => {
    expect(f(1234.5, "General")).toBe("1234,5");
    expect(f(1234.5, "General", EN_US)).toBe("1234.5");
    expect(f(0.1 + 0.2, "General")).toBe("0,3");
  });
  it("números e milhar", () => {
    expect(f(1234.567, "0.00")).toBe("1234,57");
    expect(f(1234567.891, "#,##0.00")).toBe("1.234.567,89");
    expect(f(1234567.891, "#,##0.00", EN_US)).toBe("1,234,567.89");
    expect(f(5, "000")).toBe("005");
    expect(f(1234567, "#,##0,")).toBe("1.235");
  });
  it("percentual", () => {
    expect(f(0.2842, "0.0%")).toBe("28,4%");
    expect(f(0.5, "0%")).toBe("50%");
  });
  it("moeda e seções", () => {
    expect(f(1234.5, '"R$" #,##0.00')).toBe("R$ 1.234,50");
    expect(f(1234.5, "[$R$-416] #,##0.00")).toBe("R$ 1.234,50");
    expect(f(-1234.5, "#,##0.00;(#,##0.00)")).toBe("(1.234,50)");
    expect(f(-3, "0")).toBe("-3");
    expect(f(0, '0;-0;"zero"')).toBe("zero");
  });
  it("datas e horas", () => {
    expect(f(45292, "dd/mm/yyyy")).toBe("01/01/2024");
    expect(f(45292.5, "dd/mm/yyyy h:mm")).toBe("01/01/2024 12:00");
    expect(f(45292, "mmmm")).toBe("janeiro");
    expect(f(45292, "mmm-yy")).toBe("jan-24");
    expect(f(0.75, "h:mm AM/PM")).toBe("6:00 PM");
    expect(f(1.5, "[h]:mm")).toBe("36:00");
    expect(f(45292, "dddd")).toBe("segunda-feira");
  });
  it("texto e booleano", () => {
    expect(f("abc", "@")).toBe("abc");
    expect(f("abc", "General")).toBe("abc");
    expect(f(true, "General")).toBe("VERDADEIRO");
    expect(f(null, "0")).toBe("");
  });
  it("detecta formato de data", () => {
    expect(formatoEhData("dd/mm/yyyy")).toBe(true);
    expect(formatoEhData("0.00")).toBe(false);
    expect(formatoEhData('"R$" #,##0.00')).toBe(false);
  });
});
