/** Níveis de zoom como no Excel (fração: 1 = 100%). Sem DOM, para testar. */

export const NIVEIS_ZOOM = [0.25, 0.5, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 2, 3, 4];

export function limitarZoom(z: number): number {
  if (!Number.isFinite(z)) return 1;
  return Math.min(4, Math.max(0.25, Math.round(z * 100) / 100));
}

/** Próximo nível de zoom para cima (+1) ou para baixo (-1). No limite, fica onde está. */
export function proximoZoom(atual: number, direcao: 1 | -1): number {
  const z = limitarZoom(atual);
  if (direcao > 0) return NIVEIS_ZOOM.find((n) => n > z + 1e-9) ?? NIVEIS_ZOOM[NIVEIS_ZOOM.length - 1]!;
  return [...NIVEIS_ZOOM].reverse().find((n) => n < z - 1e-9) ?? NIVEIS_ZOOM[0]!;
}
