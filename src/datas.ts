/** Datas do Excel: número de série (sistema 1900, com o dia 29/02/1900 que não existe, como o Excel). */

export function serialDeData(ano: number, mes: number, dia: number): number | null {
  const d = new Date(Date.UTC(ano, mes - 1, dia));
  if (d.getUTCFullYear() !== ano || d.getUTCMonth() !== mes - 1 || d.getUTCDate() !== dia) return null;
  const dias = Math.round(d.getTime() / 86_400_000) + 25569;
  return dias >= 61 ? dias : dias - 1;
}

export function dataDeSerial(serial: number): Date {
  const dias = Math.floor(serial);
  return new Date((dias >= 61 ? dias - 25569 : dias - 25568) * 86_400_000);
}

/** Série para a data de hoje (sem hora) e para agora (com fração do dia). */
export function serialDeAgora(d: Date, comHora: boolean): number {
  const base = serialDeData(d.getFullYear(), d.getMonth() + 1, d.getDate())!;
  return comHora ? base + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400 : base;
}
