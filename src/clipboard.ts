/** Copia texto para a área de transferência. Em página sem HTTPS usa o modo antigo (textarea + execCommand). */
export async function copiarTexto(texto: string): Promise<void> {
  if (navigator.clipboard && window.isSecureContext) {
    try {
      await navigator.clipboard.writeText(texto);
      return;
    } catch {
      // sem foco ou sem gesto do usuário: tenta o modo antigo
    }
  }
  const campo = document.createElement("textarea");
  campo.value = texto;
  campo.setAttribute("readonly", "");
  Object.assign(campo.style, { position: "fixed", opacity: "0", top: "0", left: "0" });
  document.body.appendChild(campo);
  campo.select();
  const ok = document.execCommand("copy");
  campo.remove();
  if (!ok) throw new Error("Não foi possível copiar.");
}
