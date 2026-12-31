/**
 * Adaptador seguro de Office.js para el Nuevo Outlook de Microsoft 365.
 * Nunca envía correos automáticamente ni borra historial/firma en respuestas o reenvíos.
 */

export function initOffice() {
  return new Promise((resolve) => {
    if (typeof Office === "undefined") {
      resolve({ inOutlook: false, isCompose: false, reason: "Office.js no disponible (modo navegador local)." });
      return;
    }
    Office.onReady((info) => {
      if (info.host !== Office.HostType.Outlook) {
        resolve({ inOutlook: false, isCompose: false, reason: "El complemento se ejecutó fuera de Outlook." });
        return;
      }
      const status = checkComposeMode();
      resolve({ inOutlook: true, ...status });
    });
  });
}

export function checkComposeMode() {
  const item = Office?.context?.mailbox?.item;
  if (!item) {
    return { isCompose: false, reason: "No hay ningún mensaje abierto actualmente." };
  }
  // En modo redacción existen item.subject.setAsync y item.body.prependAsync
  const isCompose =
    typeof item.subject?.setAsync === "function" &&
    typeof item.body?.prependAsync === "function";

  return {
    isCompose,
    reason: isCompose ? "OK" : "El mensaje actual está en modo lectura."
  };
}

export async function getAutoVariables() {
  const item = Office?.context?.mailbox?.item;
  const auto = {};
  if (!item) return auto;

  try {
    if (typeof item.subject?.getAsync === "function") {
      auto.ASUNTO_ACTUAL = await new Promise((res) =>
        item.subject.getAsync((r) => res(r.status === Office.AsyncResultStatus.Succeeded ? r.value : ""))
      );
    }
    auto.USUARIO_CORREO = Office.context.mailbox.userProfile?.emailAddress || "";
    auto.USUARIO_NOMBRE = Office.context.mailbox.userProfile?.displayName || "";
    auto.FECHA_HOY = new Date().toISOString().split("T")[0];
  } catch {
    // Continuar con valores vacíos si alguna API no está disponible
  }
  return auto;
}

function toEmailObjects(list) {
  return list
    .map((e) => e.trim())
    .filter(Boolean)
    .map((emailAddress) => ({ emailAddress }));
}

function mergeRecipients(existingList, newList) {
  const map = new Map();
  for (const r of existingList || []) {
    if (r.emailAddress) map.set(r.emailAddress.toLowerCase(), { emailAddress: r.emailAddress });
  }
  for (const r of newList || []) {
    if (r.emailAddress) map.set(r.emailAddress.toLowerCase(), r);
  }
  return Array.from(map.values());
}

export async function applyRecipients(fieldApi, emails, shouldMerge = true) {
  if (!fieldApi || !Array.isArray(emails) || emails.length === 0) return;
  const incoming = toEmailObjects(emails);

  if (shouldMerge && typeof fieldApi.getAsync === "function") {
    const existing = await new Promise((res) =>
      fieldApi.getAsync((r) => (r.status === Office.AsyncResultStatus.Succeeded ? res(r.value) : res([])))
    );
    const merged = mergeRecipients(existing, incoming);
    await new Promise((res, rej) =>
      fieldApi.setAsync(merged, (r) =>
        r.status === Office.AsyncResultStatus.Succeeded ? res() : rej(r.error)
      )
    );
  } else {
    await new Promise((res, rej) =>
      fieldApi.setAsync(incoming, (r) =>
        r.status === Office.AsyncResultStatus.Succeeded ? res() : rej(r.error)
      )
    );
  }
}

export async function insertDraftIntoOutlook({ to, cc, bcc, subject, bodyHtml, attachments, mergeRecipientsFlag, attachmentManager }) {
  const item = Office?.context?.mailbox?.item;
  if (!item) {
    throw new Error("No hay un mensaje abierto en Outlook.");
  }

  // 1. Destinatarios
  await applyRecipients(item.to, to, mergeRecipientsFlag);
  await applyRecipients(item.cc, cc, mergeRecipientsFlag);
  await applyRecipients(item.bcc, bcc, mergeRecipientsFlag);

  // 2. Asunto
  if (subject) {
    await new Promise((res, rej) =>
      item.subject.setAsync(subject, (r) =>
        r.status === Office.AsyncResultStatus.Succeeded ? res() : rej(r.error)
      )
    );
  }

  // 3. Cuerpo HTML: prependAsync preserva historial, respuestas previas y firma
  await new Promise((res, rej) =>
    item.body.prependAsync(
      bodyHtml,
      { coercionType: Office.CoercionType.Html },
      (r) => (r.status === Office.AsyncResultStatus.Succeeded ? res() : rej(r.error))
    )
  );

  // 4. Adjuntos (requiere Mailbox 1.8+)
  const attachmentErrors = [];
  for (const file of attachments || []) {
    if (typeof item.addFileAttachmentFromBase64Async !== "function") {
      attachmentErrors.push(
        `Tu versión de Outlook no admite adjuntar automáticamente "${file.name}". Adjúntalo manualmente.`
      );
      continue;
    }
    try {
      const base64 = await attachmentManager.fileToBase64(file);
      await new Promise((res, rej) =>
        item.addFileAttachmentFromBase64Async(base64, file.name, (r) =>
          r.status === Office.AsyncResultStatus.Succeeded ? res() : rej(r.error)
        )
      );
    } catch (err) {
      attachmentErrors.push(`No se pudo adjuntar "${file.name}": ${err?.message || "Error desconocido"}`);
    }
  }

  return { attachmentErrors };
}
