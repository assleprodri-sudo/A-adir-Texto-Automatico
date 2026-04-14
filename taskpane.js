const STORAGE_KEY = "clinicAppointmentTemplate";

const DEFAULT_TEMPLATE = `Hola [Nombre],

Su cita ha sido registrada correctamente.

Por favor, llegue unos minutos antes.
Si necesita cambiar la cita, responda a este mensaje o contacte con la clínica.

Un cordial saludo,
Acupunctuur & Gezondheidscentrum Chen`;

function setStatus(message) {
  document.getElementById("status").textContent = message;
}

function getTemplateText() {
  return document.getElementById("templateText").value || "";
}

function setTemplateText(value) {
  document.getElementById("templateText").value = value;
}

function loadTemplate() {
  const saved = localStorage.getItem(STORAGE_KEY);
  setTemplateText(saved || DEFAULT_TEMPLATE);
  setStatus("Plantilla lista.");
}

function saveTemplate() {
  localStorage.setItem(STORAGE_KEY, getTemplateText());
  setStatus("Plantilla guardada en este navegador.");
}

function resetTemplate() {
  setTemplateText(DEFAULT_TEMPLATE);
  setStatus("Se restauró la plantilla de ejemplo.");
}

function insertTemplate() {
  const text = getTemplateText().trim();
  if (!text) {
    setStatus("La plantilla está vacía.");
    return;
  }

  const item = Office.context.mailbox.item;
  if (!item || !item.body) {
    setStatus("No se detectó una cita abierta en modo edición.");
    return;
  }

  item.body.getTypeAsync((typeResult) => {
    if (typeResult.status !== Office.AsyncResultStatus.Succeeded) {
      setStatus(`No se pudo leer el tipo de cuerpo: ${typeResult.error.message}`);
      return;
    }

    const bodyType = typeResult.value;
    const data = bodyType === Office.MailboxEnums.BodyType.Html
      ? text.replace(/\n/g, "<br>") + "<br><br>"
      : text + "\n\n";

    item.body.prependAsync(
      data,
      { coercionType: bodyType },
      (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          setStatus("Texto insertado al inicio de la cita.");
        } else {
          setStatus(`Error al insertar: ${result.error.message}`);
        }
      }
    );
  });
}

Office.onReady((info) => {
  if (info.host !== Office.HostType.Outlook) {
    setStatus("Este complemento solo funciona en Outlook.");
    return;
  }

  loadTemplate();
  document.getElementById("saveBtn").addEventListener("click", saveTemplate);
  document.getElementById("insertBtn").addEventListener("click", insertTemplate);
  document.getElementById("resetBtn").addEventListener("click", resetTemplate);
});
