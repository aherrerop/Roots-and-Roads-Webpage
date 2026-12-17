/* ============================================================
   Roots & Roads V2 — contact form submit
   Sends the enquiry + contact details to Roots & Roads by email.
   Uses FormSubmit (no backend needed; the booking Apps Script and
   the guide portal are untouched). Swap CONTACT_ENDPOINT for a
   hashed FormSubmit URL, or your own handler, when ready.
   ============================================================ */
(function () {
  "use strict";
  var form = document.getElementById("contact-form");
  if (!form) return;

  // FormSubmit AJAX endpoint — delivers to the Roots & Roads inbox.
  // NOTE: the address must be confirmed once (FormSubmit emails a link
  // on the first submission) before messages start arriving.
  var CONTACT_ENDPOINT = "https://formsubmit.co/ajax/rootsandroadstours@gmail.com";

  var statusEl = document.getElementById("contact-status");
  var btn = form.querySelector(".btn");

  var LANG = (document.documentElement.lang || "en").slice(0, 2).toLowerCase();
  var MSG = {
    en: { sending: "Sending…", ok: "Thank you! Your message has been sent — we'll be in touch soon.", err: "Something went wrong. Please email us directly at rootsandroadstours@gmail.com.", send: "Send" },
    es: { sending: "Enviando…", ok: "¡Gracias! Tu mensaje se ha enviado — te responderemos pronto.", err: "Algo ha salido mal. Escríbenos directamente a rootsandroadstours@gmail.com.", send: "Enviar" },
    fr: { sending: "Envoi…", ok: "Merci ! Votre message a été envoyé — nous vous répondrons bientôt.", err: "Une erreur s'est produite. Écrivez-nous directement à rootsandroadstours@gmail.com.", send: "Envoyer" },
    de: { sending: "Senden…", ok: "Vielen Dank! Ihre Nachricht wurde gesendet — wir melden uns bald.", err: "Etwas ist schiefgelaufen. Schreiben Sie uns direkt an rootsandroadstours@gmail.com.", send: "Senden" },
    it: { sending: "Invio…", ok: "Grazie! Il tuo messaggio è stato inviato — ti risponderemo presto.", err: "Qualcosa è andato storto. Scrivici direttamente a rootsandroadstours@gmail.com.", send: "Invia" }
  }[LANG] || null;
  var t = MSG || { sending: "Sending…", ok: "Thank you! Your message has been sent.", err: "Something went wrong. Please email us directly.", send: "Send" };

  form.addEventListener("submit", function (e) {
    e.preventDefault();
    statusEl.textContent = ""; statusEl.className = "form-status";
    if (!form.reportValidity()) return;

    var fd = new FormData(form);
    fd.append("_subject", "New website enquiry — Roots & Roads");
    fd.append("_template", "table");

    btn.disabled = true; btn.textContent = t.sending;
    fetch(CONTACT_ENDPOINT, { method: "POST", body: fd, headers: { Accept: "application/json" } })
      .then(function (r) { return r.json().catch(function () { return {}; }).then(function (j) { return { ok: r.ok, j: j }; }); })
      .then(function (res) {
        if (res.ok) {
          statusEl.textContent = t.ok; statusEl.className = "form-status ok";
          form.reset();
        } else {
          statusEl.textContent = t.err; statusEl.className = "form-status err";
        }
      })
      .catch(function () { statusEl.textContent = t.err; statusEl.className = "form-status err"; })
      .finally(function () { btn.disabled = false; btn.textContent = t.send; });
  });
})();
