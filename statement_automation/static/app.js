(() => {
  function formatElapsed(totalSeconds) {
    const minutes = String(Math.floor(totalSeconds / 60)).padStart(2, "0");
    const seconds = String(totalSeconds % 60).padStart(2, "0");
    return `${minutes}:${seconds}`;
  }

  document.addEventListener("DOMContentLoaded", () => {
    const modal = document.querySelector("[data-loading-modal]");
    if (!modal) {
      return;
    }

    const forms = Array.from(document.querySelectorAll("form[data-async-submit]"));

    const titleNode = modal.querySelector("[data-loading-title]");
    const descriptionNode = modal.querySelector("[data-loading-description]");
    const elapsedNode = modal.querySelector("[data-loading-elapsed]");
    let timerId = null;
    let startedAt = 0;

    const showModal = (title, description) => {
      if (timerId !== null) {
        window.clearInterval(timerId);
      }

      startedAt = Date.now();
      titleNode.textContent = title;
      descriptionNode.textContent = description;
      elapsedNode.textContent = "00:00";
      modal.hidden = false;

      timerId = window.setInterval(() => {
        const elapsedSeconds = Math.floor((Date.now() - startedAt) / 1000);
        elapsedNode.textContent = formatElapsed(elapsedSeconds);
      }, 1000);
    };

    const hideModal = () => {
      modal.hidden = true;
      if (timerId !== null) {
        window.clearInterval(timerId);
        timerId = null;
      }
    };

    const setBusy = (form, busy) => {
      form.dataset.submitting = busy ? "true" : "false";
      form.querySelectorAll("button").forEach((button) => {
        button.disabled = busy;
      });
    };

    const resetUiState = () => {
      hideModal();
      forms.forEach((form) => {
        setBusy(form, false);
      });
    };

    resetUiState();
    window.addEventListener("pageshow", resetUiState);
    window.addEventListener("pagehide", hideModal);

    forms.forEach((form) => {
      form.addEventListener("submit", async (event) => {
        if (form.dataset.submitting === "true") {
          event.preventDefault();
          return;
        }

        event.preventDefault();
        setBusy(form, true);
        showModal(
          form.dataset.loadingTitle || "Обрабатываем запрос",
          form.dataset.loadingDescription || "Подождите немного, окно закроется автоматически."
        );

        try {
          const response = await window.fetch(form.action, {
            method: form.method || "POST",
            body: new window.FormData(form),
            headers: {
              "Accept": "application/json",
              "X-Requested-With": "fetch",
            },
          });
          const payload = await response.json().catch(() => ({}));

          if (!response.ok) {
            throw new Error(payload.error || "Не удалось обработать запрос.");
          }
          if (!payload.redirect_url) {
            throw new Error("Сервер не вернул ссылку на результат.");
          }

          window.location.assign(payload.redirect_url);
        } catch (error) {
          hideModal();
          setBusy(form, false);
          window.alert(error.message || "Не удалось обработать запрос.");
        }
      });
    });
  });
})();
