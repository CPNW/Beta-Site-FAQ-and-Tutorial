(() => {
  const root = document.documentElement;
  const system = window.matchMedia("(prefers-color-scheme: dark)");
  const storageKey = "cpnw-help-theme";

  function readPreference() {
    try {
      const value = localStorage.getItem(storageKey);
      return value === "dark" || value === "light" ? value : null;
    } catch {
      return null;
    }
  }

  let preference = readPreference();
  let toggle;

  function applyTheme() {
    const theme = preference ?? (system.matches ? "dark" : "light");
    root.dataset.bsTheme = theme;
    if (toggle) toggle.textContent = theme === "dark" ? "Light mode" : "Dark mode";
  }

  applyTheme();
  system.addEventListener("change", applyTheme);
  window.addEventListener("storage", (event) => {
    if (event.key !== storageKey && event.key !== null) return;
    preference = readPreference();
    applyTheme();
  });

  document.addEventListener("DOMContentLoaded", () => {
    toggle = document.querySelector("[data-theme-toggle]");
    if (!toggle) return;

    applyTheme();
    toggle.hidden = false;
    toggle.addEventListener("click", () => {
      preference = root.dataset.bsTheme === "dark" ? "light" : "dark";
      try {
        localStorage.setItem(storageKey, preference);
      } catch {
        // The current page can still switch themes when storage is unavailable.
      }
      applyTheme();
    });
  });
})();
