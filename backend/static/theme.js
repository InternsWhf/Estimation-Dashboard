// Persisted Light/Dark theme controller.
// Expects a checkbox with id="theme-toggle".
// Applies data-theme="light" or "dark" on <html>.

(function () {
  const html   = document.documentElement;

  // Read saved preference, default to dark if missing
  const saved = localStorage.getItem('estimator-theme');
  const initial = (saved === 'light' || saved === 'dark') ? saved : 'dark';
  html.setAttribute('data-theme', initial);

  // After DOM is ready, wire the toggle
  window.addEventListener('DOMContentLoaded', () => {
    const toggle = document.getElementById('theme-toggle');
    if (!toggle) return;

    // Reflect current state
    toggle.checked = html.getAttribute('data-theme') === 'dark';

    // Listen for changes
    toggle.addEventListener('change', () => {
      const mode = toggle.checked ? 'dark' : 'light';
      html.setAttribute('data-theme', mode);
      try { localStorage.setItem('estimator-theme', mode); } catch (e) {}
    });
  });
})();
