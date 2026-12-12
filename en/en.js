(() => {
  const root = document.documentElement, store = {
    get(k) { try { return localStorage.getItem(k); } catch { return null; } },
    set(k, v) { try { localStorage.setItem(k, v); } catch {} }
  };
  const theme = document.getElementById('enTheme');
  const label = () => { theme.textContent = root.dataset.theme === 'dark' ? 'Light mode' : 'Dark mode'; };
  label();
  theme.addEventListener('click', () => { root.dataset.theme = root.dataset.theme === 'dark' ? 'light' : 'dark'; store.set('theme', root.dataset.theme); label(); });

  // Ignore case, spaces, $ and 0/FALSE differences outside quoted text. Curly quotes are accepted too.
  const norm = s => s.trim().replace(/[“”]/g, '"').replace(/^=/, '').split('"')
    .map((p, i) => i % 2 ? p.toLowerCase() : p.replace(/[\s$]/g, '').toUpperCase().replace(/;/g, ',').replace(/,FALSE\)/g, ',0)')).join('"');
  const tasks = [...document.querySelectorAll('.xc-task')];
  tasks.forEach(task => {
    const answers = JSON.parse(task.dataset.answers).map(norm);
    const input = task.querySelector('.xc-input'), out = task.querySelector('.xc-feedback');
    task.querySelector('form').addEventListener('submit', e => {
      e.preventDefault();
      if (!input.value.trim()) { out.textContent = 'Type a formula first.'; return; }
      const ok = answers.includes(norm(input.value));
      [task, input, out].forEach(el => { el.classList.toggle('is-correct', ok); el.classList.toggle('is-wrong', !ok); });
      out.textContent = ok ? 'Correct.' : 'That doesn’t match the model answer. Check the range and the order of the arguments, or open the hint.';
      document.getElementById('enScore').textContent = tasks.filter(t => t.classList.contains('is-correct')).length;
    });
  });

  const copy = document.getElementById('enCopy');
  copy?.addEventListener('click', async () => {
    const tsv = [...document.querySelectorAll('#enData tbody tr')].map(r => [...r.querySelectorAll('td')].map(c => c.textContent).join('\t')).join('\n');
    try { await navigator.clipboard.writeText(tsv); copy.textContent = 'Copied'; } catch { copy.textContent = 'Couldn’t copy. Select the table instead.'; }
    setTimeout(() => { copy.textContent = 'Copy table'; }, 2500);
  });

  document.querySelectorAll('.checklist input').forEach(box => {
    const key = `en:${location.pathname.split('/').pop().replace('.html', '')}:${box.dataset.key}`;
    box.checked = store.get(key) === '1';
    box.addEventListener('change', () => store.set(key, box.checked ? '1' : '0'));
  });
})();
