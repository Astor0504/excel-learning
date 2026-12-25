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
  const norm = (s, abs) => s.trim().replace(/[“”]/g, '"').replace(/^=/, '').split('"')
    .map((p, i) => i % 2 ? p.toLowerCase() : p.replace(abs ? /\s/g : /[\s$]/g, '').toUpperCase().replace(/;/g, ',').replace(/(\d+(?:\.\d+)?)%/g, (_, n) => String(n / 100)).replace(/,FALSE\)/g, ',0)')).join('"');
  // Whole columns (B:B) are fine when every range in the formula uses them and the header can't change the result.
  const range = /([A-Z])\d+:([A-Z])\d+/g, headerMatters = /COUNTA|SORT|UNIQUE|FILTER|TAKE|^MATCH/;
  const matches = (value, answers, abs) => {
    const v = norm(value, abs);
    if (answers.includes(v)) return true;
    if (abs || headerMatters.test(v) || !/[A-Z]:[A-Z](?![A-Z\d])/.test(v) || new RegExp(range.source).test(v)) return false;
    return answers.map(a => a.replace(range, '$1:$2')).includes(v);
  };
  const tasks = [...document.querySelectorAll('.xc-task')];
  tasks.forEach(task => {
    const abs = !!task.dataset.abs, raw = JSON.parse(task.dataset.answers), answers = raw.map(a => norm(a, abs));
    const input = task.querySelector('.xc-input'), out = task.querySelector('.xc-feedback');
    const numeric = input && !raw[0].startsWith('=');
    task.querySelector('form').addEventListener('submit', e => {
      e.preventDefault();
      const value = input ? input.value.trim() : task.querySelector('input:checked')?.value;
      if (!value) { out.textContent = !input ? 'Choose an answer first.' : numeric ? 'Type a number first.' : 'Type a formula first.'; return; }
      const ok = !input ? value === raw[0] : numeric ? raw.some(r => Math.abs(Number(value.replace(/[$,%\s]/g, '')) - Number(r)) < 0.01) : matches(value, answers, abs);
      [task, input, out].filter(Boolean).forEach(el => { el.classList.toggle('is-correct', ok); el.classList.toggle('is-wrong', !ok); });
const dollars = !ok && abs && answers.some(a => a.replace(/\$/g, '') === norm(value));
      out.textContent = ok ? 'Correct.' : !input ? 'Not quite. Try another option or open the hint.' : numeric ? 'That isn’t the number we expected. Check the layout, or open the hint.'
        : dollars ? 'Almost. Check where the dollar signs go.' : 'That doesn’t match the model answer. Check the range and the order of the arguments, or open the hint.';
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

  import('../scroll-focus.js'); // Tables and code that scroll get a keyboard stop and a name
})();
