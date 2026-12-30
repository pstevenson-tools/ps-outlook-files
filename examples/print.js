// Only for these example pages: shows what console.log prints, so you don't have to open the developer tools.
(() => {
  const words = (x) => (typeof x === 'string' ? x : JSON.stringify(x, null, 2));
  const log = console.log;
  console.log = (...all) => {
    log(...all);
    const show = () => {
      let box = document.querySelector('#printed');
      if (!box) { box = document.createElement('pre'); box.id = 'printed'; document.querySelector('main').append(box); }
      box.textContent += (box.textContent ? '\n' : '') + all.map(words).join(' ');
    };
    if (document.readyState === 'loading') addEventListener('DOMContentLoaded', show); else show();
  };
})();
