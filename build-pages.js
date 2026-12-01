const fs = require('fs');
const path = require('path');

const GAS_URL = 'https://script.google.com/macros/s/AKfycbxHNkYEJpmOnwMZ-GOWt9hwxLPnbnqVa9KsieO60XOHGjxMBHBg3b6ooysI9L5QOxXI4g/exec';

function resolveIncludes(content, depth = 0) {
  if (depth > 5) return content;
  return content.replace(/<\?[\s\S]*?\?>/g, (tag) => {
    if (/ScriptApp\.getService\(\)\.getUrl\(\)/i.test(tag)) return GAS_URL;
    const match = tag.match(/['"]([A-Za-z0-9_\-]+(?:\.html)?)['"]/);
    if (match) {
      const fileWithExt = match[1].endsWith('.html') ? match[1] : `${match[1]}.html`;
      const filePath = path.join(__dirname, fileWithExt);
      if (fs.existsSync(filePath)) {
        return resolveIncludes(fs.readFileSync(filePath, 'utf8'), depth + 1);
      }
    }
    console.warn('Tag server diabaikan:', tag);
    return '';
  });
}

let html = fs.readFileSync(path.join(__dirname, 'Index.html'), 'utf8');
html = resolveIncludes(html);

if (!html.includes('function handleLogin') && !html.includes('handleLogin =')) {
  const sharedPath = path.join(__dirname, 'Shared_Assets.html');
  if (fs.existsSync(sharedPath)) {
    const sharedContent = resolveIncludes(fs.readFileSync(sharedPath, 'utf8'));
    html = html.replace(/<\/body>/i, sharedContent + '\n</body>');
  }
}

const bridgeScript = `
<script>
(function() {
  const GAS_API_URL = "${GAS_URL}";

  document.addEventListener('submit', function(e) {
    e.preventDefault();
  }, true);

  function createRunner(onSuccess, onFailure, userObj) {
    return new Proxy({}, {
      get(_, prop) {
        if (prop === 'withSuccessHandler') return (fn) => createRunner(fn, onFailure, userObj);
        if (prop === 'withFailureHandler') return (fn) => createRunner(onSuccess, fn, userObj);
        if (prop === 'withUserObject') return (obj) => createRunner(onSuccess, onFailure, obj);
        return (...args) => {
          fetch(GAS_API_URL, {
            method: 'POST',
            headers: { 'Content-Type': 'text/plain;charset=utf-8' },
            body: JSON.stringify({ action: String(prop), args: args })
          })
          .then(async res => {
            const text = await res.text();
            try {
              return JSON.parse(text);
            } catch (e) {
              throw new Error('Respons server bukan JSON: ' + text.slice(0, 150));
            }
          })
          .then(data => {
            if (data && data.status === 'error') {
              if (onFailure) onFailure(new Error(data.message), userObj);
              else alert('Error Server: ' + data.message);
            } else {
              if (onSuccess) onSuccess(data ? data.result : null, userObj);
            }
          })
          .catch(err => {
            if (onFailure) onFailure(err, userObj);
            else alert('Gagal terhubung ke server: ' + err.message);
          });
        };
      }
    });
  }

  window.google = window.google || {};
  window.google.script = window.google.script || {};
  window.google.script.run = createRunner(null, null, undefined);
  window.google.script.url = window.google.script.url || {
    getLocation: function(cb) {
      const params = {};
      new URLSearchParams(window.location.search).forEach((v, k) => { params[k] = v; });
      cb({ parameter: params, parameters: params, hash: window.location.hash.replace(/^#/, '') });
    }
  };
  window.google.script.history = window.google.script.history || {
    push: function(state, params, hash) { window.history.pushState(state, '', hash ? '#' + hash : ''); },
    replace: function(state, params, hash) { window.history.replaceState(state, '', hash ? '#' + hash : ''); },
    setChangeHandler: function() {}
  };
})();
</script>
`;

if (/<head[^>]*>/i.test(html)) {
  html = html.replace(/<head[^>]*>/i, (match) => match + '\n' + bridgeScript);
} else {
  html = bridgeScript + '\n' + html;
}

fs.mkdirSync(path.join(__dirname, 'docs'), { recursive: true });
fs.writeFileSync(path.join(__dirname, 'docs', 'index.html'), html, 'utf8');
console.log('SUKSES: docs/index.html selesai dibangun. Ukuran:', html.length, 'karakter.');
