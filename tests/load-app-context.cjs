const fs = require('fs');
const vm = require('vm');
const path = require('path');
const XLSX = require('xlsx');

function loadAppContext(options = {}) {
  const appPath = path.resolve(process.cwd(), 'app.js');
  const code = fs.readFileSync(appPath, 'utf8');

  const sandbox = {
    console,
    setTimeout: (fn) => {
      if (typeof fn === 'function') fn();
      return 1;
    },
    clearTimeout: () => {},
    window: {},
    document: {
      addEventListener: () => {},
      getElementById: () => null,
      querySelector: () => null,
      querySelectorAll: () => [],
      createElement: () => ({ style: {}, className: '', innerHTML: '', textContent: '' }),
      body: { appendChild: () => {} }
    },
    XLSX: options.useRealXlsx ? XLSX : { utils: {} },
    FileReader: function FileReader() {},
  };

  sandbox.window = sandbox;
  vm.createContext(sandbox);
  vm.runInContext(code, sandbox, { filename: 'app.js' });

  return sandbox;
}

module.exports = { loadAppContext };
