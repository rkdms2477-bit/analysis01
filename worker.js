// 별도 작업 공간(Web Worker)에서 Pyodide(브라우저용 Python)를 실행한다.
const BASE = 'https://cdn.jsdelivr.net/pyodide/v0.27.7/full/';
let py;
let chain = Promise.resolve();

// 화면에서 온 요청 종류 → model.py 함수 이름과 인자
const CALLS = {
  explore:      p => ['explore',      [p.sheet, p.row || '']],
  simulate:     p => ['simulate',     [JSON.stringify(p)]],
  linkage:      p => ['linkage',      [p.level]],
  final_demand: p => ['final_demand', [p.level]],
  compare:      p => ['compare',      [JSON.stringify(p.shocks)]]
};

async function handle({ id, type, payload }) {
  try {
    let result;
    if (type === 'init') {
      postMessage({ type: 'status', text: 'Python 실행 환경 준비 중…' });
      importScripts(BASE + 'pyodide.js');
      py = await loadPyodide({ indexURL: BASE });
      await py.loadPackage(['numpy', 'micropip']);
      await py.runPythonAsync("import micropip\nawait micropip.install('openpyxl==3.1.5')");
      const response = await fetch('./model.py');
      if (!response.ok) throw Error('model.py를 불러올 수 없습니다.');
      await py.runPythonAsync(await response.text());
      postMessage({ type: 'status', text: 'Excel 읽기, 분류별 집계, 계수 검증 중…' });
      py.globals.set('raw_input', new Uint8Array(payload.buffer));
      py.globals.set('class_input', payload.classText);
      await py.runPythonAsync('raw_bytes = raw_input.to_py()');
      result = await py.runPythonAsync('initialize(raw_bytes, class_input)');
      await py.runPythonAsync('del raw_input, raw_bytes, class_input');
    } else {
      const make = CALLS[type];
      if (!make) throw Error('알 수 없는 요청: ' + type);
      const [fn, args] = make(payload);
      args.forEach((a, i) => py.globals.set('arg' + i, a));
      result = py.runPython(fn + '(' + args.map((_, i) => 'arg' + i).join(',') + ')');
    }
    postMessage({ id, ok: true, result: JSON.parse(result) });
  } catch (error) {
    postMessage({ id, ok: false, error: String(error) });
  }
}
onmessage = e => { chain = chain.then(() => handle(e.data)); };
