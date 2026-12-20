import { loadXlsxChartEngine } from 'ooxml-core/xlsx';

// src/xlsx/chart-loader.ts
var kit, loading, loadedChartUiKit = () => kit;
function loadChartUiKit() {
  return loading ??= Promise.all([import('./chart-ui-kit-F47L5SHI.js'), loadXlsxChartEngine()]).then(
    ([module]) => kit = module,
    (error) => {
      throw loading = void 0, error;
    }
  ), loading;
}

export { loadChartUiKit, loadedChartUiKit };
