import { chartSpaceFormatSource } from './chunk-3XKF7JBA.js';
import { chartExStyleSpace } from 'ooxml-core/chart';

function chartExSpaceFormatSource(space, theme) {
  let source = chartSpaceFormatSource(chartExStyleSpace(space), {
    ...theme ? { theme } : {},
    advanced: true
  }), { axisOptions: _axes, seriesOptions: _series, ...common } = source;
  return {
    ...common,
    element(target) {
      let view = source.element(target);
      return { ...view, support: { ...view.support, secondaryAxis: false } };
    }
  };
}

export { chartExSpaceFormatSource };
