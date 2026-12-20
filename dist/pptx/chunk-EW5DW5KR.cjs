'use strict';

// src/pptx/export/handout-layout.ts
var A4_PORTRAIT = {
  width: 210,
  height: 297,
  marginTop: 12,
  marginRight: 12,
  marginBottom: 12,
  marginLeft: 12
};
var A4_LANDSCAPE = {
  width: 297,
  height: 210,
  marginTop: 12,
  marginRight: 12,
  marginBottom: 12,
  marginLeft: 12
};
var HANDOUT_OPTIONS = [1, 2, 3, 4, 6, 9];
function isHandoutSlidesPerPage(value) {
  return HANDOUT_OPTIONS.includes(value);
}
var CELL_GAP = 4;
var THREE_PER_PAGE_SLIDE_FRACTION = 0.45;
var GRID_MAP = {
  1: { rows: 1, columns: 1 },
  2: { rows: 2, columns: 1 },
  3: { rows: 3, columns: 1 },
  4: { rows: 2, columns: 2 },
  6: { rows: 3, columns: 2 },
  9: { rows: 3, columns: 3 }
};
function getHandoutGrid(slidesPerPage) {
  return GRID_MAP[slidesPerPage] ?? { rows: 3, columns: 2 };
}
function computePageCount(slideCount, slidesPerPage) {
  if (slideCount <= 0) {
    return 0;
  }
  return Math.ceil(slideCount / slidesPerPage);
}
function computePageCells(pageIndex, slidesPerPage, totalSlides, startSlideIndex, page = A4_PORTRAIT) {
  const grid = getHandoutGrid(slidesPerPage);
  const printableWidth = page.width - page.marginLeft - page.marginRight;
  const printableHeight = page.height - page.marginTop - page.marginBottom;
  const isThreePerPage = slidesPerPage === 3;
  const cells = [];
  if (isThreePerPage) {
    const slideAreaWidth = printableWidth * THREE_PER_PAGE_SLIDE_FRACTION;
    const cellHeight = (printableHeight - CELL_GAP * (grid.rows - 1)) / grid.rows;
    for (let row = 0; row < grid.rows; row++) {
      const slideIdx = startSlideIndex + row;
      cells.push({
        slideIndex: slideIdx < totalSlides ? slideIdx : -1,
        row,
        col: 0,
        x: 0,
        y: row * (cellHeight + CELL_GAP),
        width: slideAreaWidth,
        height: cellHeight
      });
    }
  } else {
    const cellWidth = (printableWidth - CELL_GAP * (grid.columns - 1)) / grid.columns;
    const cellHeight = (printableHeight - CELL_GAP * (grid.rows - 1)) / grid.rows;
    let cellIndex = 0;
    for (let row = 0; row < grid.rows; row++) {
      for (let col = 0; col < grid.columns; col++) {
        const slideIdx = startSlideIndex + cellIndex;
        cells.push({
          slideIndex: slideIdx < totalSlides ? slideIdx : -1,
          row,
          col,
          x: col * (cellWidth + CELL_GAP),
          y: row * (cellHeight + CELL_GAP),
          width: cellWidth,
          height: cellHeight
        });
        cellIndex++;
      }
    }
  }
  return {
    pageIndex,
    cells,
    hasNoteLines: isThreePerPage
  };
}
function computeHandoutLayout(slideIndices, slidesPerPage, orientation = "portrait") {
  const totalSlides = slideIndices.length;
  if (totalSlides === 0) {
    return [];
  }
  const pageDimensions = orientation === "landscape" ? A4_LANDSCAPE : A4_PORTRAIT;
  const pageCount = computePageCount(totalSlides, slidesPerPage);
  const pages = [];
  for (let p = 0; p < pageCount; p++) {
    const startSlideIndex = p * slidesPerPage;
    const page = computePageCells(p, slidesPerPage, totalSlides, startSlideIndex, pageDimensions);
    const remappedCells = page.cells.map((cell) => ({
      ...cell,
      slideIndex: cell.slideIndex >= 0 && cell.slideIndex < totalSlides ? slideIndices[cell.slideIndex] : -1
    }));
    pages.push({ ...page, cells: remappedCells });
  }
  return pages;
}
function getPrintableArea(orientation = "portrait") {
  const page = orientation === "landscape" ? A4_LANDSCAPE : A4_PORTRAIT;
  return {
    width: page.width - page.marginLeft - page.marginRight,
    height: page.height - page.marginTop - page.marginBottom
  };
}
function generateNoteLineCount() {
  return 8;
}

exports.A4_LANDSCAPE = A4_LANDSCAPE;
exports.A4_PORTRAIT = A4_PORTRAIT;
exports.HANDOUT_OPTIONS = HANDOUT_OPTIONS;
exports.computeHandoutLayout = computeHandoutLayout;
exports.computePageCells = computePageCells;
exports.computePageCount = computePageCount;
exports.generateNoteLineCount = generateNoteLineCount;
exports.getHandoutGrid = getHandoutGrid;
exports.getPrintableArea = getPrintableArea;
exports.isHandoutSlidesPerPage = isHandoutSlidesPerPage;
