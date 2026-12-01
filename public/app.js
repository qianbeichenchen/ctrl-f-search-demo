const S = GC.Spread.Sheets;
const designer = new S.Designer.Designer(document.getElementById('designer'));
const spread = designer.getWorkbook();
let sheet = spread.getActiveSheet();
window.spread = spread;

// 仅生成公开的模拟数据，不配置或嵌入许可证密钥。
spread.suspendPaint();
try {
  sheet.name('销售明细');
  sheet.setRowCount(2000);
  sheet.setColumnCount(6);
  const cities = ['北京', '上海', '广州', '深圳'];
  const products = ['SpreadJS', 'GcExcel', '报表组件'];
  sheet.setArray(0, 0, Array.from({ length: 2000 }, (_, row) => [
    `SO-${String(row + 1).padStart(5, '0')}`,
    cities[row % cities.length],
    `示例客户 ${row + 1}`,
    products[row % products.length],
    1200 + row * 3.5,
    row % 10 === 0 ? '重点跟进' : '常规订单'
  ]));
  ['订单编号', '城市', '客户', '产品', '金额', '备注'].forEach((name, col) => {
    sheet.setValue(0, col, name, S.SheetArea.colHeader);
    sheet.setColumnWidth(col, [145, 120, 180, 160, 160, 200][col]);
  });
  sheet.getRange(-1, -1, -1, -1).font('14px Microsoft YaHei');
  sheet.getRange(-1, 4, -1, 1).formatter('¥#,##0.00');
  sheet.getCell(0, 1).backColor('#dbeafe');
  const originalStyle = new S.Style();
  originalStyle.backColor = '#dcfce7';
  sheet.conditionalFormats.addSpecificTextRule(
    S.ConditionalFormatting.TextComparisonOperators.contains,
    '重点跟进', originalStyle, [new S.Range(0, 5, 2000, 1)]
  );
} finally {
  spread.resumePaint();
}

const demo = document.getElementById('demo');
const bar = document.getElementById('search-bar');
const query = document.getElementById('query');
const counter = document.getElementById('result-count');
const previous = document.getElementById('previous');
const next = document.getElementById('next');
const openButton = document.getElementById('open-search');
let matches = [];
let current = -1;
let allRule = null;
let currentRule = null;
let originalPriorities = [];
let timer;
let generation = 0;
let dirty = true;
let composing = false;

function removeHighlights() {
  spread.suspendPaint();
  try {
    if (currentRule) sheet.conditionalFormats.removeRule(currentRule);
    if (allRule) sheet.conditionalFormats.removeRule(allRule);
    currentRule = allRule = null;
    // 删除临时规则不会自动还原已有规则的优先级编号。
    const remaining = sheet.conditionalFormats.getRules();
    for (const { rule, priority } of originalPriorities) {
      if (remaining.includes(rule)) rule.priority(priority);
    }
    originalPriorities = [];
  } finally {
    spread.resumePaint();
  }
}

function updateCounter() {
  previous.disabled = next.disabled = dirty || matches.length === 0;
  counter.textContent = !query.value ? '输入关键词' : dirty ? '正在查找…' : matches.length ? `${current + 1} / ${matches.length} 格` : '未找到匹配项';
}

function markCurrent(scroll) {
  if (current < 0) return;
  const { row, col } = matches[current];
  const range = new S.Range(row, col, 1, 1);
  spread.suspendPaint();
  try {
    if (!currentRule) {
      const style = new S.Style();
      style.backColor = '#fb923c';
      currentRule = sheet.conditionalFormats.addFormulaRule('TRUE', style, [range]);
      currentRule.priority(1);
    } else {
      currentRule.ranges([range]);
    }
    if (scroll) {
      sheet.setActiveCell(row, col);
      sheet.showCell(row, col, S.VerticalPosition.center, S.HorizontalPosition.center);
    }
  } finally {
    spread.resumePaint();
  }
  updateCounter();
}

async function search(scroll = true) {
  clearTimeout(timer);
  const ticket = ++generation;
  const keyword = query.value.toLowerCase();
  removeHighlights();
  matches = [];
  current = -1;
  dirty = keyword.length > 0;
  updateCounter();
  if (!keyword || bar.hidden) return;

  const started = performance.now();
  const used = sheet.getUsedRange(S.UsedRangeType.data | S.UsedRangeType.formula);
  const found = [];
  const ranges = [];
  let checked = 0;
  let sliceStarted = performance.now();
  if (used) {
    for (let row = used.row; row < used.row + used.rowCount; row++) {
      for (let col = used.col; col < used.col + used.colCount; col++) {
        // 使用显示文本进行字面包含匹配；*、?、[ 等均作为普通字符。
        if (sheet.getText(row, col).toLowerCase().includes(keyword)) {
          found.push({ row, col });
          const last = ranges[ranges.length - 1];
          if (last && last.row === row && last.col + last.colCount === col) last.colCount++;
          else ranges.push(new S.Range(row, col, 1, 1));
        }
        checked++;
        // 分片让出主线程，并允许新输入/关闭操作取消过期搜索。
        if (checked % 256 === 0 && performance.now() - sliceStarted > 12) {
          await new Promise(resolve => setTimeout(resolve, 0));
          if (ticket !== generation) return;
          sliceStarted = performance.now();
        }
      }
    }
  }
  if (ticket !== generation) return;
  const searched = performance.now();
  matches = found;
  current = found.length ? 0 : -1;
  dirty = false;
  spread.suspendPaint();
  try {
    if (ranges.length) {
      originalPriorities = sheet.conditionalFormats.getRules()
        .map(rule => ({ rule, priority: rule.priority() }))
        .sort((a, b) => a.priority - b.priority);
      const style = new S.Style();
      style.backColor = '#fef08a';
      allRule = sheet.conditionalFormats.addFormulaRule('TRUE', style, ranges);
      allRule.priority(1);
      markCurrent(scroll);
    }
  } finally {
    spread.resumePaint();
  }
  updateCounter();
  console.table({ checkedCells: checked, matchedCells: found.length,
    searchMs: +(searched - started).toFixed(2),
    highlightUpdateMs: +(performance.now() - searched).toFixed(2) });
}

function startSearch(scroll = true) {
  search(scroll).catch(error => {
    console.error('搜索失败', error);
    counter.textContent = '搜索失败，请查看控制台';
    previous.disabled = next.disabled = true;
  });
}

function scheduleSearch(scroll = true) {
  clearTimeout(timer);
  generation++;
  dirty = true;
  matches = [];
  current = -1;
  removeHighlights();
  updateCounter();
  timer = setTimeout(() => startSearch(scroll), 250);
}

function navigate(step) {
  if (dirty) { startSearch(); return; }
  if (!matches.length) return;
  current = (current + step + matches.length) % matches.length;
  markCurrent(true);
}

function openSearch() {
  if (sheet.isEditing() && !sheet.endEdit()) return;
  const wasHidden = bar.hidden;
  bar.hidden = false;
  openButton.setAttribute('aria-expanded', 'true');
  designer.refresh();
  query.focus();
  query.select();
  if (wasHidden) startSearch();
}

function closeSearch() {
  clearTimeout(timer);
  generation++;
  removeHighlights();
  matches = [];
  current = -1;
  dirty = true;
  bar.hidden = true;
  openButton.setAttribute('aria-expanded', 'false');
  designer.refresh();
  spread.focus();
}

openButton.addEventListener('click', openSearch);
document.getElementById('close-search').addEventListener('click', closeSearch);
previous.addEventListener('click', () => navigate(-1));
next.addEventListener('click', () => navigate(1));
query.addEventListener('compositionstart', () => { composing = true; clearTimeout(timer); generation++; });
query.addEventListener('compositionend', () => { composing = false; scheduleSearch(); });
query.addEventListener('input', () => { if (!composing) scheduleSearch(); });

// 捕获阶段处理，避免表格编辑器或浏览器先处理同一快捷键。
function handleKeyDown(event) {
  // 删除工作表等操作后焦点可能回到 body；此时仍由页面的查找入口接管。
  if (!demo.contains(event.target) && event.target !== document.body) return;
  const inSearchBar = bar.contains(event.target);
  if (inSearchBar) event.stopImmediatePropagation();
  if (event.isComposing || composing) return;
  if ((event.ctrlKey || event.metaKey) && !event.altKey && event.key.toLowerCase() === 'f') {
    event.preventDefault();
    event.stopImmediatePropagation();
    openSearch();
  } else if (!bar.hidden && event.key === 'Escape') {
    event.preventDefault();
    event.stopImmediatePropagation();
    closeSearch();
  } else if (inSearchBar && event.key === 'Enter') {
    event.preventDefault();
    event.stopImmediatePropagation();
    navigate(event.shiftKey ? -1 : 1);
  }
}

spread.bind(S.Events.CellChanged, (_sender, args) => {
  if (args.sheet === sheet && args.sheetArea === S.SheetArea.viewport && ['value', 'formula', 'formatter'].includes(args.propertyName)
    && !bar.hidden && query.value) scheduleSearch(false);
});
spread.bind(S.Events.RangeChanged, (_sender, args) => {
  if (args.sheet === sheet && !bar.hidden && query.value) scheduleSearch(false);
});
spread.bind(S.Events.ActiveSheetChanged, () => {
  clearTimeout(timer);
  generation++;
  removeHighlights();
  sheet = spread.getActiveSheet();
  matches = [];
  current = -1;
  dirty = true;
  if (!bar.hidden) startSearch(false);
});
spread.focus();
