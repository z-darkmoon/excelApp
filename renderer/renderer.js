const { ipcRenderer } = require('electron');
const echarts = require('echarts');

let parsedData = null;
let currentSubject = null;
let currentClass = null;
let currentStep = 10;
let currentPassLine = 60;
let currentExcellent = 100;  // 优秀线，默认100分
let charts = {};

function getOrCreateChart(domId) {
  const dom = document.getElementById(domId);
  if (charts[domId]) {
    charts[domId].dispose();
  }
  charts[domId] = echarts.init(dom);
  return charts[domId];
}

window.addEventListener('resize', () => {
  Object.values(charts).forEach(c => c.resize());
});

// ===== 根据原始分数、步长、及格线、优秀线 动态计算分数段 =====
function computeRanges(scores, step, passLine, excellentLine) {
  if (!scores || scores.length === 0) return null;
  const valid = scores.filter(s => !isNaN(s) && s !== 0);
  if (valid.length === 0) return null;

  const max = Math.max(...valid);
  const min = Math.min(...valid);
  const avg = (valid.reduce((a, b) => a + b, 0) / valid.length).toFixed(1);
  const sorted = [...valid].sort((a, b) => a - b);
  const median = sorted[Math.floor(sorted.length / 2)];

  // 构建分数段：第一档 0~及格线，之后按步长分
  const ranges = [];
  const counts = [];

  // 第一档：0 ~ 及格线（不及格段）
  ranges.push(`0~${passLine}`);
  counts.push(valid.filter(s => s < passLine).length);

  // 从及格线开始按步长分档
  const rangeEnd = Math.ceil(max / step) * step + step;
  for (let lo = passLine; lo < rangeEnd; lo += step) {
    const hi = lo + step;
    const label = `${lo}~${hi}`;
    const cnt = valid.filter(s => {
      if (lo + step >= max) return s >= lo && s <= hi;
      return s >= lo && s < hi;
    }).length;
    ranges.push(label);
    counts.push(cnt);
  }

  // 去掉末尾全为0的档位
  while (ranges.length > 2 && counts[counts.length - 1] === 0) {
    ranges.pop();
    counts.pop();
  }

  // 及格率
  const passRate = (valid.filter(s => s >= passLine).length / valid.length * 100).toFixed(1);
  // 优秀率（≥优秀线）
  const excellentCount = valid.filter(s => s >= excellentLine).length;
  const excellentRate = (excellentCount / valid.length * 100).toFixed(1);

  return {
    subject: '',
    count: valid.length,
    max, min, avg, median,
    passLine,
    passRate, excellentLine, excellentRate, excellentCount,
    rangeLabels: ranges,
    rangeCounts: counts,
    step
  };
}

// 获取某科某班的统计
function getStats(subject, classFilter) {
  const scores = classFilter
    ? parsedData.rawScores.byClass[classFilter][subject]
    : parsedData.rawScores.overall[subject];
  return computeRanges(scores, currentStep, currentPassLine, currentExcellent);
}

async function openFile() {
  document.getElementById('status').textContent = '正在选择文件...';
  const filePath = await ipcRenderer.invoke('open-file');
  if (!filePath) {
    document.getElementById('status').textContent = '未选择文件';
    return;
  }
  document.getElementById('status').textContent = '正在解析: ' + filePath.split(/[\\/]/).pop();

  parsedData = await ipcRenderer.invoke('parse-excel', filePath);
  if (parsedData.error) {
    document.getElementById('status').textContent = '错误: ' + parsedData.error;
    return;
  }

  const fileName = filePath.split(/[\\/]/).pop();
  // 计算有效总人数
  const sc = parsedData.studentCounts;
  let validTotal = 0;
  parsedData.classes.forEach(cls => {
    const v = sc.byClass[cls].valid[parsedData.totalCol || parsedData.subjects[0]];
    if (v) validTotal += v;
  });
  document.getElementById('status').textContent =
    `${fileName} | ${parsedData.totalRows}人(含缺考) | 有效${validTotal}人 | ${parsedData.classes.length}个班级`;
  renderDashboard();
}

function renderDashboard() {
  if (!parsedData) return;

  document.getElementById('selectors').style.display = 'flex';
  document.getElementById('dashboard').style.display = 'block';
  document.getElementById('welcome').style.display = 'none';

  const subjectSelect = document.getElementById('subjectSelect');
  subjectSelect.innerHTML = '';
  const allSubjects = [...parsedData.subjects];
  const tc = parsedData.totalCol;
  if (tc && !allSubjects.includes(tc)) {
    allSubjects.push(tc);
  }
  // 兜底
  const overallKeys = Object.keys(parsedData.rawScores.overall);
  overallKeys.forEach(k => {
    if (!allSubjects.includes(k)) allSubjects.push(k);
  });
  allSubjects.forEach(s => {
    const opt = document.createElement('option');
    opt.value = s;
    opt.textContent = s;
    subjectSelect.appendChild(opt);
  });
  // 默认选中英语
  const defaultSubj = allSubjects.find(s => s === '英语') || allSubjects[0];
  currentSubject = defaultSubj;
  subjectSelect.value = defaultSubj;

  const classSelect = document.getElementById('classSelect');
  classSelect.innerHTML = '<option value="">全年级</option>';
  parsedData.classes.forEach(c => {
    const opt = document.createElement('option');
    opt.value = c;
    opt.textContent = c + '班';
    classSelect.appendChild(opt);
  });
  currentClass = '';
  currentStep = 10;
  currentPassLine = 60;
  currentExcellent = 100;
  document.getElementById('stepSelect').value = '10';
  document.getElementById('customStep').value = '';
  document.getElementById('customStep').style.display = 'none';
  document.getElementById('passLineInput').value = '60';
  document.getElementById('excellentInput').value = '100';

  renderAllCharts();
}

function renderAllCharts() {
  renderClassOverview();
  renderSubjectChart();
  renderClassRangeCompare();
  renderClassCompare();
  renderOverallRadar();
  renderClassRanking();
  renderHeatmap();
  renderClassDetail();
}

// ============ 分数段颜色工具 ============
function getRangeColors(rangeLabels, passLine) {
  return rangeLabels.map((_, i) => {
    if (i === 0) return '#e74c3c';
    const t = (i - 1) / Math.max(rangeLabels.length - 2, 1);
    const r = Math.round(243 + (39 - 243) * t);
    const g = Math.round(156 + (174 - 156) * t);
    const b = Math.round(18 + (96 - 18) * t);
    return `rgb(${r},${g},${b})`;
  });
}

// ============ 0. 班级人数概览 ============
function renderClassOverview() {
  const container = document.getElementById('classOverview');
  if (!container || !parsedData) return;

  const sc = parsedData.studentCounts;
  const classes = parsedData.classes;
  const subjects = parsedData.subjects;
  const totalCol = parsedData.totalCol;
  const overallKeys = Object.keys(parsedData.rawScores.overall);
  const totalColKey = totalCol || overallKeys.find(k => !subjects.includes(k));
  const allSubs = totalColKey && !subjects.includes(totalColKey) ? [...subjects, totalColKey] : [...subjects];

  let html = '<table class="overview-table"><thead><tr>';
  html += '<th>班级</th><th>总人数</th>';
  allSubs.forEach(sub => {
    html += `<th>${sub}</th>`;
  });
  html += '</tr></thead><tbody>';

  classes.forEach(cls => {
    const info = sc.byClass[cls];
    html += `<tr><td class="cls-name">${cls}班</td><td>${info.total}</td>`;
    allSubs.forEach(sub => {
      const valid = info.valid[sub] || 0;
      const missing = info.total - valid;
      html += `<td>${valid}<span class="missing">${missing > 0 ? '(-' + missing + ')' : ''}</span></td>`;
    });
    html += '</tr>';
  });

  let totalAll = 0;
  const totalValid = {};
  allSubs.forEach(sub => { totalValid[sub] = 0; });
  classes.forEach(cls => {
    totalAll += sc.byClass[cls].total;
    allSubs.forEach(sub => {
      totalValid[sub] += (sc.byClass[cls].valid[sub] || 0);
    });
  });
  html += `<tr class="total-row"><td>合计</td><td>${totalAll}</td>`;
  allSubs.forEach(sub => {
    const missing = totalAll - totalValid[sub];
    html += `<td>${totalValid[sub]}<span class="missing">${missing > 0 ? '(-' + missing + ')' : ''}</span></td>`;
  });
  html += '</tr>';

  // 优秀线统计行
  html += `<tr style="background:#e8f5e9;"><td style="font-weight:700;">≥${currentExcellent}分</td><td>-</td>`;
  allSubs.forEach(sub => {
    const scores = parsedData.rawScores.overall[sub] || [];
    const valid = scores.filter(s => !isNaN(s) && s !== 0);
    const above = valid.filter(s => s >= currentExcellent).length;
    const pct = valid.length > 0 ? (above / valid.length * 100).toFixed(1) : '0.0';
    html += `<td style="font-weight:600;color:#27ae60;">${above}人(${pct}%)</td>`;
  });
  html += '</tr>';

  // 各班级优秀人数行
  classes.forEach(cls => {
    html += `<tr><td class="cls-name">${cls}班≥${currentExcellent}</td><td>-</td>`;
    allSubs.forEach(sub => {
      const scores = parsedData.rawScores.byClass[cls][sub] || [];
      const valid = scores.filter(s => !isNaN(s) && s !== 0);
      const above = valid.filter(s => s >= currentExcellent).length;
      const pct = valid.length > 0 ? (above / valid.length * 100).toFixed(1) : '0.0';
      html += `<td>${above}<span style="color:#27ae60;font-size:11px;">(${pct}%)</span></td>`;
    });
    html += '</tr>';
  });

  html += '</tbody></table>';
  html += `<div class="overview-note">注：有效人数 = 非零非空成绩人数，(-N) = 缺考/零分人数 | 绿色行 = ≥${currentExcellent}分人数及占比</div>`;

  container.innerHTML = html;
}

// ============ 1. 科目分数段柱状图 ============
function renderSubjectChart() {
  const chart = getOrCreateChart('subjectChart');
  const stats = getStats(currentSubject, currentClass);
  if (!stats) { chart.clear(); return; }

  const barColors = getRangeColors(stats.rangeLabels, currentPassLine);

  // 标记优秀线在哪个段
  const excellentMarks = [];
  stats.rangeLabels.forEach((label, i) => {
    if (i === 0) return; // 跳过不及格段
    const lo = parseInt(label.split('~')[0]);
    if (lo >= currentExcellent - stats.step && lo < currentExcellent) {
      excellentMarks.push(i);
    }
  });

  const option = {
    title: {
      text: `${currentSubject} - 分数段分布`,
      subtitle: (currentClass ? `${currentClass}班` : '全年级') +
        `  |  有效${stats.count}人  平均:${stats.avg}  中位:${stats.median}` +
        `  |  及格线:${currentPassLine}分(及格率${stats.passRate}%)` +
        `  |  ≥${currentExcellent}分:${stats.excellentCount}人(${stats.excellentRate}%)`,
      left: 'center',
      textStyle: { fontSize: 15, fontWeight: 'bold' },
      subtextStyle: { fontSize: 11, color: '#888' }
    },
    tooltip: {
      trigger: 'axis',
      formatter: params => {
        const p = params[0];
        const pct = (p.value / stats.count * 100).toFixed(1);
        const tag = p.dataIndex === 0 ? ' (不及格)' : '';
        return `${p.name}分${tag}<br/>人数: ${p.value}<br/>占比: ${pct}%`;
      }
    },
    grid: { left: '5%', right: '5%', bottom: '10%', top: '22%', containLabel: true },
    xAxis: { type: 'category', data: stats.rangeLabels, axisLabel: { fontSize: 10, rotate: stats.rangeLabels.length > 10 ? 35 : 0 } },
    yAxis: { type: 'value', name: '人数' },
    series: [{
      type: 'bar',
      data: stats.rangeCounts.map((v, i) => ({ value: v, itemStyle: { color: barColors[i] } })),
      barWidth: '55%',
      label: { show: true, position: 'top', formatter: '{c}人', fontSize: 11 }
    }]
  };

  chart.setOption(option, true);
}

// ============ 2. 各班级分数段对比 ============
function renderClassRangeCompare() {
  const chart = getOrCreateChart('classRangeCompareChart');

  const overallStats = getStats(currentSubject, '');
  if (!overallStats) { chart.clear(); return; }

  const rangeLabels = overallStats.rangeLabels;
  const classes = parsedData.classes;

  const classColors = ['#5470c6','#91cc75','#fac858','#ee6666','#73c0de','#3ba272','#fc8452','#9a60b4','#ea7ccc'];

  const series = classes.map((cls, ci) => {
    const stats = getStats(currentSubject, cls);
    const data = rangeLabels.map((_, ri) => {
      return stats && ri < stats.rangeCounts.length ? stats.rangeCounts[ri] : 0;
    });
    return {
      name: cls + '班',
      type: 'bar',
      data,
      itemStyle: { color: classColors[ci % classColors.length], borderRadius: [2, 2, 0, 0] }
    };
  });

  const stepLabel = currentStep >= currentPassLine ? `每${currentStep}分一档` : `不及格0~${currentPassLine} | 及格后每${currentStep}分`;

  const option = {
    title: {
      text: `${currentSubject} - 各班分数段对比`,
      subtitle: `${stepLabel} | 及格线:${currentPassLine} | ≥${currentExcellent}分标红`,
      left: 'center',
      textStyle: { fontSize: 14, fontWeight: 'bold' },
      subtextStyle: { fontSize: 11, color: '#888' }
    },
    tooltip: {
      trigger: 'axis',
      axisPointer: { type: 'shadow' },
      formatter: params => {
        const tag = params[0].dataIndex === 0 ? ' (不及格)' : '';
        let s = params[0].axisValue + '分' + tag + '<br/>';
        params.forEach(p => { s += `${p.seriesName}: ${p.value}人<br/>`; });
        return s;
      }
    },
    legend: {
      data: classes.map(c => c + '班'),
      bottom: 0, type: 'scroll', textStyle: { fontSize: 10 }
    },
    grid: { left: '4%', right: '3%', bottom: '14%', top: '16%', containLabel: true },
    xAxis: { type: 'category', data: rangeLabels, axisLabel: { fontSize: 10, rotate: rangeLabels.length > 10 ? 35 : 0 } },
    yAxis: { type: 'value', name: '人数' },
    series
  };

  chart.setOption(option, true);
}

// ============ 3. 各科平均分堆叠 ============
function renderClassCompare() {
  const chart = getOrCreateChart('classCompareChart');

  const classes = parsedData.classes;
  const subjects = parsedData.subjects;

  const colors = ['#5470c6','#91cc75','#fac858','#ee6666','#73c0de','#3ba272','#fc8452','#9a60b4','#ea7ccc'];

  const series = subjects.map((sub, idx) => ({
    name: sub,
    type: 'bar',
    stack: 'total',
    emphasis: { focus: 'series' },
    data: classes.map(cls => {
      const avg = parsedData.classAverages[cls][sub];
      return avg ? parseFloat(avg) : 0;
    }),
    itemStyle: { color: colors[idx % colors.length] }
  }));

  const option = {
    title: {
      text: '各班级科目平均分堆叠对比',
      left: 'center',
      textStyle: { fontSize: 15, fontWeight: 'bold' }
    },
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
    legend: {
      data: subjects,
      bottom: 0, type: 'scroll', textStyle: { fontSize: 10 }
    },
    grid: { left: '3%', right: '4%', bottom: '14%', top: '12%', containLabel: true },
    xAxis: { type: 'category', data: classes.map(c => c + '班'), axisLabel: { fontSize: 12 } },
    yAxis: { type: 'value', name: '分数' },
    series
  };

  chart.setOption(option, true);
}

// ============ 4. 雷达图 ============
function renderOverallRadar() {
  const chart = getOrCreateChart('radarChart');

  const subjects = parsedData.subjects;
  const classes = parsedData.classes;

  const maxScores = subjects.map(s => {
    const scores = parsedData.rawScores.overall[s];
    return scores && scores.length ? Math.max(...scores.filter(v => !isNaN(v) && v !== 0)) : 100;
  });
  const indicator = subjects.map((s, i) => ({ name: s, max: maxScores[i] }));

  const colors = ['#5470c6','#91cc75','#fac858','#ee6666','#73c0de','#3ba272','#fc8452','#9a60b4'];

  const seriesData = classes.map((cls, i) => ({
    value: subjects.map(s => parseFloat(parsedData.classAverages[cls][s]) || 0),
    name: cls + '班',
    lineStyle: { color: colors[i % colors.length] },
    areaStyle: { color: colors[i % colors.length], opacity: 0.12 },
    itemStyle: { color: colors[i % colors.length] }
  }));

  const option = {
    title: {
      text: '各班级成绩雷达图',
      left: 'center',
      textStyle: { fontSize: 15, fontWeight: 'bold' }
    },
    tooltip: {},
    legend: {
      data: classes.map(c => c + '班'),
      bottom: 0, type: 'scroll', textStyle: { fontSize: 10 }
    },
    radar: { indicator, shape: 'polygon', radius: '60%', axisName: { fontSize: 10 } },
    series: [{ type: 'radar', data: seriesData }]
  };

  chart.setOption(option, true);
}

// ============ 5. 各班级排名（含优秀线） ============
function renderClassRanking() {
  const chart = getOrCreateChart('rankingChart');

  const classes = parsedData.classes;
  const displaySubject = currentSubject || (parsedData.totalCol || parsedData.subjects[0]);

  const rankingData = classes.map(cls => {
    const stat = getStats(displaySubject, cls);
    return {
      name: cls + '班',
      avg: stat ? parseFloat(stat.avg) : 0,
      passRate: stat ? parseFloat(stat.passRate) : 0,
      excellentRate: stat ? parseFloat(stat.excellentRate) : 0,
      excellentCount: stat ? stat.excellentCount : 0,
      count: stat ? stat.count : 0
    };
  }).sort((a, b) => b.avg - a.avg);

  const option = {
    title: {
      text: `各班级${displaySubject}排名`,
      subtitle: `及格线:${currentPassLine}分 | 优秀线:${currentExcellent}分`,
      left: 'center',
      textStyle: { fontSize: 15, fontWeight: 'bold' },
      subtextStyle: { fontSize: 11, color: '#888' }
    },
    tooltip: {
      trigger: 'axis',
      formatter: params => {
        const idx = params[0].dataIndex;
        const d = rankingData[idx];
        return `${d.name}<br/>平均: ${d.avg}<br/>` +
          `及格率(≥${currentPassLine}): ${d.passRate}%<br/>` +
          `≥${currentExcellent}分: ${d.excellentCount}人(${d.excellentRate}%)<br/>` +
          `有效人数: ${d.count}`;
      }
    },
    legend: {
      data: ['平均分', '及格率', `≥${currentExcellent}分占比`],
      bottom: 0, textStyle: { fontSize: 10 }
    },
    grid: { left: '5%', right: '8%', bottom: '12%', top: '18%', containLabel: true },
    xAxis: { type: 'category', data: rankingData.map(d => d.name), axisLabel: { fontSize: 12 } },
    yAxis: [
      { type: 'value', name: '平均分', position: 'left' },
      { type: 'value', name: '比率%', position: 'right', max: 100 }
    ],
    series: [
      {
        name: '平均分', type: 'bar',
        data: rankingData.map(d => d.avg),
        itemStyle: { color: '#5470c6', borderRadius: [4, 4, 0, 0] },
        label: { show: true, position: 'top', formatter: '{c}', fontSize: 10 }
      },
      {
        name: '及格率', type: 'line', yAxisIndex: 1,
        data: rankingData.map(d => d.passRate),
        itemStyle: { color: '#91cc75' }, lineStyle: { width: 3 }, symbolSize: 8,
        label: { show: true, formatter: '{c}%', fontSize: 10 }
      },
      {
        name: `≥${currentExcellent}分占比`, type: 'line', yAxisIndex: 1,
        data: rankingData.map(d => d.excellentRate),
        itemStyle: { color: '#e74c3c' }, lineStyle: { width: 3 }, symbolSize: 8,
        label: { show: true, formatter: '{c}%', fontSize: 10 }
      }
    ]
  };

  chart.setOption(option, true);
}

// ============ 6. 及格率+优秀率热力图 ============
function renderHeatmap() {
  const chart = getOrCreateChart('heatmapChart');

  const classes = parsedData.classes;
  const subjects = parsedData.subjects;

  // 及格率热力图 + 优秀率标注
  const data = [];
  classes.forEach((cls, ci) => {
    subjects.forEach((sub, si) => {
      const stats = getStats(sub, cls);
      data.push([ci, si, parseFloat(stats ? stats.passRate : 0)]);
    });
  });

  const option = {
    title: {
      text: `各班各科及格率热力图（≥${currentPassLine}分）`,
      subtitle: `优秀线≥${currentExcellent}分`,
      left: 'center',
      textStyle: { fontSize: 14, fontWeight: 'bold' },
      subtextStyle: { fontSize: 11, color: '#888' }
    },
    tooltip: {
      formatter: p => {
        const cls = classes[p.data[0]];
        const sub = subjects[p.data[1]];
        const stats = getStats(sub, cls);
        return `${cls}班 - ${sub}<br/>及格率(≥${currentPassLine}): ${stats ? stats.passRate : 0}%<br/>` +
          `≥${currentExcellent}分: ${stats ? stats.excellentCount : 0}人(${stats ? stats.excellentRate : 0}%)`;
      }
    },
    grid: { left: '14%', right: '12%', bottom: '10%', top: '16%' },
    xAxis: {
      type: 'category', data: classes.map(c => c + '班'),
      splitArea: { show: true }, axisLabel: { fontSize: 11 }
    },
    yAxis: {
      type: 'category', data: subjects,
      splitArea: { show: true }, axisLabel: { fontSize: 10 }
    },
    visualMap: {
      min: 0, max: 100, calculable: true, orient: 'vertical', right: '2%', top: 'center',
      inRange: { color: ['#e74c3c','#f39c12','#f1c40f','#2ecc71','#27ae60'] },
      text: ['100%', '0%'], textStyle: { fontSize: 11 }
    },
    series: [{
      type: 'heatmap', data: data,
      label: { show: true, formatter: p => p.data[2] + '%', fontSize: 10 },
      emphasis: { itemStyle: { shadowBlur: 10, shadowColor: 'rgba(0,0,0,0.5)' } }
    }]
  };

  chart.setOption(option, true);
}

// ============ 7. 各班级分数段明细 ============
function renderClassDetail() {
  const chart = getOrCreateChart('classDetailChart');

  const classes = parsedData.classes;
  const displaySubject = currentSubject;
  const overallStats = getStats(displaySubject, '');
  if (!overallStats) { chart.clear(); return; }

  const rangeLabels = overallStats.rangeLabels;
  const rangeColors = getRangeColors(rangeLabels, currentPassLine);

  const series = rangeLabels.map((range, ri) => ({
    name: ri === 0 ? range + ' (不及格)' : range + '分',
    type: 'bar',
    stack: 'total',
    data: classes.map(cls => {
      const stats = getStats(displaySubject, cls);
      return stats && ri < stats.rangeCounts.length ? stats.rangeCounts[ri] : 0;
    }),
    itemStyle: { color: rangeColors[ri] },
    emphasis: { focus: 'series' },
    label: {
      show: true, position: 'inside',
      formatter: p => p.value > 0 ? p.value : '',
      fontSize: 10, color: '#fff'
    }
  }));

  const stepLabel = currentStep >= currentPassLine ? `每${currentStep}分一档` : `不及格0~${currentPassLine} | 及格后每${currentStep}分`;

  const option = {
    title: {
      text: `各班级 ${displaySubject} 分数段人数分布（${stepLabel}）`,
      subtitle: `及格线:${currentPassLine} | ≥${currentExcellent}分标红 | 红色=不及格段`,
      left: 'center',
      textStyle: { fontSize: 15, fontWeight: 'bold' },
      subtextStyle: { fontSize: 11, color: '#888' }
    },
    tooltip: {
      trigger: 'axis', axisPointer: { type: 'shadow' },
      formatter: params => {
        let total = 0;
        let s = params[0].axisValue + '<br/>';
        params.forEach(p => {
          if (p.value > 0) { s += `${p.seriesName}: ${p.value}人<br/>`; total += p.value; }
        });
        s += `合计: ${total}人`;
        return s;
      }
    },
    legend: {
      data: rangeLabels.map((r, i) => i === 0 ? r + ' (不及格)' : r + '分'),
      bottom: 0, type: 'scroll', textStyle: { fontSize: 10 }
    },
    grid: { left: '8%', right: '3%', bottom: '14%', top: '18%', containLabel: true },
    xAxis: { type: 'value', name: '人数' },
    yAxis: {
      type: 'category', data: classes.map(c => c + '班'),
      axisLabel: { fontSize: 12 }
    },
    series
  };

  chart.setOption(option, true);
}

// ============ 事件绑定 ============
document.getElementById('openBtn').addEventListener('click', openFile);

document.getElementById('subjectSelect').addEventListener('change', e => {
  currentSubject = e.target.value;
  if (currentSubject) {
    renderSubjectChart();
    renderClassRangeCompare();
    renderHeatmap();
    renderClassDetail();
    renderClassRanking();
  }
});

document.getElementById('classSelect').addEventListener('change', e => {
  currentClass = e.target.value;
  if (currentSubject) renderSubjectChart();
});

// 步长选择
document.getElementById('stepSelect').addEventListener('change', e => {
  const val = e.target.value;
  const customInput = document.getElementById('customStep');
  if (val === 'custom') {
    customInput.style.display = 'inline-block';
    customInput.focus();
    return;
  }
  customInput.style.display = 'none';
  currentStep = parseInt(val);
  renderAllCharts();
});

document.getElementById('customStep').addEventListener('change', e => {
  const val = parseInt(e.target.value);
  if (val > 0 && val <= 200) {
    currentStep = val;
    renderAllCharts();
  }
});

document.getElementById('customStep').addEventListener('keydown', e => {
  if (e.key === 'Enter') {
    const val = parseInt(e.target.value);
    if (val > 0 && val <= 200) {
      currentStep = val;
      renderAllCharts();
    }
  }
});

// 及格线
document.getElementById('passLineInput').addEventListener('change', e => {
  const val = parseInt(e.target.value);
  if (val > 0 && val <= 750) {
    currentPassLine = val;
    renderAllCharts();
  }
});
document.getElementById('passLineInput').addEventListener('keydown', e => {
  if (e.key === 'Enter') {
    const val = parseInt(e.target.value);
    if (val > 0 && val <= 750) {
      currentPassLine = val;
      renderAllCharts();
    }
  }
});

// 优秀线
document.getElementById('excellentInput').addEventListener('change', e => {
  const val = parseInt(e.target.value);
  if (val > 0 && val <= 750) {
    currentExcellent = val;
    renderAllCharts();
  }
});
document.getElementById('excellentInput').addEventListener('keydown', e => {
  if (e.key === 'Enter') {
    const val = parseInt(e.target.value);
    if (val > 0 && val <= 750) {
      currentExcellent = val;
      renderAllCharts();
    }
  }
});