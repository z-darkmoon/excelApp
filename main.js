const { app, BrowserWindow, ipcMain, dialog } = require('electron');
const path = require('path');
const XLSX = require('xlsx');

let mainWindow;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1400,
    height: 900,
    webPreferences: {
      nodeIntegration: true,
      contextIsolation: false
    },
    title: '学生成绩分析工具',
    icon: path.join(__dirname, 'renderer', 'icon.png')
  });

  mainWindow.loadFile(path.join(__dirname, 'renderer', 'index.html'));
  mainWindow.setMenuBarVisibility(false);
}

app.whenReady().then(createWindow);

app.on('window-all-closed', () => {
  app.quit();
});

// 打开文件选择对话框
ipcMain.handle('open-file', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: '选择成绩Excel文件',
    filters: [
      { name: 'Excel文件', extensions: ['xlsx', 'xls'] },
      { name: '所有文件', extensions: ['*'] }
    ],
    properties: ['openFile']
  });
  if (result.canceled || result.filePaths.length === 0) {
    return null;
  }
  return result.filePaths[0];
});

// 解析Excel文件
ipcMain.handle('parse-excel', async (event, filePath) => {
  try {
    const workbook = XLSX.readFile(filePath);
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(sheet, { defval: '' });

    if (data.length === 0) {
      return { error: '文件中没有数据' };
    }

    // 识别列结构
    const headers = Object.keys(data[0]);
    
    // 自动识别：班级列、姓名列、各科成绩列、总分列
    const classCol = headers.find(h => /班级|class|班/i.test(h));
    const nameCol = headers.find(h => /姓名|名字|name/i.test(h));
    const totalCol = headers.find(h => /总分|总成绩|total/i.test(h));
    
    // 识别科目列（数值列，排除准考证号、学号、身份证号等）
    const excludePatterns = /准考证|学号|身份证|序号|考号|编号|id|ID|班级|姓名|名字|class|name|total|总分|总成绩|排名|rank|年级|试场|座位|考号|考场/;
    const subjectCols = headers.filter(h => !excludePatterns.test(h));
    
    // 获取所有班级
    const classesSet = new Set();
    data.forEach(row => {
      if (classCol && row[classCol]) {
        classesSet.add(String(row[classCol]));
      }
    });
    const classes = Array.from(classesSet).sort((a, b) => {
      const na = parseInt(a), nb = parseInt(b);
      if (!isNaN(na) && !isNaN(nb)) return na - nb;
      return a.localeCompare(b);
    });

    // ===== 收集原始分数数据（前端动态计算分数段用） =====
    const rawScores = { overall: {}, byClass: {} };
    
    // 全年级各科原始分数
    subjectCols.forEach(sub => {
      rawScores.overall[sub] = data
        .map(r => Number(r[sub]))
        .filter(s => !isNaN(s) && s !== 0);
    });
    if (totalCol) {
      rawScores.overall[totalCol] = data
        .map(r => Number(r[totalCol]))
        .filter(s => !isNaN(s) && s !== 0);
    }

    // 各班级各科原始分数
    classes.forEach(cls => {
      rawScores.byClass[cls] = {};
      const classRows = data.filter(r => String(r[classCol]) === cls);
      subjectCols.forEach(sub => {
        rawScores.byClass[cls][sub] = classRows
          .map(r => Number(r[sub]))
          .filter(s => !isNaN(s) && s !== 0);
      });
      if (totalCol) {
        rawScores.byClass[cls][totalCol] = classRows
          .map(r => Number(r[totalCol]))
          .filter(s => !isNaN(s) && s !== 0);
      }
    });

    // ===== 统计函数 =====
    function getScoreRanges(subject, classFilter, step) {
      step = step || 10;
      const rows = classFilter ? data.filter(r => String(r[classCol]) === classFilter) : data;
      const scores = rows.map(r => Number(r[subject])).filter(s => !isNaN(s) && s !== 0);
      
      if (scores.length === 0) return null;
      
      const max = Math.max(...scores);
      const min = Math.min(...scores);
      const avg = (scores.reduce((a, b) => a + b, 0) / scores.length).toFixed(1);
      const sorted = [...scores].sort((a, b) => a - b);
      const median = sorted[Math.floor(sorted.length / 2)];

      // 动态分数段，基于 step
      const rangeEnd = Math.ceil(max / step) * step;
      const ranges = [];
      for (let lo = 0; lo < rangeEnd; lo += step) {
        const hi = lo + step;
        ranges.push(`${lo}-${hi}`);
      }

      const counts = ranges.map((range, i) => {
        const [lo, hi] = range.split('-').map(Number);
        if (i === ranges.length - 1) {
          return scores.filter(s => s >= lo && s <= hi).length;
        }
        return scores.filter(s => s >= lo && s < hi).length;
      });

      // 及格率（60%满分）
      const passLine = max * 0.6;
      const passRate = scores.filter(s => s >= passLine).length / scores.length * 100;

      // 优秀率（85%满分）
      const excellentLine = max * 0.85;
      const excellentRate = scores.filter(s => s >= excellentLine).length / scores.length * 100;

      return {
        subject,
        count: scores.length,
        max, min, avg, median,
        passRate: passRate.toFixed(1),
        excellentRate: excellentRate.toFixed(1),
        rangeLabels: ranges,
        rangeCounts: counts,
        step
      };
    }

    // ===== 各班级人数统计 =====
    const studentCounts = { total: data.length, byClass: {} };
    classes.forEach(cls => {
      const classRows = data.filter(r => String(r[classCol]) === cls);
      const validBySub = {};
      const allSubs = [...subjectCols];
      if (totalCol) allSubs.push(totalCol);
      allSubs.forEach(sub => {
        validBySub[sub] = classRows.filter(r => {
          const v = Number(r[sub]);
          return !isNaN(v) && v !== 0;
        }).length;
      });
      studentCounts.byClass[cls] = { total: classRows.length, valid: validBySub };
    });

    // 构建完整数据（默认 step=10）
    const step = 10;
    const result = {
      sheetName,
      headers,
      totalRows: data.length,
      classCol,
      nameCol,
      totalCol,
      subjects: subjectCols,
      classes,
      rawScores,
      studentCounts,
      // 全年级各科统计
      overallStats: subjectCols.map(s => getScoreRanges(s, null, step)),
      // 各班级各科统计
      classStats: {},
      // 各班级各科平均分
      classAverages: {},
      // 各班级总分统计
      classTotalStats: {}
    };

    classes.forEach(cls => {
      result.classStats[cls] = subjectCols.map(s => getScoreRanges(s, cls, step));
      result.classTotalStats[cls] = getScoreRanges(totalCol, cls, step);
      result.classAverages[cls] = {};
      subjectCols.forEach((s, i) => {
        const stat = result.classStats[cls][i];
        result.classAverages[cls][s] = stat ? stat.avg : null;
      });
      // 总分平均分也加入
      if (totalCol) {
        const totalStat = result.classTotalStats[cls];
        result.classAverages[cls][totalCol] = totalStat ? totalStat.avg : null;
      }
    });

    return result;
  } catch (err) {
    return { error: err.message };
  }
});