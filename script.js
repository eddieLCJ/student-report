let allData = [];

// 1. 监听文件上传
document.getElementById('excel-file').addEventListener('change', function(e) {
    const file = e.target.files[0];
    const reader = new FileReader();

    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, {type: 'array'});
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        
        allData = XLSX.utils.sheet_to_json(worksheet);
        populateStudentSelect(allData);
        document.getElementById('controls').style.display = 'block';
    };
    reader.readAsArrayBuffer(file);
});

// 2. 生成学生下拉列表
function populateStudentSelect(data) {
    const select = document.getElementById('student-select');
    select.innerHTML = '<option value="">--Please select a student--</option>';
    const names = [...new Set(data.map(item => item.Name))];
    names.forEach(name => {
        const option = document.createElement('option');
        option.value = name;
        option.textContent = name;
        select.appendChild(option);
    });
}

// 3. 监听选择变化
document.getElementById('student-select').addEventListener('change', function(e) {
    const selectedName = e.target.value;
    if (!selectedName) {
        document.getElementById('student-info').style.display = 'none';
        document.getElementById('analysis-content').style.display = 'none';
        return;
    }

    const studentRecords = allData.filter(item => item.Name === selectedName);
    const studentID = studentRecords[0].StudentID || "N/A";

    const preData = studentRecords.find(item => item.Stage && item.Stage.toLowerCase() === 'pre');
    const postData = studentRecords.find(item => item.Stage && item.Stage.toLowerCase() === 'post');

    const calcScores = (record) => {
        if (!record) return [0,0,0,0,0];
        return [
            ((record.A1||0) + (record.A2||0) + (record.A3||0)) / 3,
            ((record.B1||0) + (record.B2||0) + (record.B3||0)) / 3,
            ((record.C1||0) + (record.C2||0) + (record.C3||0)) / 3,
            ((record.D1||0) + (record.D2||0) + (record.D3||0)) / 3,
            ((record.E1||0) + (record.E2||0) + (record.E3||0)) / 3
        ];
    };

    const scoresPre = calcScores(preData);
    const scoresPost = calcScores(postData);

    document.getElementById('display-name').textContent = selectedName;
    document.getElementById('display-id').textContent = studentID;
    
    // 显示容器
    document.getElementById('student-info').style.display = 'flex'; 
    document.getElementById('analysis-content').style.display = 'flex'; 

    drawDoubleRadar(selectedName, scoresPre, scoresPost);
    generateReport(selectedName, scoresPre, scoresPost);
    document.getElementById('download-btn').disabled = false;
});

// 4. ECharts 绘图
function drawDoubleRadar(name, preScores, postScores) {
    const chartDom = document.getElementById('radar-chart');
    if (echarts.getInstanceByDom(chartDom)) {
        echarts.getInstanceByDom(chartDom).dispose();
    }
    const myChart = echarts.init(chartDom);
    
    const option = {
        animation: false,
        title: { text: `Profile of ${name}`, left: 'center', top: 5 },
        tooltip: { trigger: 'item' }, 
        legend: { data: ['Pre', 'Post'], bottom: 0 },
        radar: {
            indicator: [
                { name: 'Aspect A', max: 5 },
                { name: 'Aspect B', max: 5 },
                { name: 'Aspect C', max: 5 },
                { name: 'Aspect D', max: 5 },
                { name: 'Aspect E', max: 5 }
            ],
            radius: '60%',
            splitNumber: 5,
            axisLabel: { show: true, fontSize: 10 }
        },
        series: [{
            type: 'radar',
            data: [
                { value: preScores, name: 'Pre', itemStyle: { color: '#409EFF' }, areaStyle: { opacity: 0.1 } },
                { value: postScores, name: 'Post', itemStyle: { color: '#F56C6C' }, areaStyle: { opacity: 0.2 } }
            ]
        }]
    };
    myChart.setOption(option);
}

// 5. PDF 下载功能 (捕获带 Logo 的整个 Wrapper)
// 5. PDF 下載功能 (修改版：包含 Header LOGO)
document.getElementById('download-btn').addEventListener('click', function () {
    // 🚨 關鍵修改：這裡改成 .main-wrapper 以包含頂部的 Header
    const element = document.querySelector('.main-wrapper'); 
    
    const studentName = document.getElementById('display-name').textContent || "Report";
    const btn = this;
    
    btn.textContent = "⏳ Generating...";
    btn.disabled = true;

    // 添加 PDF 模式樣式
    document.body.classList.add('pdf-mode');

    // 重新調整圖表大小
    const chartInstance = echarts.getInstanceByDom(document.getElementById('radar-chart'));
    if (chartInstance) chartInstance.resize();

    const opt = {
        margin: [10, 10, 10, 10], // 頁邊距
        filename: `${studentName}_Insight_Report.pdf`,
        image: { type: 'jpeg', quality: 0.98 },
        html2canvas: { 
            scale: 2, 
            useCORS: true,
            windowWidth: 1100, // 鎖定寬度
            x: 0,
            scrollY: 0
        },
        jsPDF: { unit: 'mm', format: 'a4', orientation: 'landscape' }
    };

    setTimeout(() => {
        html2pdf().set(opt).from(element).save().then(() => {
            // 恢復原狀
            document.body.classList.remove('pdf-mode');
            if (chartInstance) chartInstance.resize();
            btn.textContent = "Export PDF Report";
            btn.disabled = false;
        });
    }, 500);
});

// 6. 报告生成
// ============================================================
// 🤖 核心升級：Apple 風格智能報告
// ============================================================
function generateReport(name, preScores, postScores) {
    const container = document.getElementById('score-report');
    const studentID = document.getElementById('display-id').textContent;
    const aspects = ["Aspect A", "Aspect B", "Aspect C", "Aspect D", "Aspect E"];
    
    // --- 1. 數據深度分析 ---
    let totalPre = 0, totalPost = 0;
    let maxGrowth = -10, maxGrowthAspect = "";
    let minScore = 10, weakAspect = "";
    let strongAspect = "";
    let maxScore = -1;

    for (let i = 0; i < 5; i++) {
        const diff = postScores[i] - preScores[i];
        totalPre += preScores[i];
        totalPost += postScores[i];

        if (diff > maxGrowth) { maxGrowth = diff; maxGrowthAspect = aspects[i]; }
        if (postScores[i] < minScore) { minScore = postScores[i]; weakAspect = aspects[i]; }
        if (postScores[i] > maxScore) { maxScore = postScores[i]; strongAspect = aspects[i]; }
    }
    const avgGrowth = ((totalPost - totalPre) / 5).toFixed(2);
    
    // --- 2. 文案庫 ---
    const getRandom = (arr) => arr[Math.floor(Math.random() * arr.length)];
    const openers = [
        `An evaluation of <b>${name}</b>'s performance data reveals the following insights regarding their learning progress.`,
        `The comparative analysis for <b>${name}</b> highlights specific shifts in competency levels.`,
        `This report outlines the developmental trajectory of <b>${name}</b> based on the latest assessment metrics.`
    ];
    const growthVerbs = ["increased", "improved", "advanced"];

    // --- 3. 構建段落 (注意這裡的 class="stat-highlight") ---
    
    // A. 總體概況
    let overviewHTML = "";
    if (avgGrowth > 0.5) {
        overviewHTML = `The overall performance indicates significant progress. The student achieved an average score increase of <span class="stat-highlight">+${avgGrowth}</span> across all dimensions.`;
    } else if (avgGrowth > 0) {
        overviewHTML = `The overall performance indicates steady development. The student shows a positive upward trend with an average increase of <span class="stat-highlight">+${avgGrowth}</span>.`;
    } else {
        overviewHTML = `The overall performance indicates a <span class="stat-highlight">consolidation phase</span>. The student's competency levels have remained stable compared to the initial assessment.`;
    }

    // B. 關鍵亮點
    let highlightHTML = "";
    if (maxGrowth > 0.8) {
        highlightHTML = `The most notable improvement was observed in <b>${maxGrowthAspect}</b>, where the score ${getRandom(growthVerbs)} by <span class="stat-highlight">+${maxGrowth.toFixed(1)}</span>. This suggests that the recent learning interventions in this area were highly effective.`;
    } else {
        highlightHTML = `Performance across most dimensions remained consistent. However, <b>${strongAspect}</b> remains a key strength with a high score of <span class="stat-highlight">${maxScore.toFixed(1)}</span>.`;
    }

    // --- 4. 輸出 ---
    // 注意：這裡移除了 recommendations 模塊，只保留摘要和亮點
    const finalHTML = `
        <div class="report-main-title">Performance Evaluation</div>
        <div class="report-meta-info">
            Student: ${name} &nbsp;|&nbsp; ID: ${studentID} &nbsp;|&nbsp; Date: ${new Date().toLocaleDateString()}
        </div>
        
        <div class="report-container">
            <div class="report-section-title">Performance Summary</div>
            <div class="report-text">
                ${getRandom(openers)} ${overviewHTML}
            </div>

            <div class="report-section-title">Key Insights</div>
            <div class="report-text">
                ${highlightHTML}
                In comparison, <b>${weakAspect}</b> was identified as the area with the most room for growth (Score: ${minScore.toFixed(1)}).
            </div>
        </div>
    `;

    container.innerHTML = finalHTML;
}