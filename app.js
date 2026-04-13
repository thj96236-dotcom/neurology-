const { spawn } = require('child_process');

// 启动 Python
const py = spawn('python', ['main.py']);

let dataBuffer = [];

// 收集 stdout
py.stdout.on('data', (data) => {
    dataBuffer.push(data);
});

// Python 正常结束
py.stdout.on('end', () => {
    const resultStr = Buffer.concat(dataBuffer).toString('utf8');

    try {
        const result = JSON.parse(resultStr);

        // ===== 1️⃣ 科室指标 =====
        console.log("\n=== 科室随访指标 ===");

        if (result.stats) {
            for (let key in result.stats) {
                console.log(`${key}: ${result.stats[key]}`);
            }
        }

        // ===== 2️⃣ 今日任务 =====
        console.log("\n=== 今日随访任务 ===");

        if (result.data && result.data.length > 0) {
            result.data.forEach(item => {
                console.log(
                    `${item.name} | ${item.priority} | ${item.risk_level} | ${item.advice}`
                );
            });
        } else {
            console.log("暂无需要随访的患者");
        }

        // ===== 3️⃣ 医生随访情况 =====
        console.log("\n=== 医生随访情况 ===");

        if (result.doctor_summary && result.doctor_summary.length > 0) {
            result.doctor_summary.forEach(doc => {
                console.log(
                    `${doc.医生} | 随访率: ${doc.随访率} | 超期: ${doc.超期} | 高危未管理: ${doc.高危未管理} | 评分: ${doc.评分}`
                );
            });
        } else {
            console.log("暂无医生绩效数据");
        }

        // ===== 4️⃣ 文件输出 =====
        console.log("\n=== 输出文件 ===");
        console.log("随访任务文件:", result.file);
        console.log("医生绩效文件: 医生随访绩效总表.xlsx");

    } catch (e) {
        console.log("\n⚠ Python输出异常：");
        console.log(resultStr);
    }
});

// Python报错
py.stderr.on('data', (data) => {
    console.error("\n❌ Python错误：");
    console.error(data.toString());
});

// 进程结束
py.on('close', (code) => {
    if (code !== 0) {
        console.log(`\n⚠ Python进程异常退出，代码: ${code}`);
    }
});