import fs from 'fs';
import path from 'path';
import * as ExcelJS from 'exceljs';
import dotenv from 'dotenv';
import axios from 'axios';

// 加载环境变量
dotenv.config();

interface TranslationIssue {
  rowNumber: number;
  wordIndex: number;
  word: string;
  englishText: string;
  chineseText: string;
  targetWord: string;  // 英文中被**标记的词
}

interface CheckResult {
  fileName: string;
  issues: TranslationIssue[];
}

/**
 * 从英文文本中提取被**标记的词
 */
function extractTargetWord(englishText: string): string {
  const match = englishText.match(/\*\*(.*?)\*\*/);
  return match ? match[1] : '';
}

/**
 * 检查单个Excel文件的翻译问题
 */
async function checkExcelFile(filePath: string): Promise<CheckResult> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);
  
  const worksheet = workbook.getWorksheet(1); // 使用索引而不是名称
  if (!worksheet) {
    throw new Error(`工作表不存在于文件: ${filePath}`);
  }
  
  // 根据表头找到对应的列索引
  const headerRow = worksheet.getRow(1);
  let wordIndexCol = 1;
  let wordCol = 2;
  let englishTextCol = 5; // 英文内容
  let chineseTextCol = 6; // 中文内容
  
  const issues: TranslationIssue[] = [];
  
  // 遍历每一行
  worksheet.eachRow((row: ExcelJS.Row, rowNumber: number) => {
    // 跳过表头
    if (rowNumber === 1) return;
    
    // 根据列索引获取单元格值
    const wordIndex = row.getCell(wordIndexCol).value as number;
    const word = row.getCell(wordCol).value as string;
    const englishText = row.getCell(englishTextCol).value as string;
    const chineseText = row.getCell(chineseTextCol).value as string;
    
    // 检查中文翻译是否包含 "**词**"
    if (chineseText && typeof chineseText === 'string' && chineseText.includes('**词**')) {
      const targetWord = extractTargetWord(englishText);
      
      issues.push({
        rowNumber,
        wordIndex,
        word,
        englishText,
        chineseText,
        targetWord
      });
    }
  });
  
  return {
    fileName: path.basename(filePath),
    issues
  };
}

/**
 * 生成检查报告
 */
function generateReport(results: CheckResult[]): string {
  let report = '翻译问题检查报告\n';
  report += '================\n\n';
  
  for (const result of results) {
    report += `文件: ${result.fileName}\n`;
    report += `发现 ${result.issues.length} 个问题\n\n`;
    
    result.issues.forEach((issue, index) => {
      report += `问题 ${index + 1}:\n`;
      report += `行号: ${issue.rowNumber}\n`;
      report += `单词索引: ${issue.wordIndex}\n`;
      report += `目标单词: ${issue.word}\n`;
      report += `英文句子: ${issue.englishText}\n`;
      report += `当前中文: ${issue.chineseText}\n`;
      report += `需要翻译的词: ${issue.targetWord}\n`;
      report += '----------------------------------------\n';
    });
    
    report += '\n';
  }
  
  return report;
}

/**
 * 主函数
 */
async function main() {
  try {
    // 设置文件路径
    // 检查是否有目录参数（不以--开头的参数）
    const args = process.argv.slice(2);
    const directoryArg = args.find(arg => !arg.startsWith('--') && args.indexOf(arg) === 0);
    
    let excelDir: string;
    if (directoryArg) {
      excelDir = directoryArg;
      console.log(`使用命令行指定的目录: ${excelDir}`);
    } else {
      excelDir = process.env.EXCEL_DIR || path.join(process.env.HOME || process.env.USERPROFILE || '', 'Desktop/learning_matrial_generation/batch_1');
      console.log(`使用默认目录: ${excelDir}`);
    }
    
    const reportDir = path.join(path.dirname(excelDir), 'reports');
    
    console.log(`Excel文件目录: ${excelDir}`);
    console.log(`报告保存目录: ${reportDir}`);
    
    // 确保报告目录存在
    if (!fs.existsSync(reportDir)) {
      fs.mkdirSync(reportDir, { recursive: true });
    }
    
    // 获取所有Excel文件
    const files = fs.readdirSync(excelDir)
      .filter((file: string) => file.endsWith('.xlsx'))
      .map((file: string) => path.join(excelDir, file))
      .sort(); // 排序文件，确保顺序一致
    
    if (files.length === 0) {
      console.error('未找到Excel文件');
      process.exit(1);
    }
    
    console.log(`找到 ${files.length} 个Excel文件需要检查`);
    
    // 处理所有文件
    const results: CheckResult[] = [];
    
    for (let i = 0; i < files.length; i++) {
      const file = files[i];
      console.log(`[${i+1}/${files.length}] 正在检查文件: ${path.basename(file)}`);
      
      try {
        const result = await checkExcelFile(file);
        results.push(result);
        console.log(`文件 ${path.basename(file)} 检查完成，发现 ${result.issues.length} 个问题`);
      } catch (error: any) {
        console.error(`检查文件 ${path.basename(file)} 时出错:`, error.message);
      }
    }
    
    // 生成并保存报告
    const report = generateReport(results);
    const reportPath = path.join(reportDir, `translation_issues_batch_${Date.now()}.txt`);
    fs.writeFileSync(reportPath, report, 'utf8');
    
    // 统计总问题数量
    const totalIssues = results.reduce((sum, result) => sum + result.issues.length, 0);
    
    console.log(`所有文件检查完成！`);
    console.log(`共发现 ${totalIssues} 个问题`);
    console.log(`报告已保存到: ${reportPath}`);
    
  } catch (error: any) {
    console.error('错误:', error.message);
    process.exit(1);
  }
}

// 执行主函数
if (require.main === module) {
  main();
}

export {
  checkExcelFile,
  generateReport,
  extractTargetWord
}; 