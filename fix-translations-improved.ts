import fs from 'fs';
import path from 'path';
import * as ExcelJS from 'exceljs';
import dotenv from 'dotenv';
import axios from 'axios';
import { checkExcelFile, generateReport, extractTargetWord } from './check-translations';

// 加载环境变量
dotenv.config();

// 配置参数
const MAX_RETRIES = 5;        // 最大重试次数
const MAX_CONCURRENT = 100;   // 最大并发请求数
const RETRY_DELAY = 1000;     // 重试延迟(毫秒)

// 解析命令行参数
const args = process.argv.slice(2);
let maxIssues: number | undefined = undefined;
let overwriteSource: boolean = false;

// 查找 --max-issues 参数
const maxIssuesIndex = args.findIndex(arg => arg === '--max-issues');
if (maxIssuesIndex !== -1 && maxIssuesIndex + 1 < args.length) {
  const value = parseInt(args[maxIssuesIndex + 1]);
  if (!isNaN(value) && value > 0) {
    maxIssues = value;
    console.log(`将处理最多 ${maxIssues} 个问题`);
  }
}

// 查找 --overwrite-source 参数
if (args.includes('--overwrite-source')) {
  overwriteSource = true;
  console.log('将直接修改源文件');
}

interface TranslationFix {
  rowNumber: number;
  wordIndex: number;
  word: string;
  englishText: string;
  originalChineseText: string;
  targetWord: string;
  newChineseText: string;
}

interface FixResult {
  fileName: string;
  fixes: TranslationFix[];
}

interface TranslationTask {
  issue: any;
  retries: number;
}

/**
 * 延迟函数
 */
const delay = (ms: number) => new Promise(resolve => setTimeout(resolve, ms));

/**
 * 使用DeepSeek API翻译整个句子，并确保目标词被正确标记
 */
async function translateSentence(englishText: string, targetWord: string, retryCount = 0): Promise<string> {
  try {
    const apiKey = process.env.DEEPSEEK_API_KEY;
    if (!apiKey) {
      throw new Error('未设置DEEPSEEK_API_KEY环境变量');
    }

    // 提取英文句子中被标记的完整部分
    const markedPattern = new RegExp(`\\*\\*(${targetWord})\\*\\*`);
    const markedMatch = englishText.match(markedPattern);
    const markedText = markedMatch ? markedMatch[0] : `**${targetWord}**`;

    const response = await axios.post(
      'https://api.deepseek.com/v1/chat/completions',
      {
        model: 'deepseek-chat',
        messages: [
          {
            role: 'system',
            content: '你是一个专业的英汉翻译专家，精通语言学和语法结构。你的任务是将英文句子翻译成自然、准确的中文，同时精确标记特定词语的对应翻译。'
          },
          {
            role: 'user',
            content: `请将以下英文句子翻译成中文，并严格遵循以下要求：

1. 英文句子中有一个或多个用**星号**标记的单词或短语："${markedText}"
2. 你必须在中文翻译中也用**星号**标记所有对应的中文词语
3. 标记必须精确对应原文中每个被标记单词的语法功能和语义，不要标记额外的内容
4. 如果一个句子中有多个标记词，必须确保每个标记词都有对应的中文标记
5. 标记规则：
   - 如果标记的是介词(of, to, with等)，在中文中标记对应的介词或功能词(的, 地, 得, 在, 对, 和等)
   - 如果标记的是连词(and, but等)，在中文中标记对应的连词(和, 但是, 而等)
   - 如果标记的是动词，在中文中只标记对应的动词部分，不包括宾语或其他成分
   - 如果标记的是名词，在中文中只标记对应的名词部分
6. 翻译应自然流畅，符合中文表达习惯
7. 不要添加原文中没有的内容
8. 只返回翻译结果，不要包含任何解释

英文句子：${englishText}
被标记的英文单词：${targetWord}

示例：
英文：The quality **of** life is important.
正确中文：生活**的**质量很重要。
错误中文：生活质量很重要。(未标记"的")

英文：I am **learning** to code.
正确中文：我正在**学习**编程。
错误中文：我正在**学习编程**。(标记了多余内容)

英文：The hotel **be**ing overpriced is why tourists leave.
正确中文：酒店**被**定价过高是游客离开的原因。
错误中文：酒店**价格过高**是游客离开的原因。(标记了多余内容)

英文：I will think **of** a new hobby.
正确中文：我会想**到**一个新爱好。
错误中文：我会想到一个新**爱好**。(标记错误的词)

英文：I **love** coding and also **love** learning.
正确中文：我**喜欢**编程也**喜欢**学习。
错误中文：我**喜欢**编程也喜欢学习。(只标记了一个词)

英文：She **is** studying **in** the library.
正确中文：她**正在**图书馆**里**学习。
错误中文：她**正在学习**在图书馆。(标记不准确且缺少标记)

请确保你的翻译中，所有被标记的英文单词在中文中都有明确的对应部分，并且用**星号**标记。`
          }
        ],
        temperature: 0.1,
        max_tokens: 200
      },
      {
        headers: {
          'Content-Type': 'application/json',
          'Authorization': `Bearer ${apiKey}`
        }
      }
    );

    // 提取翻译结果
    const translation = response.data.choices[0].message.content.trim();
    return translation;
  } catch (error: any) {
    // 如果还有重试次数，则重试
    if (retryCount < MAX_RETRIES) {
      console.log(`翻译失败，正在进行第 ${retryCount + 1} 次重试...`);
      await delay(RETRY_DELAY);
      return translateSentence(englishText, targetWord, retryCount + 1);
    }
    
    console.error('翻译API调用失败:', error.message);
    if (error.response) {
      console.error('API响应:', error.response.data);
    }
    throw new Error(`翻译失败: ${error.message}`);
  }
}

/**
 * 并行处理翻译任务
 */
async function processTranslationBatch(tasks: TranslationTask[], worksheet: ExcelJS.Worksheet, chineseTextCol: number): Promise<TranslationFix[]> {
  const fixes: TranslationFix[] = [];
  const batchSize = MAX_CONCURRENT;
  const totalTasks = tasks.length;
  
  console.log(`开始并行处理 ${totalTasks} 个翻译任务，并发数: ${batchSize}`);
  
  // 按批次处理任务
  for (let i = 0; i < totalTasks; i += batchSize) {
    const currentBatch = tasks.slice(i, i + batchSize);
    console.log(`处理批次 ${Math.floor(i / batchSize) + 1}/${Math.ceil(totalTasks / batchSize)}, 任务数: ${currentBatch.length}`);
    
    const batchPromises = currentBatch.map(async (task) => {
      const { issue } = task;
      
      try {
        // 翻译整个句子，并确保目标词被正确标记
        const newChineseText = await translateSentence(
          issue.englishText, 
          issue.targetWord
        );
        
        console.log(`行号 ${issue.rowNumber}:`);
        console.log(`原英文: "${issue.englishText}"`);
        console.log(`原中文: "${issue.chineseText}"`);
        console.log(`新中文: "${newChineseText}"`);
        console.log('----------------------------------------');
        
        // 更新Excel中的单元格
        const row = worksheet.getRow(issue.rowNumber);
        row.getCell(chineseTextCol).value = newChineseText;
        
        // 记录修复信息
        return {
          rowNumber: issue.rowNumber,
          wordIndex: issue.wordIndex,
          word: issue.word,
          englishText: issue.englishText,
          originalChineseText: issue.chineseText,
          targetWord: issue.targetWord,
          newChineseText
        } as TranslationFix;
      } catch (error: any) {
        console.error(`处理第 ${issue.rowNumber} 行时出错:`, error.message);
        return null;
      }
    });
    
    // 等待当前批次完成
    const batchResults = await Promise.all(batchPromises);
    
    // 过滤掉失败的任务，只保留成功的修复
    const validFixes = batchResults.filter(result => result !== null) as TranslationFix[];
    fixes.push(...validFixes);
    
    console.log(`批次 ${Math.floor(i / batchSize) + 1} 完成，成功: ${validFixes.length}/${currentBatch.length}`);
  }
  
  console.log(`所有翻译任务处理完成，成功: ${fixes.length}/${totalTasks}`);
  return fixes;
}

/**
 * 修复Excel文件中的翻译问题
 */
async function fixExcelFile(filePath: string): Promise<FixResult> {
  console.log(`开始处理文件: ${path.basename(filePath)}`);
  
  // 先检查文件中的问题
  const checkResult = await checkExcelFile(filePath);
  
  // 如果没有问题，直接返回
  if (checkResult.issues.length === 0) {
    console.log(`文件 ${path.basename(filePath)} 没有发现问题，跳过处理`);
    return {
      fileName: checkResult.fileName,
      fixes: []
    };
  }
  
  // 限制处理的问题数量
  let issuesToProcess = checkResult.issues;
  if (maxIssues !== undefined && maxIssues < issuesToProcess.length) {
    console.log(`限制处理前 ${issuesToProcess.length} 个问题中的 ${maxIssues} 个`);
    issuesToProcess = issuesToProcess.slice(0, maxIssues);
  }
  
  console.log(`文件 ${path.basename(filePath)} 发现 ${checkResult.issues.length} 个翻译问题，将处理 ${issuesToProcess.length} 个问题`);
  
  try {
    // 加载工作簿
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath);
    
    const worksheet = workbook.getWorksheet(1); // 使用索引而不是名称
    if (!worksheet) {
      throw new Error(`工作表不存在于文件: ${filePath}`);
    }
    
    // 根据表头找到对应的列索引
    const chineseTextCol = 6; // 中文内容
    
    // 创建翻译任务队列
    const tasks: TranslationTask[] = issuesToProcess.map(issue => ({
      issue,
      retries: 0
    }));
    
    // 并行处理翻译任务
    console.log(`开始处理文件 ${path.basename(filePath)} 中的翻译问题...`);
    const fixes = await processTranslationBatch(tasks, worksheet, chineseTextCol);
    
    // 确定保存路径
    let outputFilePath: string;
    if (overwriteSource) {
      // 直接覆盖源文件
      outputFilePath = filePath;
      console.log(`将直接修改源文件: ${outputFilePath}`);
    } else {
      // 创建新文件
      const dirName = path.dirname(filePath);
      const baseName = path.basename(filePath, '.xlsx');
      outputFilePath = path.join(dirName, `${baseName}_fixed.xlsx`);
      console.log(`正在保存修复后的文件: ${outputFilePath}`);
    }
    
    // 保存文件
    await workbook.xlsx.writeFile(outputFilePath);
    console.log(`已成功保存文件: ${outputFilePath}`);
    
    return {
      fileName: checkResult.fileName,
      fixes
    };
  } catch (error: any) {
    console.error(`处理文件 ${path.basename(filePath)} 时发生错误:`, error.message);
    // 即使出错，也返回已经修复的内容
    return {
      fileName: checkResult.fileName,
      fixes: []
    };
  }
}

/**
 * 生成修复报告
 */
function generateFixReport(results: FixResult[]): string {
  let report = '翻译修复报告\n';
  report += '================\n\n';
  
  for (const result of results) {
    report += `文件: ${result.fileName}\n`;
    report += `修复了 ${result.fixes.length} 个问题\n\n`;
    
    result.fixes.forEach((fix, index) => {
      report += `修复 ${index + 1}:\n`;
      report += `行号: ${fix.rowNumber}\n`;
      report += `单词索引: ${fix.wordIndex}\n`;
      report += `目标单词: ${fix.word}\n`;
      report += `英文句子: ${fix.englishText}\n`;
      report += `原中文: ${fix.originalChineseText}\n`;
      report += `需要标记的词: ${fix.targetWord}\n`;
      report += `新中文: ${fix.newChineseText}\n`;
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
    console.log('开始批量处理翻译问题...');
    
    // 设置文件路径
    // 检查是否有目录参数（不以--开头的参数）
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
      console.log(`创建报告目录: ${reportDir}`);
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
    
    console.log(`找到 ${files.length} 个Excel文件需要处理`);
    
    // 处理所有文件
    const results: FixResult[] = [];
    const startTime = Date.now();
    
    for (let i = 0; i < files.length; i++) {
      const file = files[i];
      const fileStartTime = Date.now();
      
      console.log(`\n========== 文件 [${i+1}/${files.length}] ==========`);
      console.log(`开始处理文件: ${path.basename(file)}`);
      
      try {
        const result = await fixExcelFile(file);
        results.push(result);
        
        const fileEndTime = Date.now();
        const fileProcessTime = ((fileEndTime - fileStartTime) / 1000).toFixed(2);
        
        console.log(`文件 ${path.basename(file)} 处理完成，修复了 ${result.fixes.length} 个问题`);
        console.log(`处理时间: ${fileProcessTime} 秒`);
      } catch (error: any) {
        console.error(`处理文件 ${path.basename(file)} 时出错:`, error.message);
      }
    }
    
    // 生成并保存报告
    console.log('\n生成修复报告...');
    const report = generateFixReport(results);
    const timestamp = new Date().toISOString().replace(/[:.]/g, '-');
    const reportPath = path.join(reportDir, `translation_fixes_batch_${timestamp}.txt`);
    fs.writeFileSync(reportPath, report, 'utf8');
    
    // 统计总修复数量
    const totalFixes = results.reduce((sum, result) => sum + result.fixes.length, 0);
    const endTime = Date.now();
    const totalProcessTime = ((endTime - startTime) / 1000).toFixed(2);
    
    console.log('\n========== 处理完成 ==========');
    console.log(`共处理了 ${files.length} 个文件`);
    console.log(`共修复了 ${totalFixes} 个问题`);
    console.log(`总处理时间: ${totalProcessTime} 秒`);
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
  fixExcelFile,
  generateFixReport
}; 