# 英语学习材料翻译修复工具

这个工具用于检测和修复英语学习材料中的翻译问题，特别是将中文翻译中的占位符 `**词**` 替换为正确的中文翻译。

## 功能特点

- 自动检测Excel文件中包含 `**词**` 占位符的中文翻译
- 使用DeepSeek API进行精确的上下文翻译
- 支持多轮修复流程，确保翻译质量
- 支持批量处理和并发翻译
- 生成详细的检测报告和修复报告
- 提供灵活的文件处理选项

## 安装

1. 确保已安装Node.js (v14+)和npm
2. 克隆或下载本项目
3. 安装依赖：

```bash
npm install
```

4. 配置环境变量：
   - 复制`.env.example`文件为`.env`
   - 在`.env`文件中设置DeepSeek API密钥

## 使用方法

### 1. 检测翻译问题

```bash
npx ts-node check-translations.ts <目标目录>
```

这将生成一个报告，列出所有包含 `**词**` 占位符的翻译问题。报告将保存在 `reports` 目录下。

### 2. 修复翻译问题

使用改进版的修复脚本：

```bash
npx ts-node fix-translations-improved.ts <目标目录> [选项]
```

选项：
- `--max-concurrent <数量>` - 设置最大并发请求数（默认100）
- `--overwrite-source` - 直接修改源文件而不是创建新文件
- `--max-issues <数量>` - 限制处理的问题数量

### 3. 多轮修复流程

推荐的工作流程：

1. 首轮检查：
```bash
npx ts-node check-translations.ts <目标目录>
```

2. 首轮修复：
```bash
npx ts-node fix-translations-improved.ts <目标目录> --overwrite-source
```

3. 二次检查：
```bash
npx ts-node check-translations.ts <目标目录>
```

4. 针对性修复：
```bash
npx ts-node fix-translations-improved.ts <问题文件目录> --overwrite-source
```

## 项目结构

- `check-translations.ts` - 检测翻译问题的脚本
- `fix-translations.ts` - 基础版修复脚本
- `fix-translations-improved.ts` - 改进版修复脚本，支持更多功能
- `package.json` - 项目依赖和脚本
- `tsconfig.json` - TypeScript配置
- `.env` - 环境变量配置

## 注意事项

- 使用 `--overwrite-source` 选项时请确保有文件备份
- 建议采用多轮修复流程，确保翻译质量
- 对于大量文件，建议分批处理以提高效率
- 请确保DeepSeek API密钥有足够的额度
- 处理大量文件时可能需要较长时间，请耐心等待

## 最佳实践

1. 总是先运行检查脚本了解问题范围
2. 对大量文件进行首轮修复
3. 再次检查，找出剩余问题
4. 针对特定问题文件进行二次修复
5. 最后进行验证检查

## 性能优化

- 使用 `--max-concurrent` 调整并发数，根据API限制和系统性能选择合适的值
- 对于大量文件，可以按目录分批处理
- 使用 `--max-issues` 可以限制单次处理的问题数量，便于调试和控制 