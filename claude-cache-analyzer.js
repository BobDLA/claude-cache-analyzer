#!/usr/bin/env node

/**
 * Cache Content Analyzer for Claude Code JSONL files
 * 分析 Claude Code JSONL 文件中的缓存内容
 */

import fs from 'fs';
import path from 'path';
import XLSX from 'xlsx';

/**
 * 确定数据类型
 */
function getDataType(cacheCreation, cacheRead) {
    if (cacheCreation > 0 && cacheRead > 0) return "Cache Create & Read";
    if (cacheCreation > 0) return "Cache Create";
    if (cacheRead > 0) return "Cache Read";
    return "Normal";
}

/**
 * 提取完整内容文本
 */
function extractFullContent(messageContent) {
    if (!messageContent) return '';
    
    if (!Array.isArray(messageContent)) {
        if (typeof messageContent === 'string') {
            return messageContent;
        }
        return JSON.stringify(messageContent);
    }
    
    return messageContent.map(item => {
        if (item.type === 'text') {
            return item.text || '';
        } else if (item.type === 'tool_use') {
            return `[Tool: ${item.name}] ${JSON.stringify(item.input || {})}`;
        } else if (item.type === 'thinking') {
            return `[Thinking] ${item.text || ''}`;
        } else {
            return `[${item.type}] ${JSON.stringify(item)}`;
        }
    }).join('\n\n');
}

function analyzeCacheContent(jsonlFilePath, outputFormat = 'console') {
    console.log(`📄 分析文件: ${jsonlFilePath}\n`);
    
    const content = fs.readFileSync(jsonlFilePath, 'utf-8');
    const lines = content.trim().split('\n').filter(line => line.length > 0);
    
    let totalCacheCreation = 0;
    let totalCacheRead = 0;
    let cacheSessionsCount = 0;
    const allData = [];
    
    lines.forEach((line, index) => {
        try {
            const data = JSON.parse(line);
            
            // 处理所有消息，不仅仅是有缓存的
            if (data.message) {
                const usage = data.message.usage || {};
                const cacheCreation = usage.cache_creation_input_tokens || 0;
                const cacheRead = usage.cache_read_input_tokens || 0;
                
                totalCacheCreation += cacheCreation;
                totalCacheRead += cacheRead;
                
                if (cacheCreation > 0 || cacheRead > 0) {
                    cacheSessionsCount++;
                }
                
                // 提取所有消息的内容 - 处理各种content格式
                let contentTypes = '';
                let contentPreview = '';
                let fullContent = '';
                
                if (data.message.content) {
                    if (Array.isArray(data.message.content)) {
                        contentTypes = data.message.content.map(c => c.type).join(', ');
                        contentPreview = data.message.content
                            .filter(c => c.type === 'text')
                            .map(c => c.text?.substring(0, 200) + '...')
                            .join(' | ');
                        fullContent = extractFullContent(data.message.content);
                    } else if (typeof data.message.content === 'string') {
                        contentTypes = 'text';
                        contentPreview = data.message.content.substring(0, 200) + '...';
                        fullContent = data.message.content;
                    } else {
                        contentTypes = 'unknown';
                        contentPreview = JSON.stringify(data.message.content).substring(0, 200) + '...';
                        fullContent = JSON.stringify(data.message.content);
                    }
                }
                
                allData.push({
                    line: index + 1,
                    timestamp: data.timestamp || '',
                    dataType: getDataType(cacheCreation, cacheRead),
                    model: data.message.model || 'Unknown',
                    cacheCreation,
                    cacheRead,
                    contentType: contentTypes,
                    contentPreview,
                    fullContent: fullContent.substring(0, 1000), // 限制Excel单元格大小
                    inputTokens: usage.input_tokens || 0,
                    outputTokens: usage.output_tokens || 0
                });
            }
        } catch (error) {
            console.warn(`⚠️  第 ${index + 1} 行 JSON 解析错误: ${error.message}`);
        }
    });
    
    // 输出统计结果
    console.log(`📊 缓存统计结果:`);
    console.log(`   总缓存创建令牌数: ${totalCacheCreation.toLocaleString()}`);
    console.log(`   总缓存读取令牌数: ${totalCacheRead.toLocaleString()}`);
    console.log(`   涉及缓存的消息数: ${cacheSessionsCount}`);
    console.log(`   总消息数: ${lines.length}\n`);
    
    // 根据输出格式决定处理方式
    if (outputFormat === 'excel') {
        const excelFilePath = generateExcel(allData, jsonlFilePath);
        console.log(`✅ Excel文件已生成: ${excelFilePath}`);
    } else {
        // 显示缓存内容详情（仅显示有缓存的条目）
        const cacheItems = allData.filter(item => item.dataType !== 'Normal');
        if (cacheItems.length > 0) {
            console.log(`🔍 缓存内容详情:`);
            cacheItems.slice(0, 10).forEach((item, idx) => {
                console.log(`\n--- 缓存条目 ${idx + 1} ---`);
                console.log(`   行号: ${item.line}`);
                console.log(`   时间: ${item.timestamp}`);
                console.log(`   数据类型: ${item.dataType}`);
                console.log(`   模型: ${item.model}`);
                console.log(`   缓存创建: ${item.cacheCreation} tokens`);
                console.log(`   缓存读取: ${item.cacheRead} tokens`);
                console.log(`   内容类型: ${item.contentType}`);
                console.log(`   内容预览: ${item.contentPreview}`);
            });
            
            if (cacheItems.length > 10) {
                console.log(`\n... 还有 ${cacheItems.length - 10} 个缓存条目（使用 --excel 查看完整数据）`);
            }
        }
    }
    
    return {
        totalCacheCreation,
        totalCacheRead,
        cacheSessionsCount,
        totalMessages: lines.length,
        allData
    };
}

/**
 * 生成Excel文件
 */
function generateExcel(data, jsonlFilePath) {
    // 创建工作簿
    const workbook = XLSX.utils.book_new();
    
    // 准备Excel数据
    const excelData = data.map(item => ({
        '行号': item.line,
        '时间戳': item.timestamp,
        '数据类型': item.dataType,
        '模型': item.model,
        '缓存创建令牌': item.cacheCreation,
        '缓存读取令牌': item.cacheRead,
        '输入令牌': item.inputTokens,
        '输出令牌': item.outputTokens,
        '内容类型': item.contentType,
        '内容预览': item.contentPreview,
        '完整内容': item.fullContent
    }));
    
    // 创建工作表
    const worksheet = XLSX.utils.json_to_sheet(excelData);
    
    // 设置列宽
    const columnWidths = [
        { wch: 8 },   // 行号
        { wch: 20 },  // 时间戳
        { wch: 18 },  // 数据类型
        { wch: 25 },  // 模型
        { wch: 12 },  // 缓存创建令牌
        { wch: 12 },  // 缓存读取令牌
        { wch: 10 },  // 输入令牌
        { wch: 10 },  // 输出令牌
        { wch: 15 },  // 内容类型
        { wch: 50 },  // 内容预览
        { wch: 80 }   // 完整内容
    ];
    worksheet['!cols'] = columnWidths;
    
    // 添加工作表到工作簿
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Cache Analysis');
    
    // 生成输出文件路径
    const inputFileName = path.basename(jsonlFilePath, path.extname(jsonlFilePath));
    const outputDir = path.dirname(jsonlFilePath);
    const excelFilePath = path.join(outputDir, `${inputFileName}_cache_analysis.xlsx`);
    
    // 写入Excel文件
    XLSX.writeFile(workbook, excelFilePath);
    
    return excelFilePath;
}

// 命令行使用示例
function showUsage() {
    console.log('🔧 Cache Analyzer for Claude Code JSONL files');
    console.log('');
    console.log('使用方法:');
    console.log('  node cache-analyzer.js <jsonl-file-path> [--excel]');
    console.log('');
    console.log('参数:');
    console.log('  <jsonl-file-path>  JSONL文件路径');
    console.log('  --excel           生成Excel文件而不是控制台输出');
    console.log('');
    console.log('示例:');
    console.log('  node cache-analyzer.js /Users/twomonkeys/.claude/projects/project/session/file.jsonl');
    console.log('  node cache-analyzer.js /Users/twomonkeys/.claude/projects/project/session/file.jsonl --excel');
}

if (process.argv.length < 3) {
    showUsage();
    process.exit(1);
}

const filePath = process.argv[2];
const outputFormat = process.argv.includes('--excel') ? 'excel' : 'console';

if (!fs.existsSync(filePath)) {
    console.error(`❌ 文件不存在: ${filePath}`);
    process.exit(1);
}

analyzeCacheContent(filePath, outputFormat);