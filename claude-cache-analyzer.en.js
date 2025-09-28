#!/usr/bin/env node

/**
 * Cache Content Analyzer for Claude Code JSONL files
 * Analyzes cache content in Claude Code JSONL files
 */

import fs from 'fs';
import path from 'path';
// import XLSX from 'xlsx';

/**
 * Determine data type
 */
function getDataType(cacheCreation, cacheRead) {
    if (cacheCreation > 0 && cacheRead > 0) return "Cache Create & Read";
    if (cacheCreation > 0) return "Cache Create";
    if (cacheRead > 0) return "Cache Read";
    return "Normal";
}

/**
 * Extract full content text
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
    console.log(`📄 Analyzing file: ${jsonlFilePath}\n`);
    
    const content = fs.readFileSync(jsonlFilePath, 'utf-8');
    const lines = content.trim().split('\n').filter(line => line.length > 0);
    
    let totalCacheCreation = 0;
    let totalCacheRead = 0;
    let cacheSessionsCount = 0;
    const allData = [];
    
    lines.forEach((line, index) => {
        try {
            const data = JSON.parse(line);
            
            // Process all messages, not just those with cache
            if (data.message) {
                const usage = data.message.usage || {};
                const cacheCreation = usage.cache_creation_input_tokens || 0;
                const cacheRead = usage.cache_read_input_tokens || 0;
                
                totalCacheCreation += cacheCreation;
                totalCacheRead += cacheRead;
                
                if (cacheCreation > 0 || cacheRead > 0) {
                    cacheSessionsCount++;
                }
                
                // Extract content from all messages - handle various content formats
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
                    fullContent: fullContent.substring(0, 1000), // Limit Excel cell size
                    inputTokens: usage.input_tokens || 0,
                    outputTokens: usage.output_tokens || 0
                });
            }
        } catch (error) {
            console.warn(`⚠️  Line ${index + 1} JSON parsing error: ${error.message}`);
        }
    });
    
    // Output statistics
    console.log(`📊 Cache Statistics:`);
    console.log(`   Total cache creation tokens: ${totalCacheCreation.toLocaleString()}`);
    console.log(`   Total cache read tokens: ${totalCacheRead.toLocaleString()}`);
    console.log(`   Messages involving cache: ${cacheSessionsCount}`);
    console.log(`   Total messages: ${lines.length}\n`);
    
    // Process based on output format
    if (outputFormat === 'excel') {
        const excelFilePath = generateExcel(allData, jsonlFilePath);
        console.log(`✅ Excel file generated: ${excelFilePath}`);
    } else {
        // Display cache content details (only show entries with cache)
        const cacheItems = allData.filter(item => item.dataType !== 'Normal');
        if (cacheItems.length > 0) {
            console.log(`🔍 Cache Content Details:`);
            cacheItems.slice(0, 10).forEach((item, idx) => {
                console.log(`\n--- Cache Entry ${idx + 1} ---`);
                console.log(`   Line: ${item.line}`);
                console.log(`   Time: ${item.timestamp}`);
                console.log(`   Data Type: ${item.dataType}`);
                console.log(`   Model: ${item.model}`);
                console.log(`   Cache Creation: ${item.cacheCreation} tokens`);
                console.log(`   Cache Read: ${item.cacheRead} tokens`);
                console.log(`   Content Type: ${item.contentType}`);
                console.log(`   Content Preview: ${item.contentPreview}`);
            });
            
            if (cacheItems.length > 10) {
                console.log(`\n... and ${cacheItems.length - 10} more cache entries (use --excel to view complete data)`);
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
 * Generate Excel file
 */
function generateExcel(data, jsonlFilePath) {
    // Create workbook
    const workbook = XLSX.utils.book_new();
    
    // Prepare Excel data
    const excelData = data.map(item => ({
        'Line': item.line,
        'Timestamp': item.timestamp,
        'Data Type': item.dataType,
        'Model': item.model,
        'Cache Creation Tokens': item.cacheCreation,
        'Cache Read Tokens': item.cacheRead,
        'Input Tokens': item.inputTokens,
        'Output Tokens': item.outputTokens,
        'Content Type': item.contentType,
        'Content Preview': item.contentPreview,
        'Full Content': item.fullContent
    }));
    
    // Create worksheet
    const worksheet = XLSX.utils.json_to_sheet(excelData);
    
    // Set column widths
    const columnWidths = [
        { wch: 8 },   // Line
        { wch: 20 },  // Timestamp
        { wch: 18 },  // Data Type
        { wch: 25 },  // Model
        { wch: 12 },  // Cache Creation Tokens
        { wch: 12 },  // Cache Read Tokens
        { wch: 10 },  // Input Tokens
        { wch: 10 },  // Output Tokens
        { wch: 15 },  // Content Type
        { wch: 50 },  // Content Preview
        { wch: 80 }   // Full Content
    ];
    worksheet['!cols'] = columnWidths;
    
    // Add worksheet to workbook
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Cache Analysis');
    
    // Generate output file path
    const inputFileName = path.basename(jsonlFilePath, path.extname(jsonlFilePath));
    const outputDir = path.dirname(jsonlFilePath);
    const excelFilePath = path.join(outputDir, `${inputFileName}_cache_analysis.xlsx`);
    
    // Write Excel file
    XLSX.writeFile(workbook, excelFilePath);
    
    return excelFilePath;
}

// Command line usage example
function showUsage() {
    console.log('🔧 Cache Analyzer for Claude Code JSONL files');
    console.log('');
    console.log('Usage:');
    console.log('  node cache-analyzer.js <jsonl-file-path> [--excel]');
    console.log('');
    console.log('Parameters:');
    console.log('  <jsonl-file-path>  Path to JSONL file');
    console.log('  --excel           Generate Excel file instead of console output');
    console.log('');
    console.log('Examples:');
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
    console.error(`❌ File does not exist: ${filePath}`);
    process.exit(1);
}

analyzeCacheContent(filePath, outputFormat);
