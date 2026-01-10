/*
 * Copyright (c) Huawei Technologies Co., Ltd. 2026. All rights reserved.
 * This source file is part of the Cangjie project, licensed under Apache-2.0 
 * with Runtime Library Exception.
 *
 * See https://cangjie-lang.cn/pages/LICENSE for license information.
 */
 
/**
 * CSV处理模块
 */
package excel_cj

/**
 * CSV配置类
 */
public class CsvConfig {
    public var delimiter: Rune
    public var quoteChar: Rune
    public var hasHeader: Bool
    public var lineTerminator: String

    public init() {
        this.delimiter = r','
        this.quoteChar = r'"'
        this.hasHeader = true
        this.lineTerminator = "\r\n"
    }

    public func withDelimiter(delimiter: Rune): CsvConfig {
        this.delimiter = delimiter
        return this
    }

    public func withQuoteChar(quoteChar: Rune): CsvConfig {
        this.quoteChar = quoteChar
        return this
    }

    public func withHeader(hasHeader: Bool): CsvConfig {
        this.hasHeader = hasHeader
        return this
    }
}

/**
 * CSV写入器类
 */
public class CsvWriter {
    private var config: CsvConfig

    public init() {
        this.config = CsvConfig()
    }

    public init(config: CsvConfig) {
        this.config = config
    }

    /**
     * 将工作表转换为CSV字符串
     */
    public func generateContent(sheet: Sheet): String {
        var content = ""
        let rowCount = sheet.getRowCount()
        let colCount = sheet.getColumnCount()
        
        var row: Int64 = 0
        while (row < rowCount) {
            if (row > 0) {
                content += this.config.lineTerminator
            }
            
            var col: Int64 = 0
            while (col < colCount) {
                if (col > 0) {
                    content += this.config.delimiter.toString()
                }
                
                let cell = sheet.getCell(row, col)
                content += escapeField(cell.getString())
                col += 1
            }
            row += 1
        }
        
        return content
    }

    private func escapeField(field: String): String {
        let delimiterStr = this.config.delimiter.toString()
        let quoteStr = this.config.quoteChar.toString()
        
        let needQuote = field.contains(delimiterStr) || 
                        field.contains(quoteStr) || 
                        field.contains("\n") || 
                        field.contains("\r")
        
        if (needQuote) {
            let escaped = field.replace(quoteStr, quoteStr + quoteStr)
            return quoteStr + escaped + quoteStr
        }
        
        return field
    }
}

/**
 * CSV读取器类
 */
public class CsvReader {
    private var config: CsvConfig

    public init() {
        this.config = CsvConfig()
    }

    public init(config: CsvConfig) {
        this.config = config
    }

    /**
     * 从字符串内容解析CSV数据
     */
    public func parseContent(content: String, sheetName: String): Workbook {
        let workbook = Workbook()
        let sheet = workbook.createSheet(sheetName)
        
        var currentLine = ""
        var inQuotes = false
        var rowIndex: Int64 = 0
        
        for (ch in content.runes()) {
            if (ch == this.config.quoteChar) {
                inQuotes = !inQuotes
                currentLine += ch.toString()
            } else if ((ch == r'\n' || ch == r'\r') && !inQuotes) {
                if (!currentLine.isEmpty()) {
                    parseLineToSheet(sheet, currentLine, rowIndex)
                    rowIndex += 1
                    currentLine = ""
                }
            } else {
                currentLine += ch.toString()
            }
        }
        
        if (!currentLine.isEmpty()) {
            parseLineToSheet(sheet, currentLine, rowIndex)
        }
        
        return workbook
    }

    private func parseLineToSheet(sheet: Sheet, line: String, rowIndex: Int64): Unit {
        var currentField = ""
        var inQuotes = false
        var colIndex: Int64 = 0
        
        for (ch in line.runes()) {
            if (ch == this.config.quoteChar) {
                inQuotes = !inQuotes
            } else if (ch == this.config.delimiter && !inQuotes) {
                sheet.setCellValue(rowIndex, colIndex, unquote(currentField))
                colIndex += 1
                currentField = ""
            } else {
                currentField += ch.toString()
            }
        }
        
        sheet.setCellValue(rowIndex, colIndex, unquote(currentField))
    }

    private func unquote(field: String): String {
        var result = field.trimAscii()
        let quoteStr = this.config.quoteChar.toString()
        
        if (result.size >= 2 && result.startsWith(quoteStr) && result.endsWith(quoteStr)) {
            result = result[1..result.size-1]
            result = result.replace(quoteStr + quoteStr, quoteStr)
        }
        return result
    }
}
