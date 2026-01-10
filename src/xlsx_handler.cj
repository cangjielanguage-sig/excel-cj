/*
 * Copyright (c) Huawei Technologies Co., Ltd. 2026. All rights reserved.
 * This source file is part of the Cangjie project, licensed under Apache-2.0 
 * with Runtime Library Exception.
 *
 * See https://cangjie-lang.cn/pages/LICENSE for license information.
 */
 
/**
 * XLSX处理模块
 * 提供XLSX格式的XML生成和读取功能
 */
package excel_cj

import std.collection.ArrayList
import std.collection.HashMap

/**
 * XLSX写入器类
 */
public class XlsxWriter {
    public init() {}

    /**
     * 生成[Content_Types].xml
     */
    public func generateContentTypes(workbook: Workbook): String {
        var content = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        content += "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\n"
        content += "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\n"
        content += "<Default Extension=\"xml\" ContentType=\"application/xml\"/>\n"
        content += "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>\n"
        content += "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>\n"
        content += "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>\n"
        
        var i: Int64 = 0
        while (i < workbook.getSheetCount()) {
            content += "<Override PartName=\"/xl/worksheets/sheet${i + 1}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>\n"
            i += 1
        }
        
        content += "</Types>"
        return content
    }

    /**
     * 生成_rels/.rels
     */
    public func generateRels(): String {
        var content = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        content += "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n"
        content += "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>\n"
        content += "</Relationships>"
        return content
    }

    /**
     * 生成xl/workbook.xml
     */
    public func generateWorkbook(workbook: Workbook): String {
        var content = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        content += "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n"
        content += "<sheets>\n"
        
        var i: Int64 = 0
        while (i < workbook.getSheetCount()) {
            let sheetOpt = workbook.getSheet(i)
            if (sheetOpt.isSome()) {
                let sheet = sheetOpt.getOrThrow()
                content += "<sheet name=\"${escapeXml(sheet.name)}\" sheetId=\"${i + 1}\" r:id=\"rId${i + 1}\"/>\n"
            }
            i += 1
        }
        
        content += "</sheets>\n"
        content += "</workbook>"
        return content
    }

    /**
     * 生成xl/_rels/workbook.xml.rels
     */
    public func generateWorkbookRels(workbook: Workbook): String {
        var content = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        content += "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n"
        
        var i: Int64 = 0
        while (i < workbook.getSheetCount()) {
            content += "<Relationship Id=\"rId${i + 1}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet${i + 1}.xml\"/>\n"
            i += 1
        }
        
        let nextId = workbook.getSheetCount() + 1
        content += "<Relationship Id=\"rId${nextId}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>\n"
        content += "<Relationship Id=\"rId${nextId + 1}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>\n"
        content += "</Relationships>"
        return content
    }

    /**
     * 生成xl/styles.xml
     */
    public func generateStyles(): String {
        var content = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        content += "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n"
        content += "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>\n"
        content += "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>\n"
        content += "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>\n"
        content += "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>\n"
        content += "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>\n"
        content += "</styleSheet>"
        return content
    }

    /**
     * 生成工作表XML
     */
    public func generateSheet(sheet: Sheet): String {
        var content = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        content += "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n"
        content += "<sheetData>\n"
        
        let rowCount = sheet.getRowCount()
        let colCount = sheet.getColumnCount()
        
        var row: Int64 = 0
        while (row < rowCount) {
            var hasData = false
            var rowContent = "<row r=\"${row + 1}\">\n"
            
            var col: Int64 = 0
            while (col < colCount) {
                let cell = sheet.getCell(row, col)
                let value = cell.getString()
                
                if (!value.isEmpty()) {
                    hasData = true
                    let coord = cell.getCoordinate()
                    rowContent += "<c r=\"${coord}\" t=\"inlineStr\"><is><t>${escapeXml(value)}</t></is></c>\n"
                }
                col += 1
            }
            
            rowContent += "</row>\n"
            
            if (hasData) {
                content += rowContent
            }
            row += 1
        }
        
        content += "</sheetData>\n"
        content += "</worksheet>"
        return content
    }

    /**
     * XML转义
     */
    private func escapeXml(text: String): String {
        var result = text
        result = result.replace("&", "&amp;")
        result = result.replace("<", "&lt;")
        result = result.replace(">", "&gt;")
        result = result.replace("\"", "&quot;")
        result = result.replace("'", "&apos;")
        return result
    }
}

/**
 * XLSX读取器类
 */
public class XlsxReader {
    private var sharedStrings: ArrayList<String> = ArrayList<String>()
    
    public init() {}
    
    /**
     * 从 ZIP 条目映射中读取工作簿
     * @param entries ZIP 文件条目映射
     * @return 解析后的工作簿
     */
    public func readFromEntries(entries: HashMap<String, ZipReadEntry>): Workbook {
        let workbook = Workbook()
        
        // 1. 解析共享字符串（如果存在）
        if (entries.contains("xl/sharedStrings.xml")) {
            let ssEntry = entries["xl/sharedStrings.xml"]
            parseSharedStrings(ssEntry.getDataAsString())
        }
        
        // 2. 解析 workbook.xml 获取工作表信息
        var sheetNames = ArrayList<String>()
        if (entries.contains("xl/workbook.xml")) {
            let wbEntry = entries["xl/workbook.xml"]
            sheetNames = parseWorkbookXml(wbEntry.getDataAsString())
        }
        
        // 3. 解析各个工作表
        var sheetIndex: Int64 = 1
        while (sheetIndex <= Int64(sheetNames.size)) {
            let sheetPath = "xl/worksheets/sheet${sheetIndex}.xml"
            if (entries.contains(sheetPath)) {
                let sheetEntry = entries[sheetPath]
                let sheetName = if (sheetIndex <= Int64(sheetNames.size)) {
                    sheetNames[sheetIndex - 1]
                } else {
                    "Sheet${sheetIndex}"
                }
                let sheet = workbook.createSheet(sheetName)
                parseSheetXml(sheetEntry.getDataAsString(), sheet)
            }
            sheetIndex += 1
        }
        
        // 如果没有从 workbook.xml 获取到工作表，尝试直接解析 sheet1.xml
        if (workbook.getSheetCount() == 0) {
            var idx: Int64 = 1
            while (idx <= 100) {  // 最多尝试100个工作表
                let sheetPath = "xl/worksheets/sheet${idx}.xml"
                if (entries.contains(sheetPath)) {
                    let sheetEntry = entries[sheetPath]
                    let sheet = workbook.createSheet("Sheet${idx}")
                    parseSheetXml(sheetEntry.getDataAsString(), sheet)
                } else {
                    break
                }
                idx += 1
            }
        }
        
        return workbook
    }
    
    /**
     * 解析共享字符串
     */
    private func parseSharedStrings(xml: String): Unit {
        this.sharedStrings = ArrayList<String>()
        
        // 简单解析 <t>...</t> 标签
        var inT = false
        var currentText = ""
        var i: Int64 = 0
        let runes = xml.toRuneArray()
        let size = Int64(runes.size)
        
        while (i < size) {
            // 检查 <t> 或 <t ...>
            if (i + 2 < size && runes[i] == r'<' && runes[i + 1] == r't' && 
                (runes[i + 2] == r'>' || runes[i + 2] == r' ')) {
                // 找到 > 结束
                while (i < size && runes[i] != r'>') {
                    i += 1
                }
                i += 1
                inT = true
                currentText = ""
            } else if (i + 3 < size && runes[i] == r'<' && runes[i + 1] == r'/' && 
                       runes[i + 2] == r't' && runes[i + 3] == r'>') {
                // </t>
                if (inT) {
                    this.sharedStrings.add(unescapeXml(currentText))
                }
                inT = false
                i += 4
            } else {
                if (inT) {
                    currentText += runes[i].toString()
                }
                i += 1
            }
        }
    }
    
    /**
     * 解析 workbook.xml 获取工作表名称列表
     */
    private func parseWorkbookXml(xml: String): ArrayList<String> {
        var sheetNames = ArrayList<String>()
        
        // 解析 <sheet name="..." ... /> 标签
        var i: Int64 = 0
        let runes = xml.toRuneArray()
        let size = Int64(runes.size)
        
        while (i < size) {
            // 查找 <sheet
            if (i + 6 < size && runes[i] == r'<' && runes[i + 1] == r's' && 
                runes[i + 2] == r'h' && runes[i + 3] == r'e' && 
                runes[i + 4] == r'e' && runes[i + 5] == r't') {
                
                // 在 /> 之前找 name="..."
                var j = i + 6
                while (j < size && !(runes[j] == r'/' || (runes[j] == r'>' && j > 0 && runes[j-1] != r'/'))) {
                    // 查找 name=
                    if (j + 5 < size && runes[j] == r'n' && runes[j + 1] == r'a' && 
                        runes[j + 2] == r'm' && runes[j + 3] == r'e' && runes[j + 4] == r'=') {
                        j += 5
                        // 跳过引号
                        if (j < size && (runes[j] == r'"' || runes[j] == r'\'')) {
                            let quoteChar = runes[j]
                            j += 1
                            var name = ""
                            while (j < size && runes[j] != quoteChar) {
                                name += runes[j].toString()
                                j += 1
                            }
                            sheetNames.add(unescapeXml(name))
                        }
                    }
                    j += 1
                }
                i = j
            } else {
                i += 1
            }
        }
        
        return sheetNames
    }
    
    /**
     * 解析工作表 XML
     */
    private func parseSheetXml(xml: String, sheet: Sheet): Unit {
        // 解析 <row>...</row> 和 <c>...</c>
        var i: Int64 = 0
        let runes = xml.toRuneArray()
        let size = Int64(runes.size)
        
        while (i < size) {
            // 查找 <c 标签（单元格）
            if (i + 2 < size && runes[i] == r'<' && runes[i + 1] == r'c' && 
                (runes[i + 2] == r' ' || runes[i + 2] == r'>')) {
                
                // 解析单元格
                let cellEnd = findTagEnd(runes, i, size)
                if (cellEnd > i) {
                    parseCellTag(runes, i, cellEnd, sheet)
                    i = cellEnd
                } else {
                    i += 1
                }
            } else {
                i += 1
            }
        }
    }
    
    /**
     * 查找标签结束位置（包括自闭合标签和完整标签）
     */
    private func findTagEnd(runes: Array<Rune>, start: Int64, size: Int64): Int64 {
        var i = start
        var tagName = ""
        var depth = 0
        
        // 跳过 <
        i += 1
        
        // 读取标签名
        while (i < size && runes[i] != r' ' && runes[i] != r'>' && runes[i] != r'/') {
            tagName += runes[i].toString()
            i += 1
        }
        
        // 找到开始标签的结束
        while (i < size) {
            if (runes[i] == r'/' && i + 1 < size && runes[i + 1] == r'>') {
                // 自闭合标签
                return i + 2
            } else if (runes[i] == r'>') {
                // 开始标签结束，查找结束标签
                i += 1
                depth = 1
                while (i < size && depth > 0) {
                    if (runes[i] == r'<') {
                        if (i + 1 < size && runes[i + 1] == r'/') {
                            // 可能是结束标签
                            depth -= 1
                            if (depth == 0) {
                                // 找到 >
                                while (i < size && runes[i] != r'>') {
                                    i += 1
                                }
                                return i + 1
                            }
                        } else if (i + 1 < size && runes[i + 1] != r'!' && runes[i + 1] != r'?') {
                            // 可能是新的开始标签（但需要检查是否是同名标签）
                            // 简化处理：只追踪 c 标签
                            if (i + 2 < size && runes[i + 1] == r'c' && 
                                (runes[i + 2] == r' ' || runes[i + 2] == r'>')) {
                                depth += 1
                            }
                        }
                    }
                    i += 1
                }
                return i
            }
            i += 1
        }
        
        return size
    }
    
    /**
     * 解析单元格标签
     */
    private func parseCellTag(runes: Array<Rune>, start: Int64, end: Int64, sheet: Sheet): Unit {
        var cellRef = ""
        var cellType = ""
        var cellValue = ""
        
        // 提取属性
        var i = start + 2  // 跳过 <c
        
        // 读取属性
        while (i < end) {
            // 找 r= (单元格引用)
            if (i + 2 < end && runes[i] == r'r' && runes[i + 1] == r'=') {
                i += 2
                if (i < end && (runes[i] == r'"' || runes[i] == r'\'')) {
                    let quoteChar = runes[i]
                    i += 1
                    while (i < end && runes[i] != quoteChar) {
                        cellRef += runes[i].toString()
                        i += 1
                    }
                }
            }
            // 找 t= (类型)
            else if (i + 2 < end && runes[i] == r't' && runes[i + 1] == r'=') {
                i += 2
                if (i < end && (runes[i] == r'"' || runes[i] == r'\'')) {
                    let quoteChar = runes[i]
                    i += 1
                    while (i < end && runes[i] != quoteChar) {
                        cellType += runes[i].toString()
                        i += 1
                    }
                }
            }
            i += 1
        }
        
        // 查找 <v> 值（普通值）
        i = start
        while (i + 3 < end) {
            if (runes[i] == r'<' && runes[i + 1] == r'v' && runes[i + 2] == r'>') {
                i += 3
                while (i + 4 < end && !(runes[i] == r'<' && runes[i + 1] == r'/' && 
                       runes[i + 2] == r'v' && runes[i + 3] == r'>')) {
                    cellValue += runes[i].toString()
                    i += 1
                }
                break
            }
            i += 1
        }
        
        // 查找 <t> 值（内联字符串 inlineStr）
        if (cellValue.isEmpty()) {
            i = start
            while (i + 2 < end) {
                if (runes[i] == r'<' && runes[i + 1] == r't') {
                    // 可能是 <t> 或 <t ...>
                    var j = i + 2
                    while (j < end && runes[j] != r'>') {
                        j += 1
                    }
                    j += 1  // 跳过 >
                    
                    // 读取内容直到 </t>
                    while (j + 4 < end && !(runes[j] == r'<' && runes[j + 1] == r'/' && 
                           runes[j + 2] == r't' && runes[j + 3] == r'>')) {
                        cellValue += runes[j].toString()
                        j += 1
                    }
                    break
                }
                i += 1
            }
        }
        
        // 处理值
        var finalValue = cellValue
        if (cellType == "s" && !cellValue.isEmpty()) {
            // 共享字符串索引
            let index = parseIntSimple(cellValue)
            if (index >= 0 && index < Int64(this.sharedStrings.size)) {
                finalValue = this.sharedStrings[index]
            }
        } else if (cellType == "inlineStr") {
            finalValue = unescapeXml(cellValue)
        } else {
            finalValue = unescapeXml(cellValue)
        }
        
        // 设置单元格值
        if (!cellRef.isEmpty() && !finalValue.isEmpty()) {
            let (row, col) = parseCellReference(cellRef)
            sheet.setCellValue(row, col, finalValue)
        }
    }
    
    /**
     * 解析单元格引用（如 "A1" -> (0, 0)）
     */
    private func parseCellReference(ref: String): (Int64, Int64) {
        var colPart = ""
        var rowPart = ""
        
        for (ch in ref.runes()) {
            let code = UInt32(ch)
            if ((code >= 65 && code <= 90) || (code >= 97 && code <= 122)) {
                colPart += ch.toString()
            } else if (code >= 48 && code <= 57) {
                rowPart += ch.toString()
            }
        }
        
        let col = Cell.columnNameToIndex(colPart)
        var row: Int64 = 0
        if (!rowPart.isEmpty()) {
            row = parseIntSimple(rowPart) - 1
        }
        
        return (row, col)
    }
    
    /**
     * 简单整数解析
     */
    private func parseIntSimple(str: String): Int64 {
        var result: Int64 = 0
        for (ch in str.runes()) {
            let code = UInt32(ch)
            if (code >= 48 && code <= 57) {
                result = result * 10 + Int64(code - 48)
            }
        }
        return result
    }
    
    /**
     * XML 反转义
     */
    private func unescapeXml(text: String): String {
        var result = text
        result = result.replace("&lt;", "<")
        result = result.replace("&gt;", ">")
        result = result.replace("&quot;", "\"")
        result = result.replace("&apos;", "'")
        result = result.replace("&amp;", "&")
        return result
    }
}
