/*
 * Copyright (c) Huawei Technologies Co., Ltd. 2026. All rights reserved.
 * This source file is part of the Cangjie project, licensed under Apache-2.0 
 * with Runtime Library Exception.
 *
 * See https://cangjie-lang.cn/pages/LICENSE for license information.
 */
 
/**
 * cj_excel - 仓颉语言Excel处理库
 */
package cj_excel

import std.collection.ArrayList
import std.fs.*

/**
 * 库版本号
 */
public let VERSION: String = "1.0.0"

/**
 * 库名称
 */
public let NAME: String = "cj_excel"

/**
 * 从二维数组创建工作簿
 */
public func createWorkbookFromArray(data: Array<Array<String>>, sheetName!: String = "Sheet1"): Workbook {
    let workbook = Workbook()
    let sheet = workbook.createSheet(sheetName)
    
    var rowIndex: Int64 = 0
    while (rowIndex < Int64(data.size)) {
        let row = data[rowIndex]
        var colIndex: Int64 = 0
        while (colIndex < Int64(row.size)) {
            sheet.setCellValue(rowIndex, colIndex, row[colIndex])
            colIndex += 1
        }
        rowIndex += 1
    }
    
    return workbook
}

/**
 * 快速创建空工作簿
 */
public func createEmptyWorkbook(sheetNames!: Array<String> = ["Sheet1"]): Workbook {
    let workbook = Workbook()
    
    for (name in sheetNames) {
        workbook.createSheet(name)
    }
    
    return workbook
}

/**
 * 从CSV字符串创建工作簿
 */
public func parseCSV(content: String, sheetName!: String = "Sheet1"): Workbook {
    let reader = CsvReader()
    return reader.parseContent(content, sheetName)
}

/**
 * 将工作簿导出为CSV字符串
 */
public func toCSV(workbook: Workbook, sheetIndex!: Int64 = 0): String {
    let writer = CsvWriter()
    let sheetOpt = workbook.getSheet(sheetIndex)
    if (sheetOpt.isSome()) {
        return writer.generateContent(sheetOpt.getOrThrow())
    }
    return ""
}

/**
 * XLSX文件内容项
 */
public class XlsxFileEntry {
    public var path: String
    public var content: String
    
    public init(path: String, content: String) {
        this.path = path
        this.content = content
    }
}

/**
 * 生成完整的XLSX内容（作为文件内容列表）
 * @param workbook 工作簿
 * @return 文件路径到内容的列表
 */
public func generateXlsxContents(workbook: Workbook): ArrayList<XlsxFileEntry> {
    let writer = XlsxWriter()
    var contents = ArrayList<XlsxFileEntry>()
    
    // [Content_Types].xml
    contents.add(XlsxFileEntry("[Content_Types].xml", writer.generateContentTypes(workbook)))
    
    // _rels/.rels
    contents.add(XlsxFileEntry("_rels/.rels", writer.generateRels()))
    
    // xl/workbook.xml
    contents.add(XlsxFileEntry("xl/workbook.xml", writer.generateWorkbook(workbook)))
    
    // xl/_rels/workbook.xml.rels
    contents.add(XlsxFileEntry("xl/_rels/workbook.xml.rels", writer.generateWorkbookRels(workbook)))
    
    // xl/styles.xml
    contents.add(XlsxFileEntry("xl/styles.xml", writer.generateStyles()))
    
    // xl/worksheets/sheetN.xml
    var i: Int64 = 0
    while (i < workbook.getSheetCount()) {
        let sheetOpt = workbook.getSheet(i)
        if (sheetOpt.isSome()) {
            let sheet = sheetOpt.getOrThrow()
            contents.add(XlsxFileEntry("xl/worksheets/sheet${i + 1}.xml", writer.generateSheet(sheet)))
        }
        i += 1
    }
    
    return contents
}

/**
 * 生成单个工作表的CSV内容
 */
public func generateCsvContent(sheet: Sheet): String {
    let writer = CsvWriter()
    return writer.generateContent(sheet)
}

/**
 * 将工作簿保存为 XLSX 文件
 * @param workbook 要保存的工作簿
 * @param filePath 文件路径（应以 .xlsx 结尾）
 */
public func saveAsXlsx(workbook: Workbook, filePath: String): Unit {
    let xlsxWriter = XlsxWriter()
    let zipWriter = ZipWriter()
    
    // 添加 [Content_Types].xml
    zipWriter.addTextFile("[Content_Types].xml", xlsxWriter.generateContentTypes(workbook))
    
    // 添加 _rels/.rels
    zipWriter.addTextFile("_rels/.rels", xlsxWriter.generateRels())
    
    // 添加 xl/workbook.xml
    zipWriter.addTextFile("xl/workbook.xml", xlsxWriter.generateWorkbook(workbook))
    
    // 添加 xl/_rels/workbook.xml.rels
    zipWriter.addTextFile("xl/_rels/workbook.xml.rels", xlsxWriter.generateWorkbookRels(workbook))
    
    // 添加 xl/styles.xml
    zipWriter.addTextFile("xl/styles.xml", xlsxWriter.generateStyles())
    
    // 添加 xl/worksheets/sheetN.xml
    var i: Int64 = 0
    while (i < workbook.getSheetCount()) {
        let sheetOpt = workbook.getSheet(i)
        if (sheetOpt.isSome()) {
            let sheet = sheetOpt.getOrThrow()
            zipWriter.addTextFile("xl/worksheets/sheet${i + 1}.xml", xlsxWriter.generateSheet(sheet))
        }
        i += 1
    }
    
    // 生成 ZIP 数据并保存为 XLSX 文件
    let zipData = zipWriter.build()
    File.writeTo(Path(filePath), zipData)
}

/**
 * 将工作簿保存为 CSV 文件
 * @param workbook 要保存的工作簿
 * @param filePath 文件路径（应以 .csv 结尾）
 * @param sheetIndex 要导出的工作表索引（默认为0）
 */
public func saveAsCsv(workbook: Workbook, filePath: String, sheetIndex!: Int64 = 0): Unit {
    let csvContent = toCSV(workbook, sheetIndex: sheetIndex)
    File.writeTo(Path(filePath), csvContent.toArray())
}

/**
 * 从 XLSX 文件读取工作簿
 * @param filePath 文件路径
 * @return 解析后的工作簿
 */
public func readXlsx(filePath: String): Workbook {
    // 读取文件内容
    let fileData = File.readFrom(Path(filePath))
    return readXlsxFromBytes(fileData)
}

/**
 * 从字节数组读取 XLSX 工作簿
 * @param data XLSX 文件的字节数组
 * @return 解析后的工作簿
 */
public func readXlsxFromBytes(data: Array<UInt8>): Workbook {
    let zipReader = ZipReader()
    let entries = zipReader.readAsMap(data)
    
    let xlsxReader = XlsxReader()
    return xlsxReader.readFromEntries(entries)
}

/**
 * 从 CSV 文件读取工作簿
 * @param filePath 文件路径
 * @param sheetName 工作表名称（默认为 "Sheet1"）
 * @return 解析后的工作簿
 */
public func readCsv(filePath: String, sheetName!: String = "Sheet1"): Workbook {
    let fileData = File.readFrom(Path(filePath))
    let content = bytesToString(fileData)
    return parseCSV(content, sheetName: sheetName)
}

/**
 * 打开 Excel 文件（自动识别格式）
 * 支持 .xlsx 和 .csv 格式
 * @param filePath 文件路径
 * @return 解析后的工作簿
 */
public func openExcel(filePath: String): Workbook {
    let lowerPath = filePath.toAsciiLower()
    if (lowerPath.endsWith(".xlsx")) {
        return readXlsx(filePath)
    } else if (lowerPath.endsWith(".csv")) {
        return readCsv(filePath)
    } else {
        // 默认尝试作为 XLSX 打开
        return readXlsx(filePath)
    }
}

