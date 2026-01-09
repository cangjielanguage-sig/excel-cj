/*
 * Copyright (c) Huawei Technologies Co., Ltd. 2026. All rights reserved.
 * This source file is part of the Cangjie project, licensed under Apache-2.0 
 * with Runtime Library Exception.
 *
 * See https://cangjie-lang.cn/pages/LICENSE for license information.
 */


/**
 * cj_excel 单元测试
 */
package cj_excel.test

import cj_excel.*
import std.unittest.*
import std.unittest.testmacro.*
import std.fs.*

/**
 * 单元格测试类
 */
@Test
class CellTest {
    @TestCase
    func testCellCreation() {
        let cell = Cell()
        @Assert(cell.row == 0)
        @Assert(cell.col == 0)
        @Assert(cell.value == "")
        @Assert(cell.cellType == CellType.Empty)
    }

    @TestCase
    func testCellWithValue() {
        let cell = Cell(1, 2, "Hello")
        @Assert(cell.row == 1)
        @Assert(cell.col == 2)
        @Assert(cell.value == "Hello")
        @Assert(cell.cellType == CellType.StringType)
    }

    @TestCase
    func testSetString() {
        let cell = Cell()
        cell.setString("Test Value")
        @Assert(cell.getString() == "Test Value")
        @Assert(cell.cellType == CellType.StringType)
    }

    @TestCase
    func testSetNumber() {
        let cell = Cell()
        cell.setNumber(3.14)
        @Assert(cell.cellType == CellType.NumberType)
    }

    @TestCase
    func testSetInt() {
        let cell = Cell()
        cell.setInt(42)
        @Assert(cell.getInt() == 42)
        @Assert(cell.cellType == CellType.NumberType)
    }

    @TestCase
    func testSetBool() {
        let cell = Cell()
        cell.setBool(true)
        @Assert(cell.getBool() == true)
        @Assert(cell.cellType == CellType.BoolType)
        
        cell.setBool(false)
        @Assert(cell.getBool() == false)
    }

    @TestCase
    func testColumnConversion() {
        @Assert(Cell.columnIndexToName(0) == "A")
        @Assert(Cell.columnNameToIndex("A") == 0)
        @Assert(Cell.columnIndexToName(25) == "Z")
        @Assert(Cell.columnNameToIndex("Z") == 25)
        @Assert(Cell.columnIndexToName(26) == "AA")
        @Assert(Cell.columnNameToIndex("AA") == 26)
    }

    @TestCase
    func testGetCoordinate() {
        let cell = Cell(0, 0, "Test")
        @Assert(cell.getCoordinate() == "A1")
        
        let cell2 = Cell(9, 2, "Test")
        @Assert(cell2.getCoordinate() == "C10")
    }

    @TestCase
    func testIsEmpty() {
        let cell1 = Cell()
        @Assert(cell1.isEmpty() == true)
        
        let cell2 = Cell(0, 0, "Value")
        @Assert(cell2.isEmpty() == false)
    }
}

/**
 * 工作表测试类
 */
@Test
class SheetTest {
    @TestCase
    func testSheetCreation() {
        let sheet = Sheet("TestSheet")
        @Assert(sheet.name == "TestSheet")
        @Assert(sheet.index == 0)
        @Assert(sheet.isEmpty() == true)
    }

    @TestCase
    func testSetGetCellValue() {
        let sheet = Sheet("Test")
        sheet.setCellValue(0, 0, "A1")
        sheet.setCellValue(1, 1, "B2")
        
        @Assert(sheet.getCell(0, 0).getString() == "A1")
        @Assert(sheet.getCell(1, 1).getString() == "B2")
        @Assert(sheet.getCell(2, 2).getString() == "")
    }

    @TestCase
    func testSetCellByCoord() {
        let sheet = Sheet("Test")
        sheet.setCellValueByCoord("A1", "Hello")
        sheet.setCellValueByCoord("B2", "World")
        
        @Assert(sheet.getCell(0, 0).getString() == "Hello")
        @Assert(sheet.getCell(1, 1).getString() == "World")
    }

    @TestCase
    func testGetCellByCoord() {
        let sheet = Sheet("Test")
        sheet.setCellValue(0, 0, "Hello")
        sheet.setCellValue(1, 1, "World")
        sheet.setCellValue(2, 2, "Test")
        
        @Assert(sheet.getCellByCoord("A1").getString() == "Hello")
        @Assert(sheet.getCellByCoord("B2").getString() == "World")
        @Assert(sheet.getCellByCoord("C3").getString() == "Test")
    }

    @TestCase
    func testRowColumnCount() {
        let sheet = Sheet("Test")
        sheet.setCellValue(0, 0, "A")
        sheet.setCellValue(2, 3, "B")
        
        @Assert(sheet.getRowCount() == 3)
        @Assert(sheet.getColumnCount() == 4)
    }

    @TestCase
    func testAppendRow() {
        let sheet = Sheet("Test")
        let row1: Array<String> = ["A", "B", "C"]
        let row2: Array<String> = ["D", "E", "F"]
        
        let idx1 = sheet.appendRow(row1)
        let idx2 = sheet.appendRow(row2)
        
        @Assert(idx1 == 0)
        @Assert(idx2 == 1)
        @Assert(sheet.getCell(0, 0).getString() == "A")
        @Assert(sheet.getCell(1, 0).getString() == "D")
    }

    @TestCase
    func testClear() {
        let sheet = Sheet("Test")
        sheet.setCellValue(0, 0, "Data")
        @Assert(sheet.isEmpty() == false)
        
        sheet.clear()
        @Assert(sheet.isEmpty() == true)
        @Assert(sheet.getRowCount() == 0)
    }
}

/**
 * 工作簿测试类
 */
@Test
class WorkbookTest {
    @TestCase
    func testWorkbookCreation() {
        let workbook = Workbook()
        @Assert(workbook.isEmpty() == true)
        @Assert(workbook.getSheetCount() == 0)
    }

    @TestCase
    func testCreateSheet() {
        let workbook = Workbook()
        let sheet = workbook.createSheet("Sheet1")
        
        @Assert(sheet.name == "Sheet1")
        @Assert(workbook.getSheetCount() == 1)
        @Assert(workbook.isEmpty() == false)
    }

    @TestCase
    func testGetSheet() {
        let workbook = Workbook()
        workbook.createSheet("First")
        workbook.createSheet("Second")
        
        let sheet1 = workbook.getSheet(0)
        @Assert(sheet1.isSome())
        @Assert(sheet1.getOrThrow().name == "First")
        
        let sheet2 = workbook.getSheetByName("Second")
        @Assert(sheet2.isSome())
        @Assert(sheet2.getOrThrow().name == "Second")
        
        let sheet3 = workbook.getSheet(99)
        @Assert(sheet3.isNone())
    }

    @TestCase
    func testRenameSheet() {
        let workbook = Workbook()
        workbook.createSheet("OldName")
        
        let result = workbook.renameSheet(0, "NewName")
        @Assert(result == true)
        @Assert(workbook.getSheet(0).getOrThrow().name == "NewName")
    }

    @TestCase
    func testActiveSheet() {
        let workbook = Workbook()
        workbook.createSheet("Sheet1")
        workbook.createSheet("Sheet2")
        
        @Assert(workbook.activeSheetIndex == 0)
        
        workbook.setActiveSheet(1)
        @Assert(workbook.activeSheetIndex == 1)
        
        let activeSheet = workbook.getActiveSheet()
        @Assert(activeSheet.isSome())
        @Assert(activeSheet.getOrThrow().name == "Sheet2")
    }
}

/**
 * CSV配置测试类
 */
@Test
class CsvConfigTest {
    @TestCase
    func testDefaultConfig() {
        let config = CsvConfig()
        @Assert(config.delimiter == r',')
        @Assert(config.quoteChar == r'"')
        @Assert(config.hasHeader == true)
    }

    @TestCase
    func testChainConfig() {
        let config = CsvConfig()
            .withDelimiter(r';')
            .withQuoteChar(r'\'')
            .withHeader(false)
        
        @Assert(config.delimiter == r';')
        @Assert(config.quoteChar == r'\'')
        @Assert(config.hasHeader == false)
    }
}

/**
 * CSV读写测试类
 */
@Test
class CsvReadWriteTest {
    @TestCase
    func testCsvContentGeneration() {
        let sheet = Sheet("Test")
        sheet.setCellValue(0, 0, "A")
        sheet.setCellValue(0, 1, "B")
        sheet.setCellValue(1, 0, "C")
        sheet.setCellValue(1, 1, "D")
        
        let writer = CsvWriter()
        let content = writer.generateContent(sheet)
        
        @Assert(content.contains("A"))
        @Assert(content.contains("B"))
        @Assert(content.contains("C"))
        @Assert(content.contains("D"))
    }

    @TestCase
    func testCsvParse() {
        let csvContent = "Name,Age\nAlice,25\nBob,30"
        
        let reader = CsvReader()
        let workbook = reader.parseContent(csvContent, "Test")
        
        let sheetOpt = workbook.getSheet(0)
        @Assert(sheetOpt.isSome())
        let sheet = sheetOpt.getOrThrow()
        @Assert(sheet.getRowCount() == 3)
        @Assert(sheet.getCell(0, 0).getString() == "Name")
        @Assert(sheet.getCell(1, 0).getString() == "Alice")
    }
}

/**
 * XLSX生成测试类
 */
@Test
class XlsxGenerationTest {
    @TestCase
    func testContentTypesGeneration() {
        let workbook = Workbook()
        workbook.createSheet("Sheet1")
        workbook.createSheet("Sheet2")
        
        let writer = XlsxWriter()
        let content = writer.generateContentTypes(workbook)
        
        // 检查XML结构和内容类型定义
        @Assert(content.contains("<Types"))
        @Assert(content.contains("sheet1.xml"))
        @Assert(content.contains("sheet2.xml"))
    }

    @TestCase
    func testWorkbookXmlGeneration() {
        let workbook = Workbook()
        workbook.createSheet("MySheet")
        
        let writer = XlsxWriter()
        let content = writer.generateWorkbook(workbook)
        
        @Assert(content.contains("MySheet"))
        @Assert(content.contains("<sheets>"))
    }

    @TestCase
    func testSheetXmlGeneration() {
        let sheet = Sheet("Test")
        sheet.setCellValue(0, 0, "Hello")
        sheet.setCellValue(0, 1, "123")
        
        let writer = XlsxWriter()
        let content = writer.generateSheet(sheet)
        
        @Assert(content.contains("<sheetData>"))
        @Assert(content.contains("A1"))
    }
}

/**
 * 便捷函数测试类
 */
@Test
class HelperFunctionTest {
    @TestCase
    func testCreateWorkbookFromArray() {
        let data: Array<Array<String>> = [
            ["A", "B", "C"],
            ["1", "2", "3"],
            ["4", "5", "6"]
        ]
        
        let workbook = createWorkbookFromArray(data)
        @Assert(workbook.getSheetCount() == 1)
        
        let sheetOpt = workbook.getSheet(0)
        @Assert(sheetOpt.isSome())
        let sheet = sheetOpt.getOrThrow()
        @Assert(sheet.getCell(0, 0).getString() == "A")
        @Assert(sheet.getCell(2, 2).getString() == "6")
    }

    @TestCase
    func testCreateEmptyWorkbook() {
        let sheetNames: Array<String> = ["Sheet1", "Sheet2", "Sheet3"]
        let workbook = createEmptyWorkbook(sheetNames: sheetNames)
        @Assert(workbook.getSheetCount() == 3)
    }

    @TestCase
    func testParseAndExportCSV() {
        let csvContent = "Name,Value\nTest,100"
        
        let workbook = parseCSV(csvContent)
        @Assert(workbook.getSheetCount() == 1)
        
        let exported = toCSV(workbook)
        @Assert(exported.contains("Name"))
        @Assert(exported.contains("Value"))
        @Assert(exported.contains("Test"))
        @Assert(exported.contains("100"))
    }

    @TestCase
    func testVersion() {
        @Assert(VERSION == "1.0.0")
        @Assert(NAME == "cj_excel")
    }
}

/**
 * CSV文件生成测试类
 */
@Test
class CsvFileGenerationTest {
    @TestCase
    func testGenerateCsvContentWithData() {
        // 创建包含数据的工作簿
        let workbook = Workbook()
        let sheet = workbook.createSheet("TestSheet")
        
        // 添加表头
        sheet.setCellValue(0, 0, "姓名")
        sheet.setCellValue(0, 1, "年龄")
        sheet.setCellValue(0, 2, "城市")
        
        // 添加数据行
        sheet.setCellValue(1, 0, "张三")
        sheet.setCellValue(1, 1, "25")
        sheet.setCellValue(1, 2, "北京")
        
        sheet.setCellValue(2, 0, "李四")
        sheet.setCellValue(2, 1, "30")
        sheet.setCellValue(2, 2, "上海")
        
        // 生成CSV内容
        let csvContent = generateCsvContent(sheet)
        
        // 验证内容
        @Assert(csvContent.contains("姓名"))
        @Assert(csvContent.contains("年龄"))
        @Assert(csvContent.contains("城市"))
        @Assert(csvContent.contains("张三"))
        @Assert(csvContent.contains("25"))
        @Assert(csvContent.contains("北京"))
        @Assert(csvContent.contains("李四"))
        @Assert(csvContent.contains("30"))
        @Assert(csvContent.contains("上海"))
    }

    @TestCase
    func testGenerateCsvWithSpecialCharacters() {
        // 测试包含特殊字符的CSV生成
        let workbook = Workbook()
        let sheet = workbook.createSheet("Special")
        
        // 包含逗号的内容
        sheet.setCellValue(0, 0, "Hello, World")
        // 包含引号的内容
        sheet.setCellValue(0, 1, "Say \"Hi\"")
        // 包含换行的内容
        sheet.setCellValue(0, 2, "Line1\nLine2")
        
        let csvContent = generateCsvContent(sheet)
        
        // 验证特殊字符被正确处理（使用引号包裹）
        @Assert(csvContent.contains("\""))
    }

    @TestCase
    func testCsvRoundTrip() {
        // 测试CSV生成和解析的往返一致性
        let originalData = "Name,Score\nAlice,95\nBob,87"
        
        // 解析CSV
        let workbook = parseCSV(originalData, sheetName: "Scores")
        
        // 重新生成CSV
        let regenerated = toCSV(workbook)
        
        // 验证关键数据保留
        @Assert(regenerated.contains("Name"))
        @Assert(regenerated.contains("Score"))
        @Assert(regenerated.contains("Alice"))
        @Assert(regenerated.contains("95"))
        @Assert(regenerated.contains("Bob"))
        @Assert(regenerated.contains("87"))
    }
}

/**
 * XLSX文件生成测试类
 */
@Test
class XlsxFileGenerationTest {
    @TestCase
    func testGenerateXlsxContents() {
        // 创建包含数据的工作簿
        let workbook = Workbook()
        let sheet1 = workbook.createSheet("Sheet1")
        sheet1.setCellValue(0, 0, "Header A")
        sheet1.setCellValue(0, 1, "Header B")
        sheet1.setCellValue(1, 0, "Data 1")
        sheet1.setCellValue(1, 1, "Data 2")
        
        let sheet2 = workbook.createSheet("Sheet2")
        sheet2.setCellValue(0, 0, "Another Sheet")
        
        // 生成XLSX内容
        let contents = generateXlsxContents(workbook)
        
        // 验证生成了所需的文件
        @Assert(contents.size >= 6)  // 至少包含6个文件
        
        // 检查是否包含必要的文件
        var hasContentTypes = false
        var hasRels = false
        var hasWorkbook = false
        var hasStyles = false
        var hasSheet1 = false
        var hasSheet2 = false
        
        for (entry in contents) {
            if (entry.path == "[Content_Types].xml") {
                hasContentTypes = true
                @Assert(entry.content.contains("<Types"))
            }
            if (entry.path == "_rels/.rels") {
                hasRels = true
                @Assert(entry.content.contains("<Relationships"))
            }
            if (entry.path == "xl/workbook.xml") {
                hasWorkbook = true
                @Assert(entry.content.contains("Sheet1"))
                @Assert(entry.content.contains("Sheet2"))
            }
            if (entry.path == "xl/styles.xml") {
                hasStyles = true
                @Assert(entry.content.contains("<styleSheet"))
            }
            if (entry.path == "xl/worksheets/sheet1.xml") {
                hasSheet1 = true
                @Assert(entry.content.contains("Header A"))
            }
            if (entry.path == "xl/worksheets/sheet2.xml") {
                hasSheet2 = true
                @Assert(entry.content.contains("Another Sheet"))
            }
        }
        
        @Assert(hasContentTypes)
        @Assert(hasRels)
        @Assert(hasWorkbook)
        @Assert(hasStyles)
        @Assert(hasSheet1)
        @Assert(hasSheet2)
    }

    @TestCase
    func testGenerateXlsxWithChineseContent() {
        // 测试中文内容
        let workbook = Workbook()
        let sheet = workbook.createSheet("中文工作表")
        sheet.setCellValue(0, 0, "姓名")
        sheet.setCellValue(0, 1, "部门")
        sheet.setCellValue(1, 0, "王五")
        sheet.setCellValue(1, 1, "技术部")
        
        let contents = generateXlsxContents(workbook)
        
        // 查找工作簿XML
        for (entry in contents) {
            if (entry.path == "xl/workbook.xml") {
                @Assert(entry.content.contains("中文工作表"))
            }
            if (entry.path == "xl/worksheets/sheet1.xml") {
                @Assert(entry.content.contains("姓名"))
                @Assert(entry.content.contains("王五"))
            }
        }
    }

    @TestCase
    func testGenerateXlsxXmlStructure() {
        // 验证生成的XML结构正确
        let workbook = Workbook()
        let sheet = workbook.createSheet("Test")
        sheet.setCellValue(0, 0, "A1")
        sheet.setCellValue(0, 1, "B1")
        sheet.setCellValue(1, 0, "A2")
        
        let contents = generateXlsxContents(workbook)
        
        for (entry in contents) {
            // 验证所有XML文件都有正确的XML声明
            @Assert(entry.content.contains("<?xml"))
            
            // 验证XML结构完整（有开始和结束标签）
            if (entry.path == "xl/worksheets/sheet1.xml") {
                @Assert(entry.content.contains("<worksheet"))
                @Assert(entry.content.contains("</worksheet>"))
                @Assert(entry.content.contains("<sheetData>"))
                @Assert(entry.content.contains("</sheetData>"))
            }
        }
    }

    @TestCase
    func testXlsxFileEntryClass() {
        // 测试XlsxFileEntry类
        let entry = XlsxFileEntry("test/path.xml", "<root>content</root>")
        
        @Assert(entry.path == "test/path.xml")
        @Assert(entry.content == "<root>content</root>")
        
        // 测试修改
        entry.path = "new/path.xml"
        entry.content = "<new>data</new>"
        
        @Assert(entry.path == "new/path.xml")
        @Assert(entry.content == "<new>data</new>")
    }
}

/**
 * Demo 演示测试 - 展示库的使用方法
 */
@Test
class DemoTest {
    @TestCase
    func testCsvGenerationDemo() {
        println("\n=== CSV 内容生成演示 ===\n")
        
        // 创建工作簿和工作表
        let workbook = Workbook()
        let sheet = workbook.createSheet("员工信息")
        
        // 添加表头
        sheet.setCellValue(0, 0, "员工ID")
        sheet.setCellValue(0, 1, "姓名")
        sheet.setCellValue(0, 2, "部门")
        sheet.setCellValue(0, 3, "薪资")
        
        // 添加数据行
        sheet.setCellValue(1, 0, "E001")
        sheet.setCellValue(1, 1, "张三")
        sheet.setCellValue(1, 2, "技术部")
        sheet.setCellValue(1, 3, "15000")
        
        sheet.setCellValue(2, 0, "E002")
        sheet.setCellValue(2, 1, "李四")
        sheet.setCellValue(2, 2, "市场部")
        sheet.setCellValue(2, 3, "12000")
        
        // 生成 CSV 内容
        let csvContent = toCSV(workbook)
        
        println("生成的 CSV 内容:")
        println("========================================")
        println(csvContent)
        println("========================================")
        println("提示: 保存为 .csv 文件可用 Excel 打开\n")
        
        // 验证内容
        @Assert(csvContent.contains("员工ID"))
        @Assert(csvContent.contains("张三"))
        @Assert(csvContent.contains("15000"))
    }
    
    @TestCase
    func testXlsxGenerationDemo() {
        println("\n=== XLSX 文件结构生成演示 ===\n")
        
        // 创建包含多个工作表的工作簿
        let workbook = Workbook()
        
        // 第一个工作表 - 销售数据
        let salesSheet = workbook.createSheet("销售数据")
        salesSheet.setCellValue(0, 0, "月份")
        salesSheet.setCellValue(0, 1, "销售额")
        salesSheet.setCellValue(1, 0, "一月")
        salesSheet.setCellValue(1, 1, "100000")
        salesSheet.setCellValue(2, 0, "二月")
        salesSheet.setCellValue(2, 1, "120000")
        
        // 第二个工作表 - 产品信息
        let productSheet = workbook.createSheet("产品信息")
        productSheet.setCellValue(0, 0, "产品名称")
        productSheet.setCellValue(0, 1, "单价")
        productSheet.setCellValue(1, 0, "产品A")
        productSheet.setCellValue(1, 1, "99.99")
        
        // 生成 XLSX 内容
        let xlsxContents = generateXlsxContents(workbook)
        
        println("生成的 XLSX 文件结构 (共 ${xlsxContents.size} 个文件):")
        println("========================================")
        for (entry in xlsxContents) {
            println("📄 ${entry.path} (${entry.content.size} 字节)")
        }
        println("========================================\n")
        
        // 显示工作表XML内容预览
        for (entry in xlsxContents) {
            if (entry.path == "xl/worksheets/sheet1.xml") {
                println("销售数据工作表 XML 预览:")
                println("----------------------------------------")
                let preview = if (entry.content.size > 400) {
                    entry.content[0..400] + "..."
                } else {
                    entry.content
                }
                println(preview)
                println("----------------------------------------\n")
            }
        }
        
        // 验证
        @Assert(xlsxContents.size >= 6)
    }
}

/**
 * 实际文件生成测试 - 生成真正的XLSX和CSV文件
 * 
 * 注意: 测试会生成以下文件，测试后会自动清理
 * - test_output.xlsx
 * - test_output.csv
 */
@Test
class RealFileGenerationTest {
    @TestCase
    func testGenerateRealXlsxFile() {
        println("\n=== 生成真正的 .xlsx 文件 ===\n")
        
        // 创建工作簿
        let workbook = Workbook()
        
        // 添加工作表和数据
        let sheet = workbook.createSheet("测试数据")
        sheet.setCellValue(0, 0, "序号")
        sheet.setCellValue(0, 1, "姓名")
        sheet.setCellValue(0, 2, "分数")
        
        sheet.setCellValue(1, 0, "1")
        sheet.setCellValue(1, 1, "张三")
        sheet.setCellValue(1, 2, "95")
        
        sheet.setCellValue(2, 0, "2")
        sheet.setCellValue(2, 1, "李四")
        sheet.setCellValue(2, 2, "88")
        
        sheet.setCellValue(3, 0, "3")
        sheet.setCellValue(3, 1, "王五")
        sheet.setCellValue(3, 2, "92")
        
        // 直接保存为 .xlsx 文件
        let xlsxPath = "test_output.xlsx"
        saveAsXlsx(workbook, xlsxPath)
        
        println("✅ 已生成: ${xlsxPath}")
        println("   可以用 Excel 或 WPS 直接打开！")
        
        // 验证生成了工作簿内容
        let xlsxContents = generateXlsxContents(workbook)
        @Assert(xlsxContents.size >= 5)
        
        // 清理: 删除生成的文件
        remove(xlsxPath)
        println("🧹 已删除: ${xlsxPath}")
    }

    @TestCase
    func testSaveCsvToFile() {
        println("\n=== 保存 CSV 文件到当前目录 ===\n")
        
        // 创建工作簿
        let workbook = Workbook()
        let sheet = workbook.createSheet("销售报表")
        
        // 添加表头
        sheet.setCellValue(0, 0, "产品名称")
        sheet.setCellValue(0, 1, "单价")
        sheet.setCellValue(0, 2, "数量")
        sheet.setCellValue(0, 3, "总额")
        
        // 添加数据
        sheet.setCellValue(1, 0, "苹果")
        sheet.setCellValue(1, 1, "5.5")
        sheet.setCellValue(1, 2, "100")
        sheet.setCellValue(1, 3, "550")
        
        sheet.setCellValue(2, 0, "香蕉")
        sheet.setCellValue(2, 1, "3.0")
        sheet.setCellValue(2, 2, "200")
        sheet.setCellValue(2, 3, "600")
        
        sheet.setCellValue(3, 0, "橙子")
        sheet.setCellValue(3, 1, "4.5")
        sheet.setCellValue(3, 2, "150")
        sheet.setCellValue(3, 3, "675")
        
        // 生成 CSV 内容
        let csvContent = toCSV(workbook)
        
        // 保存到文件
        let csvPath = "test_output.csv"
        saveAsCsv(workbook, csvPath)
        
        println("✅ 已生成: ${csvPath}")
        println("\n📄 CSV 文件内容:")
        println("=====================================")
        println(csvContent)
        println("=====================================")
        
        // 验证文件内容
        @Assert(csvContent.contains("产品名称"))
        @Assert(csvContent.contains("苹果"))
        
        // 清理: 删除生成的文件
        remove(csvPath)
        println("🧹 已删除: ${csvPath}")
    }
}

/**
 * 综合文件生成测试
 */
@Test
class IntegrationFileTest {
    @TestCase
    func testCreateCompleteWorkbookAndExport() {
        // 创建一个完整的工作簿
        let data: Array<Array<String>> = [
            ["Product", "Price", "Quantity"],
            ["Apple", "1.50", "100"],
            ["Banana", "0.75", "200"],
            ["Orange", "2.00", "150"]
        ]
        
        let workbook = createWorkbookFromArray(data, sheetName: "Products")
        
        // 导出为CSV
        let csvOutput = toCSV(workbook)
        @Assert(csvOutput.contains("Product"))
        @Assert(csvOutput.contains("Price"))
        @Assert(csvOutput.contains("Apple"))
        @Assert(csvOutput.contains("1.50"))
        
        // 导出为XLSX内容
        let xlsxContents = generateXlsxContents(workbook)
        @Assert(xlsxContents.size >= 5)
        
        // 验证工作表内容在XLSX中
        for (entry in xlsxContents) {
            if (entry.path == "xl/worksheets/sheet1.xml") {
                @Assert(entry.content.contains("Product"))
                @Assert(entry.content.contains("Apple"))
            }
        }
    }

    @TestCase
    func testMultiSheetWorkbook() {
        // 创建多工作表工作簿
        let workbook = Workbook()
        
        // 第一个工作表 - 销售数据
        let salesSheet = workbook.createSheet("Sales")
        salesSheet.setCellValue(0, 0, "Month")
        salesSheet.setCellValue(0, 1, "Revenue")
        salesSheet.setCellValue(1, 0, "Jan")
        salesSheet.setCellValue(1, 1, "10000")
        
        // 第二个工作表 - 库存数据
        let inventorySheet = workbook.createSheet("Inventory")
        inventorySheet.setCellValue(0, 0, "Item")
        inventorySheet.setCellValue(0, 1, "Stock")
        inventorySheet.setCellValue(1, 0, "Widget")
        inventorySheet.setCellValue(1, 1, "500")
        
        // 验证工作表数量
        @Assert(workbook.getSheetCount() == 2)
        
        // 生成XLSX内容
        let xlsxContents = generateXlsxContents(workbook)
        
        // 验证两个工作表都被生成
        var foundSheet1 = false
        var foundSheet2 = false
        
        for (entry in xlsxContents) {
            if (entry.path == "xl/worksheets/sheet1.xml") {
                foundSheet1 = true
                @Assert(entry.content.contains("Month"))
            }
            if (entry.path == "xl/worksheets/sheet2.xml") {
                foundSheet2 = true
                @Assert(entry.content.contains("Item"))
            }
        }
        
        @Assert(foundSheet1)
        @Assert(foundSheet2)
    }
}

/**
 * XLSX 读取测试类
 */
@Test
class XlsxReadTest {
    @TestCase
    func testReadWriteRoundTrip() {
        println("\n=== XLSX 读写往返测试 ===\n")
        
        // 1. 创建工作簿并写入数据
        let originalWorkbook = Workbook()
        let sheet = originalWorkbook.createSheet("测试数据")
        
        sheet.setCellValue(0, 0, "姓名")
        sheet.setCellValue(0, 1, "年龄")
        sheet.setCellValue(0, 2, "城市")
        
        sheet.setCellValue(1, 0, "张三")
        sheet.setCellValue(1, 1, "25")
        sheet.setCellValue(1, 2, "北京")
        
        sheet.setCellValue(2, 0, "李四")
        sheet.setCellValue(2, 1, "30")
        sheet.setCellValue(2, 2, "上海")
        
        // 2. 保存为 XLSX 文件
        let testFilePath = "test_read_write.xlsx"
        saveAsXlsx(originalWorkbook, testFilePath)
        println("✅ 已保存: ${testFilePath}")
        
        // 3. 重新读取文件
        let loadedWorkbook = readXlsx(testFilePath)
        println("✅ 已读取: ${testFilePath}")
        
        // 4. 验证数据
        @Assert(loadedWorkbook.getSheetCount() >= 1)
        
        let loadedSheetOpt = loadedWorkbook.getSheet(0)
        @Assert(loadedSheetOpt.isSome())
        let loadedSheet = loadedSheetOpt.getOrThrow()
        
        // 验证单元格数据
        @Assert(loadedSheet.getCell(0, 0).getString() == "姓名")
        @Assert(loadedSheet.getCell(0, 1).getString() == "年龄")
        @Assert(loadedSheet.getCell(0, 2).getString() == "城市")
        @Assert(loadedSheet.getCell(1, 0).getString() == "张三")
        @Assert(loadedSheet.getCell(1, 1).getString() == "25")
        @Assert(loadedSheet.getCell(1, 2).getString() == "北京")
        @Assert(loadedSheet.getCell(2, 0).getString() == "李四")
        @Assert(loadedSheet.getCell(2, 1).getString() == "30")
        @Assert(loadedSheet.getCell(2, 2).getString() == "上海")
        
        println("✅ 数据验证通过")
        
        // 5. 打印读取的数据
        println("\n📄 读取的数据:")
        println("=====================================")
        var row: Int64 = 0
        while (row < loadedSheet.getRowCount()) {
            var line = ""
            var col: Int64 = 0
            while (col < loadedSheet.getColumnCount()) {
                if (col > 0) {
                    line += "\t"
                }
                line += loadedSheet.getCell(row, col).getString()
                col += 1
            }
            println(line)
            row += 1
        }
        println("=====================================")
        
        // 6. 清理测试文件
        remove(testFilePath)
        println("🧹 已删除: ${testFilePath}")
    }
    
    @TestCase
    func testReadMultiSheetWorkbook() {
        println("\n=== 多工作表 XLSX 读取测试 ===\n")
        
        // 1. 创建多工作表工作簿
        let originalWorkbook = Workbook()
        
        let sheet1 = originalWorkbook.createSheet("销售数据")
        sheet1.setCellValue(0, 0, "月份")
        sheet1.setCellValue(0, 1, "销售额")
        sheet1.setCellValue(1, 0, "一月")
        sheet1.setCellValue(1, 1, "10000")
        
        let sheet2 = originalWorkbook.createSheet("员工信息")
        sheet2.setCellValue(0, 0, "工号")
        sheet2.setCellValue(0, 1, "姓名")
        sheet2.setCellValue(1, 0, "E001")
        sheet2.setCellValue(1, 1, "王五")
        
        // 2. 保存文件
        let testFilePath = "test_multi_sheet.xlsx"
        saveAsXlsx(originalWorkbook, testFilePath)
        println("✅ 已保存多工作表文件: ${testFilePath}")
        
        // 3. 读取文件
        let loadedWorkbook = readXlsx(testFilePath)
        println("✅ 已读取: ${testFilePath}")
        
        // 4. 验证工作表数量
        @Assert(loadedWorkbook.getSheetCount() >= 2)
        println("✅ 工作表数量: ${loadedWorkbook.getSheetCount()}")
        
        // 5. 验证第一个工作表数据
        let loadedSheet1 = loadedWorkbook.getSheet(0).getOrThrow()
        @Assert(loadedSheet1.getCell(0, 0).getString() == "月份")
        @Assert(loadedSheet1.getCell(1, 0).getString() == "一月")
        @Assert(loadedSheet1.getCell(1, 1).getString() == "10000")
        println("✅ 工作表1 数据验证通过")
        
        // 6. 验证第二个工作表数据
        let loadedSheet2 = loadedWorkbook.getSheet(1).getOrThrow()
        @Assert(loadedSheet2.getCell(0, 0).getString() == "工号")
        @Assert(loadedSheet2.getCell(1, 0).getString() == "E001")
        @Assert(loadedSheet2.getCell(1, 1).getString() == "王五")
        println("✅ 工作表2 数据验证通过")
        
        // 7. 清理测试文件
        remove(testFilePath)
        println("🧹 已删除: ${testFilePath}")
    }
    
    @TestCase
    func testOpenExcelFunction() {
        println("\n=== openExcel 通用函数测试 ===\n")
        
        // 测试 XLSX 格式
        let workbook = Workbook()
        let sheet = workbook.createSheet("Test")
        sheet.setCellValue(0, 0, "Hello")
        sheet.setCellValue(0, 1, "World")
        
        let xlsxPath = "test_open.xlsx"
        saveAsXlsx(workbook, xlsxPath)
        
        let loadedXlsx = openExcel(xlsxPath)
        @Assert(loadedXlsx.getSheetCount() >= 1)
        @Assert(loadedXlsx.getSheet(0).getOrThrow().getCell(0, 0).getString() == "Hello")
        println("✅ openExcel XLSX 测试通过")
        
        // 测试 CSV 格式
        let csvPath = "test_open.csv"
        saveAsCsv(workbook, csvPath)
        
        let loadedCsv = openExcel(csvPath)
        @Assert(loadedCsv.getSheetCount() >= 1)
        @Assert(loadedCsv.getSheet(0).getOrThrow().getCell(0, 0).getString() == "Hello")
        println("✅ openExcel CSV 测试通过")
        
        // 清理
        remove(xlsxPath)
        remove(csvPath)
        println("🧹 已清理测试文件")
    }
}

/**
 * ZipReader 测试类
 */
@Test
class ZipReaderTest {
    @TestCase
    func testZipReadWrite() {
        println("\n=== ZIP 读写测试 ===\n")
        
        // 1. 创建 ZIP 文件
        let writer = ZipWriter()
        writer.addTextFile("test.txt", "Hello, World!")
        writer.addTextFile("folder/data.xml", "<root><item>测试</item></root>")
        
        let zipData = writer.build()
        println("✅ 已创建 ZIP 数据: ${zipData.size} 字节")
        
        // 2. 读取 ZIP 文件
        let reader = ZipReader()
        let entries = reader.read(zipData)
        
        println("✅ 已解析 ${entries.size} 个文件条目")
        
        // 3. 验证内容
        @Assert(entries.size == 2)
        
        var foundTxt = false
        var foundXml = false
        
        for (entry in entries) {
            println("  - ${entry.name}: ${entry.data.size} 字节")
            if (entry.name == "test.txt") {
                foundTxt = true
                @Assert(entry.getDataAsString() == "Hello, World!")
            }
            if (entry.name == "folder/data.xml") {
                foundXml = true
                @Assert(entry.getDataAsString().contains("测试"))
            }
        }
        
        @Assert(foundTxt)
        @Assert(foundXml)
        println("✅ ZIP 读写测试通过")
    }
}
