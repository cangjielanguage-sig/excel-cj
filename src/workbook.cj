/*
 * Copyright (c) Huawei Technologies Co., Ltd. 2026. All rights reserved.
 * This source file is part of the Cangjie project, licensed under Apache-2.0 
 * with Runtime Library Exception.
 *
 * See https://cangjie-lang.cn/pages/LICENSE for license information.
 */
 
/**
 * 工作簿模块
 */
package excel_cj

import std.collection.HashMap

/**
 * 工作簿类
 */
public class Workbook {
    private var sheets: HashMap<Int64, Sheet>
    private var sheetNameIndex: HashMap<String, Int64>
    private var sheetCount: Int64
    public var activeSheetIndex: Int64
    public var filePath: String

    public init() {
        this.sheets = HashMap<Int64, Sheet>()
        this.sheetNameIndex = HashMap<String, Int64>()
        this.sheetCount = 0
        this.activeSheetIndex = 0
        this.filePath = ""
    }

    public func createSheet(name: String): Sheet {
        var actualName = name
        var counter = 1
        while (this.sheetNameIndex.contains(actualName)) {
            actualName = "${name}${counter}"
            counter += 1
        }
        
        let sheet = Sheet(actualName, this.sheetCount)
        this.sheets[this.sheetCount] = sheet
        this.sheetNameIndex[actualName] = this.sheetCount
        this.sheetCount += 1
        return sheet
    }

    public func getSheet(index: Int64): Option<Sheet> {
        if (index >= 0 && index < this.sheetCount && this.sheets.contains(index)) {
            return Some(this.sheets[index])
        }
        return None
    }

    public func getSheetByName(name: String): Option<Sheet> {
        if (this.sheetNameIndex.contains(name)) {
            let index = this.sheetNameIndex[name]
            return Some(this.sheets[index])
        }
        return None
    }

    public func getActiveSheet(): Option<Sheet> {
        return getSheet(this.activeSheetIndex)
    }

    public func setActiveSheet(index: Int64): Bool {
        if (index >= 0 && index < this.sheetCount) {
            this.activeSheetIndex = index
            return true
        }
        return false
    }

    public func getSheetCount(): Int64 {
        return this.sheetCount
    }

    public func renameSheet(index: Int64, newName: String): Bool {
        if (index >= 0 && index < this.sheetCount && this.sheets.contains(index)) {
            if (this.sheetNameIndex.contains(newName)) {
                return false
            }
            
            let sheet = this.sheets[index]
            this.sheetNameIndex.remove(sheet.name)
            sheet.name = newName
            this.sheetNameIndex[newName] = index
            return true
        }
        return false
    }

    public func isEmpty(): Bool {
        return this.sheetCount == 0
    }

    public func clear(): Unit {
        this.sheets.clear()
        this.sheetNameIndex.clear()
        this.sheetCount = 0
        this.activeSheetIndex = 0
        this.filePath = ""
    }

    /**
     * 遍历所有工作表
     */
    public func forEachSheet(action: (Sheet) -> Unit): Unit {
        var i: Int64 = 0
        while (i < this.sheetCount) {
            if (this.sheets.contains(i)) {
                action(this.sheets[i])
            }
            i += 1
        }
    }
}
