
/*
 * Copyright (c) Huawei Technologies Co., Ltd. 2026. All rights reserved.
 * This source file is part of the Cangjie project, licensed under Apache-2.0 
 * with Runtime Library Exception.
 *
 * See https://cangjie-lang.cn/pages/LICENSE for license information.
 */
 
/**
 * 工作表模块
 */
package excel_cj

import std.collection.HashMap

/**
 * 工作表类
 */
public class Sheet {
    public var name: String
    public var index: Int64
    private var cells: HashMap<String, Cell>
    private var maxRow: Int64
    private var maxCol: Int64

    public init(name: String) {
        this.name = name
        this.index = 0
        this.cells = HashMap<String, Cell>()
        this.maxRow = 0
        this.maxCol = 0
    }

    public init(name: String, index: Int64) {
        this.name = name
        this.index = index
        this.cells = HashMap<String, Cell>()
        this.maxRow = 0
        this.maxCol = 0
    }

    private func cellKey(row: Int64, col: Int64): String {
        return "${row},${col}"
    }

    public func getCell(row: Int64, col: Int64): Cell {
        let key = cellKey(row, col)
        if (this.cells.contains(key)) {
            return this.cells[key]
        }
        return Cell(row, col, "")
    }

    public func setCell(row: Int64, col: Int64, cell: Cell): Unit {
        let key = cellKey(row, col)
        var newCell = cell
        newCell.row = row
        newCell.col = col
        this.cells[key] = newCell
        updateMaxBounds(row, col)
    }

    public func setCellValue(row: Int64, col: Int64, value: String): Unit {
        let cell = Cell(row, col, value)
        setCell(row, col, cell)
    }

    public func setCellValueByCoord(coordinate: String, value: String): Unit {
        let (row, col) = parseCoordinate(coordinate)
        setCellValue(row, col, value)
    }

    public func getCellByCoord(coordinate: String): Cell {
        let (row, col) = parseCoordinate(coordinate)
        return getCell(row, col)
    }

    private func parseCoordinate(coordinate: String): (Int64, Int64) {
        var colPart = ""
        var rowPart = ""
        
        for (rune in coordinate.runes()) {
            let code = UInt32(rune)
            if ((code >= 65 && code <= 90) || (code >= 97 && code <= 122)) {
                colPart += rune.toString()
            } else if (code >= 48 && code <= 57) {
                rowPart += rune.toString()
            }
        }
        
        let col = Cell.columnNameToIndex(colPart)
        var row: Int64 = 0
        if (!rowPart.isEmpty()) {
            // 手动解析数字
            for (ch in rowPart.runes()) {
                let code = UInt32(ch)
                if (code >= 48 && code <= 57) {
                    row = row * 10 + Int64(code - 48)
                }
            }
            row = row - 1
        }
        return (row, col)
    }

    private func updateMaxBounds(row: Int64, col: Int64): Unit {
        if (row >= this.maxRow) {
            this.maxRow = row + 1
        }
        if (col >= this.maxCol) {
            this.maxCol = col + 1
        }
    }

    public func getRowCount(): Int64 {
        return this.maxRow
    }

    public func getColumnCount(): Int64 {
        return this.maxCol
    }

    public func setRow(row: Int64, values: Array<String>): Unit {
        var col: Int64 = 0
        while (col < Int64(values.size)) {
            setCellValue(row, col, values[col])
            col += 1
        }
    }

    public func appendRow(values: Array<String>): Int64 {
        let newRow = this.maxRow
        setRow(newRow, values)
        return newRow
    }

    public func clear(): Unit {
        this.cells.clear()
        this.maxRow = 0
        this.maxCol = 0
    }

    public func isEmpty(): Bool {
        return this.cells.isEmpty()
    }

    /**
     * 迭代所有单元格
     */
    public func forEachCell(action: (Cell) -> Unit): Unit {
        for ((_, cell) in this.cells) {
            action(cell)
        }
    }
}
