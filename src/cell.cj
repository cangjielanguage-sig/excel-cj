/*
 * Copyright (c) Huawei Technologies Co., Ltd. 2026. All rights reserved.
 * This source file is part of the Cangjie project, licensed under Apache-2.0 
 * with Runtime Library Exception.
 *
 * See https://cangjie-lang.cn/pages/LICENSE for license information.
 */
 
/**
 * 单元格模块
 * 定义Excel单元格的数据结构和相关操作
 */
package excel_cj

/**
 * 单元格值类型枚举
 */
public enum CellType <: Equatable<CellType> {
    | Empty       // 空单元格
    | StringType  // 字符串类型
    | NumberType  // 数字类型
    | BoolType    // 布尔类型

    public operator func ==(other: CellType): Bool {
        match ((this, other)) {
            case (Empty, Empty) => true
            case (StringType, StringType) => true
            case (NumberType, NumberType) => true
            case (BoolType, BoolType) => true
            case _ => false
        }
    }

    public operator func !=(other: CellType): Bool {
        return !(this == other)
    }
}

/**
 * 单元格类
 */
public class Cell {
    public var row: Int64
    public var col: Int64
    public var value: String
    public var cellType: CellType

    public init() {
        this.row = 0
        this.col = 0
        this.value = ""
        this.cellType = CellType.Empty
    }

    public init(row: Int64, col: Int64, value: String) {
        this.row = row
        this.col = col
        this.value = value
        if (value.isEmpty()) {
            this.cellType = CellType.Empty
        } else {
            this.cellType = CellType.StringType
        }
    }

    public init(row: Int64, col: Int64, value: String, cellType: CellType) {
        this.row = row
        this.col = col
        this.value = value
        this.cellType = cellType
    }

    public func setString(str: String): Unit {
        this.value = str
        this.cellType = CellType.StringType
    }

    public func setNumber(num: Float64): Unit {
        this.value = num.toString()
        this.cellType = CellType.NumberType
    }

    public func setInt(num: Int64): Unit {
        this.value = num.toString()
        this.cellType = CellType.NumberType
    }

    public func setBool(b: Bool): Unit {
        this.value = if (b) { "TRUE" } else { "FALSE" }
        this.cellType = CellType.BoolType
    }

    public func getString(): String {
        return this.value
    }

    public func getInt(): Int64 {
        var result: Int64 = 0
        var negative = false
        var started = false
        
        for (ch in this.value.runes()) {
            let code = UInt32(ch)
            if (code == 45 && !started) {  // '-'
                negative = true
                started = true
            } else if (code >= 48 && code <= 57) {  // '0'-'9'
                result = result * 10 + Int64(code - 48)
                started = true
            }
        }
        
        return if (negative) { -result } else { result }
    }

    public func getBool(): Bool {
        let upper = this.value.toAsciiUpper()
        return upper == "TRUE" || upper == "1" || upper == "YES"
    }

    public func isEmpty(): Bool {
        return this.cellType == CellType.Empty || this.value.isEmpty()
    }

    /**
     * 将列索引转换为Excel列名
     */
    public static func columnIndexToName(colIndex: Int64): String {
        var result = ""
        var index = colIndex
        while (true) {
            let remainder = index % 26
            let charCode: UInt32 = UInt32(65 + remainder)
            result = Rune(charCode).toString() + result
            index = index / 26 - 1
            if (index < 0) {
                break
            }
        }
        return result
    }

    /**
     * 将Excel列名转换为列索引
     */
    public static func columnNameToIndex(colName: String): Int64 {
        var result: Int64 = 0
        let upper = colName.toAsciiUpper()
        for (rune in upper.runes()) {
            let charValue = Int64(UInt32(rune)) - 65
            result = result * 26 + charValue + 1
        }
        return result - 1
    }

    /**
     * 获取单元格的Excel坐标
     */
    public func getCoordinate(): String {
        let colName = Cell.columnIndexToName(this.col)
        return colName + (this.row + 1).toString()
    }
}
