/*
 * Copyright (c) Huawei Technologies Co., Ltd. 2026. All rights reserved.
 * This source file is part of the Cangjie project, licensed under Apache-2.0 
 * with Runtime Library Exception.
 *
 * See https://cangjie-lang.cn/pages/LICENSE for license information.
 */
 
/**
 * ZIP 文件格式读取器
 * 实现 ZIP 文件格式的读取解析
 * 
 * ZIP 文件格式参考: https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT
 */
package cj_excel

import std.collection.ArrayList
import std.collection.HashMap

/**
 * ZIP 读取条目
 */
public class ZipReadEntry {
    public var name: String           // 文件名（包含路径）
    public var data: Array<UInt8>     // 文件内容
    public var compressedSize: UInt32 = 0
    public var uncompressedSize: UInt32 = 0
    public var compressionMethod: UInt16 = 0
    
    public init(name: String, data: Array<UInt8>) {
        this.name = name
        this.data = data
    }
    
    /**
     * 将数据转换为字符串（UTF-8）
     */
    public func getDataAsString(): String {
        return bytesToString(this.data)
    }
}

/**
 * 将字节数组转换为 UTF-8 字符串
 */
func bytesToString(bytes: Array<UInt8>): String {
    var result = ""
    var i: Int64 = 0
    let size = Int64(bytes.size)
    
    while (i < size) {
        let b = bytes[i]
        
        if (b < 0x80) {
            // ASCII 字符
            result += Rune(UInt32(b)).toString()
            i += 1
        } else if ((b & 0xE0) == 0xC0 && i + 1 < size) {
            // 2字节 UTF-8
            let code = ((UInt32(b) & 0x1F) << 6) | (UInt32(bytes[i + 1]) & 0x3F)
            result += Rune(code).toString()
            i += 2
        } else if ((b & 0xF0) == 0xE0 && i + 2 < size) {
            // 3字节 UTF-8
            let code = ((UInt32(b) & 0x0F) << 12) | 
                       ((UInt32(bytes[i + 1]) & 0x3F) << 6) | 
                       (UInt32(bytes[i + 2]) & 0x3F)
            result += Rune(code).toString()
            i += 3
        } else if ((b & 0xF8) == 0xF0 && i + 3 < size) {
            // 4字节 UTF-8
            let code = ((UInt32(b) & 0x07) << 18) | 
                       ((UInt32(bytes[i + 1]) & 0x3F) << 12) | 
                       ((UInt32(bytes[i + 2]) & 0x3F) << 6) | 
                       (UInt32(bytes[i + 3]) & 0x3F)
            result += Rune(code).toString()
            i += 4
        } else {
            // 无效 UTF-8，跳过
            i += 1
        }
    }
    
    return result
}

/**
 * ZIP 文件读取器
 * 
 * 使用示例:
 * ```
 * let reader = ZipReader()
 * let entries = reader.read(zipData)
 * for (entry in entries) {
 *     println("文件: ${entry.name}")
 *     println("内容: ${entry.getDataAsString()}")
 * }
 * ```
 */
public class ZipReader {
    
    public init() {}
    
    /**
     * 读取 ZIP 文件数据
     * @param data ZIP 文件的字节数组
     * @return 解析出的所有文件条目
     */
    public func read(data: Array<UInt8>): ArrayList<ZipReadEntry> {
        var entries = ArrayList<ZipReadEntry>()
        let size = Int64(data.size)
        var offset: Int64 = 0
        
        // 遍历所有本地文件头
        while (offset + 4 <= size) {
            // 检查本地文件头签名 (0x04034b50)
            let signature = readUInt32(data, offset)
            if (signature != 0x04034b50) {
                break  // 不是本地文件头，可能是中央目录
            }
            
            // 解析本地文件头
            let compressionMethod = readUInt16(data, offset + 8)
            let compressedSize = readUInt32(data, offset + 18)
            let uncompressedSize = readUInt32(data, offset + 22)
            let fileNameLength = readUInt16(data, offset + 26)
            let extraFieldLength = readUInt16(data, offset + 28)
            
            // 读取文件名
            let fileNameStart = offset + 30
            let fileNameEnd = fileNameStart + Int64(fileNameLength)
            var fileNameBytes = ArrayList<UInt8>()
            var idx = fileNameStart
            while (idx < fileNameEnd && idx < size) {
                fileNameBytes.add(data[idx])
                idx += 1
            }
            let fileName = bytesToString(arrayListToArrayUInt8(fileNameBytes))
            
            // 计算文件数据的起始位置
            let dataStart = fileNameEnd + Int64(extraFieldLength)
            let dataEnd = dataStart + Int64(compressedSize)
            
            // 读取文件数据
            var fileData = ArrayList<UInt8>()
            idx = dataStart
            while (idx < dataEnd && idx < size) {
                fileData.add(data[idx])
                idx += 1
            }
            
            // 创建条目（目前只支持 STORE 方法，即未压缩）
            if (compressionMethod == 0) {
                let entry = ZipReadEntry(fileName, arrayListToArrayUInt8(fileData))
                entry.compressionMethod = compressionMethod
                entry.compressedSize = compressedSize
                entry.uncompressedSize = uncompressedSize
                entries.add(entry)
            }
            
            // 移动到下一个条目
            offset = dataEnd
        }
        
        return entries
    }
    
    /**
     * 将 ZIP 条目转换为 HashMap，方便按名称查找
     */
    public func readAsMap(data: Array<UInt8>): HashMap<String, ZipReadEntry> {
        let entries = read(data)
        var map = HashMap<String, ZipReadEntry>()
        for (entry in entries) {
            map[entry.name] = entry
        }
        return map
    }
    
    /**
     * 读取 UInt16（小端序）
     */
    private func readUInt16(data: Array<UInt8>, offset: Int64): UInt16 {
        if (offset + 2 > Int64(data.size)) {
            return 0
        }
        return UInt16(data[offset]) | (UInt16(data[offset + 1]) << 8)
    }
    
    /**
     * 读取 UInt32（小端序）
     */
    private func readUInt32(data: Array<UInt8>, offset: Int64): UInt32 {
        if (offset + 4 > Int64(data.size)) {
            return 0
        }
        return UInt32(data[offset]) | 
               (UInt32(data[offset + 1]) << 8) | 
               (UInt32(data[offset + 2]) << 16) | 
               (UInt32(data[offset + 3]) << 24)
    }
}

/**
 * 将 ArrayList<UInt8> 转换为 Array<UInt8>
 */
func arrayListToArrayUInt8(list: ArrayList<UInt8>): Array<UInt8> {
    var arr = Array<UInt8>(list.size, repeat: UInt8(0))
    var i: Int64 = 0
    for (b in list) {
        arr[i] = b
        i += 1
    }
    return arr
}

