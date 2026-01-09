/*
 * Copyright (c) Huawei Technologies Co., Ltd. 2026. All rights reserved.
 * This source file is part of the Cangjie project, licensed under Apache-2.0 
 * with Runtime Library Exception.
 *
 * See https://cangjie-lang.cn/pages/LICENSE for license information.
 */
 
/**
 * ZIP 文件格式生成器
 * 实现 ZIP 文件格式的创建，使用 STORE 方法（不压缩）
 * 
 * ZIP 文件格式参考: https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT
 */
package cj_excel

import std.collection.ArrayList

/**
 * ZIP 文件条目
 */
public class ZipEntry {
    public var name: String          // 文件名（包含路径）
    public var data: Array<UInt8>    // 文件内容
    public var crc32: UInt32 = 0     // CRC32 校验值
    public var offset: UInt32 = 0    // 在 ZIP 文件中的偏移量
    
    public init(name: String, data: Array<UInt8>) {
        this.name = name
        this.data = data
    }
}

/**
 * ZIP 文件生成器
 * 
 * 使用示例:
 * ```
 * let writer = ZipWriter()
 * writer.addTextFile("[Content_Types].xml", contentTypesXml)
 * writer.addTextFile("xl/workbook.xml", workbookXml)
 * let zipData = writer.build()
 * File.writeTo(Path("output.xlsx"), zipData)
 * ```
 */
public class ZipWriter {
    private var entries: ArrayList<ZipEntry> = ArrayList<ZipEntry>()
    
    public init() {}
    
    /**
     * 添加文件到 ZIP 包
     * @param name 文件名（包含路径，使用 / 作为分隔符）
     * @param data 文件内容
     */
    public func addFile(name: String, data: Array<UInt8>): Unit {
        let entry = ZipEntry(name, data)
        entries.add(entry)
    }
    
    /**
     * 添加字符串内容的文件
     * @param name 文件名
     * @param content 文件内容字符串
     */
    public func addTextFile(name: String, content: String): Unit {
        addFile(name, stringToBytes(content))
    }
    
    /**
     * 将字符串转换为 UTF-8 字节数组
     */
    private func stringToBytes(str: String): Array<UInt8> {
        var bytes = ArrayList<UInt8>()
        for (rune in str.runes()) {
            let code = UInt32(rune)
            if (code < 0x80) {
                // ASCII
                bytes.add(UInt8(code))
            } else if (code < 0x800) {
                // 2字节 UTF-8
                bytes.add(UInt8(0xC0 | ((code >> 6) & 0x1F)))
                bytes.add(UInt8(0x80 | (code & 0x3F)))
            } else if (code < 0x10000) {
                // 3字节 UTF-8
                bytes.add(UInt8(0xE0 | ((code >> 12) & 0x0F)))
                bytes.add(UInt8(0x80 | ((code >> 6) & 0x3F)))
                bytes.add(UInt8(0x80 | (code & 0x3F)))
            } else {
                // 4字节 UTF-8
                bytes.add(UInt8(0xF0 | ((code >> 18) & 0x07)))
                bytes.add(UInt8(0x80 | ((code >> 12) & 0x3F)))
                bytes.add(UInt8(0x80 | ((code >> 6) & 0x3F)))
                bytes.add(UInt8(0x80 | (code & 0x3F)))
            }
        }
        return arrayListToArray(bytes)
    }
    
    /**
     * 生成 ZIP 文件字节数据
     * @return ZIP 文件的完整字节数组
     */
    public func build(): Array<UInt8> {
        // 准备所有条目的 CRC32
        for (entry in entries) {
            entry.crc32 = calculateCRC32(entry.data)
        }
        
        // 计算各部分大小
        var output = ArrayList<UInt8>()
        
        // 1. 写入所有本地文件头和数据
        var offset: UInt32 = 0
        for (entry in entries) {
            entry.offset = offset
            let localHeader = buildLocalFileHeader(entry)
            for (b in localHeader) {
                output.add(b)
            }
            for (b in entry.data) {
                output.add(b)
            }
            offset = UInt32(output.size)
        }
        
        // 2. 写入中央目录
        let centralDirStart = UInt32(output.size)
        for (entry in entries) {
            let centralHeader = buildCentralDirectoryHeader(entry)
            for (b in centralHeader) {
                output.add(b)
            }
        }
        let centralDirSize = UInt32(output.size) - centralDirStart
        
        // 3. 写入中央目录结束记录
        let endRecord = buildEndOfCentralDirectory(centralDirStart, centralDirSize)
        for (b in endRecord) {
            output.add(b)
        }
        
        // 转换为数组
        return arrayListToArray(output)
    }
    
    /**
     * 将 ArrayList 转换为 Array
     */
    private func arrayListToArray(list: ArrayList<UInt8>): Array<UInt8> {
        var result = ArrayList<UInt8>()
        for (b in list) {
            result.add(b)
        }
        
        // 创建数组并复制
        var arr = Array<UInt8>(list.size, repeat: UInt8(0))
        var i: Int64 = 0
        for (b in list) {
            arr[i] = b
            i += 1
        }
        return arr
    }
    
    /**
     * 构建本地文件头
     */
    private func buildLocalFileHeader(entry: ZipEntry): Array<UInt8> {
        var header = ArrayList<UInt8>()
        let nameBytes = stringToBytes(entry.name)
        let dataSize = UInt32(entry.data.size)
        
        // 本地文件头签名 (0x04034b50)
        writeUInt32(header, 0x04034b50)
        // 解压所需版本 (1.0 = 10)
        writeUInt16(header, 10)
        // 通用位标志
        writeUInt16(header, 0)
        // 压缩方法 (0 = STORE)
        writeUInt16(header, 0)
        // 最后修改时间 (固定值)
        writeUInt16(header, 0x0000)
        // 最后修改日期 (固定值: 1980-01-01)
        writeUInt16(header, 0x0021)
        // CRC-32
        writeUInt32(header, entry.crc32)
        // 压缩后大小 (STORE 模式等于原始大小)
        writeUInt32(header, dataSize)
        // 未压缩大小
        writeUInt32(header, dataSize)
        // 文件名长度
        writeUInt16(header, UInt16(nameBytes.size))
        // 扩展字段长度
        writeUInt16(header, 0)
        // 文件名
        for (b in nameBytes) {
            header.add(b)
        }
        
        return arrayListToArray(header)
    }
    
    /**
     * 构建中央目录头
     */
    private func buildCentralDirectoryHeader(entry: ZipEntry): Array<UInt8> {
        var header = ArrayList<UInt8>()
        let nameBytes = stringToBytes(entry.name)
        let dataSize = UInt32(entry.data.size)
        
        // 中央目录文件头签名 (0x02014b50)
        writeUInt32(header, 0x02014b50)
        // 创建版本 (1.0 + MSDOS)
        writeUInt16(header, 10)
        // 解压所需版本 (1.0)
        writeUInt16(header, 10)
        // 通用位标志
        writeUInt16(header, 0)
        // 压缩方法 (0 = STORE)
        writeUInt16(header, 0)
        // 最后修改时间
        writeUInt16(header, 0x0000)
        // 最后修改日期
        writeUInt16(header, 0x0021)
        // CRC-32
        writeUInt32(header, entry.crc32)
        // 压缩后大小
        writeUInt32(header, dataSize)
        // 未压缩大小
        writeUInt32(header, dataSize)
        // 文件名长度
        writeUInt16(header, UInt16(nameBytes.size))
        // 扩展字段长度
        writeUInt16(header, 0)
        // 文件注释长度
        writeUInt16(header, 0)
        // 磁盘编号起始
        writeUInt16(header, 0)
        // 内部文件属性
        writeUInt16(header, 0)
        // 外部文件属性
        writeUInt32(header, 0)
        // 本地文件头的相对偏移
        writeUInt32(header, entry.offset)
        // 文件名
        for (b in nameBytes) {
            header.add(b)
        }
        
        return arrayListToArray(header)
    }
    
    /**
     * 构建中央目录结束记录
     */
    private func buildEndOfCentralDirectory(centralDirStart: UInt32, centralDirSize: UInt32): Array<UInt8> {
        var record = ArrayList<UInt8>()
        let entryCount = UInt16(entries.size)
        
        // 中央目录结束签名 (0x06054b50)
        writeUInt32(record, 0x06054b50)
        // 当前磁盘编号
        writeUInt16(record, 0)
        // 中央目录开始的磁盘编号
        writeUInt16(record, 0)
        // 本磁盘上的中央目录记录数
        writeUInt16(record, entryCount)
        // 中央目录总记录数
        writeUInt16(record, entryCount)
        // 中央目录大小
        writeUInt32(record, centralDirSize)
        // 中央目录起始偏移
        writeUInt32(record, centralDirStart)
        // ZIP 注释长度
        writeUInt16(record, 0)
        
        return arrayListToArray(record)
    }
    
    /**
     * 写入 UInt16（小端序）
     */
    private func writeUInt16(list: ArrayList<UInt8>, value: UInt16): Unit {
        list.add(UInt8(value & 0xFF))
        list.add(UInt8((value >> 8) & 0xFF))
    }
    
    /**
     * 写入 UInt32（小端序）
     */
    private func writeUInt32(list: ArrayList<UInt8>, value: UInt32): Unit {
        list.add(UInt8(value & 0xFF))
        list.add(UInt8((value >> 8) & 0xFF))
        list.add(UInt8((value >> 16) & 0xFF))
        list.add(UInt8((value >> 24) & 0xFF))
    }
    
    /**
     * 计算 CRC32 校验值
     * 使用标准 CRC32 多项式 0xEDB88320
     */
    private func calculateCRC32(data: Array<UInt8>): UInt32 {
        var crc: UInt32 = 0xFFFFFFFF
        
        for (byte in data) {
            crc = crc ^ UInt32(byte)
            var i = 0
            while (i < 8) {
                if ((crc & 1) != 0) {
                    crc = (crc >> 1) ^ 0xEDB88320
                } else {
                    crc = crc >> 1
                }
                i += 1
            }
        }
        
        return crc ^ 0xFFFFFFFF
    }
}
