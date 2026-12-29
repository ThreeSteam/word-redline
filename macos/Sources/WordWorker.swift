import Foundation
import CryptoKit

enum WordWorker {
    struct Failure: LocalizedError {
        let message: String
        let stopBatch: Bool
        var errorDescription: String? { message }
    }
    static func selfTest() throws {
        let fm = FileManager.default
        let root = fm.temporaryDirectory.appendingPathComponent(UUID().uuidString)
        try fm.createDirectory(at:root, withIntermediateDirectories:true)
        defer { try? fm.removeItem(at:root) }
        let old = root.appendingPathComponent("old.docx"), new = root.appendingPathComponent("new.docx")
        try Data("sample".utf8).write(to:old)
        try fm.copyItem(at:old,to:new)
        let unused = try prepare(old:old,new:new,folder:nil) { _ in }
        unused.discard()
        precondition(!fm.fileExists(atPath:unused.workspace.path))
        DispatchQueue.concurrentPerform(iterations:7) { _ in
            do {
                let job = try prepare(old:old,new:new,folder:"Legal") { _ in }
                precondition(job.oldCopy != old && job.newCopy != new)
                let saved = try finish(job,count:0)
                let text = try String(contentsOf:saved,encoding:.utf8)
                let digest = try hash(old)
                precondition(text.contains(digest) && !fm.fileExists(atPath:job.workspace.path))
            } catch { fatalError(error.localizedDescription) }
        }
        let outputs = try fm.contentsOfDirectory(atPath:root.appendingPathComponent("Legal").path)
        precondition(outputs.count == 7)
    }
    static func valid(_ name: String) -> Bool {
        !name.isEmpty && name != "." && name != ".." && name.utf8.count <= 255 &&
        name == name.trimmingCharacters(in: .whitespacesAndNewlines) &&
        name.rangeOfCharacter(from: CharacterSet(charactersIn: "/:").union(.controlCharacters)) == nil
    }
    static func hash(_ file: URL) throws -> String {
        SHA256.hash(data: try Data(contentsOf: file, options: .mappedIfSafe)).map { String(format:"%02x",$0) }.joined()
    }
    struct Prepared {
        let old, new, directory, workspace, oldCopy, newCopy, generated: URL
        func discard() { try? FileManager.default.removeItem(at: workspace) }
    }
    static func prepare(old: URL, new: URL, folder: String?, progress: (Int)->Void) throws -> Prepared {
        let fm = FileManager.default
        var directory = new.deletingLastPathComponent()
        if let folder {
            guard valid(folder) else { throw Failure(message:"子文件夹名称无效",stopBatch:false) }
            directory.appendPathComponent(folder,isDirectory:true)
            try fm.createDirectory(at:directory,withIntermediateDirectories:true)
        }
        let workspace = fm.temporaryDirectory.appendingPathComponent("WordRedline-" + UUID().uuidString, isDirectory: true)
        try fm.createDirectory(at: workspace, withIntermediateDirectories: true)
        let oldCopy = workspace.appendingPathComponent("Original." + old.pathExtension)
        let newCopy = workspace.appendingPathComponent("Revised." + new.pathExtension)
        let generated = workspace.appendingPathComponent("Comparison.docx")
        do {
            progress(2)
            try fm.copyItem(at: old, to: oldCopy)
            progress(3)
            try fm.copyItem(at: new, to: newCopy)
            return Prepared(old:old, new:new, directory:directory, workspace:workspace, oldCopy:oldCopy, newCopy:newCopy, generated:generated)
        } catch {
            try? fm.removeItem(at:workspace)
            throw error
        }
    }
    // AppleScript identifies a newly opened document in one shared Word session.
    static func compare(_ job: Prepared, script: URL) throws -> Int {
        let fm = FileManager.default
        let workspace = job.workspace, generated = job.generated, oldCopy = job.oldCopy, newCopy = job.newCopy
        let process = Process(), output = Pipe(), errors = Pipe()
        process.executableURL = URL(fileURLWithPath: "/usr/bin/osascript")
        process.arguments = [script.path, oldCopy.path, newCopy.path, generated.path]
        process.standardOutput = output
        process.standardError = errors
        let complete = DispatchSemaphore(value: 0)
        process.terminationHandler = { _ in complete.signal() }
        do { try process.run() } catch {
            try? fm.removeItem(at: workspace)
            throw error
        }
        if complete.wait(timeout: .now() + 660) == .timedOut {
            process.terminate()
            throw Failure(message: "Word 响应超时，已停止后续任务。请检查 Word 中的授权或提示窗口；临时副本保留在 \(workspace.path)。", stopBatch: true)
        }
        let detail = String(data: errors.fileHandleForReading.readDataToEndOfFile(), encoding: .utf8) ?? ""
        let response = String(decoding:output.fileHandleForReading.readDataToEndOfFile(),as:UTF8.self)
        guard process.terminationStatus == 0, let count = Int(response.trimmingCharacters(in:.whitespacesAndNewlines)), count >= 0,
              count == 0 || fm.fileExists(atPath:generated.path) else {
            throw Failure(message: "Word 比对失败：\(detail.trimmingCharacters(in: .whitespacesAndNewlines))。临时副本：\(workspace.path)", stopBatch: true)
        }
        return count
    }
    static func finish(_ job: Prepared, count: Int) throws -> URL {
        let fm = FileManager.default
        let old = job.old, new = job.new, oldCopy = job.oldCopy, newCopy = job.newCopy
        let directory = job.directory, workspace = job.workspace, generated = job.generated
        var artifact = generated
        if count == 0 {
            artifact = workspace.appendingPathComponent("Record.txt")
            let record = """
            Word Redline 2.5 · macOS
            新旧文件无差别。Word 本次比较返回 0 项修订，不代表两个文件的二进制内容完全一致。
            完成时间 \(ISO8601DateFormatter().string(from:Date()))
            旧版 \(old.lastPathComponent)
            \(old.path)
            SHA-256 \(try hash(oldCopy))
            新版 \(new.lastPathComponent)
            \(new.path)
            SHA-256 \(try hash(newCopy))
            """
            try record.write(to:artifact,atomically:true,encoding:.utf8)
        } else {
            try validate(generated, workspace:workspace)
        }
        let saved = try publish(artifact, in:directory, new:new)
        try? fm.removeItem(at:workspace)
        return saved
    }
    static func validate(_ generated:URL, workspace:URL) throws {
        let check = Process(), listing = Pipe()
        check.executableURL = URL(fileURLWithPath: "/usr/bin/unzip")
        check.arguments = ["-Z1", generated.path]
        check.standardOutput = listing
        check.standardError = Pipe()
        try check.run()
        let entries = String(data: listing.fileHandleForReading.readDataToEndOfFile(), encoding: .utf8) ?? ""
        check.waitUntilExit()
        guard check.terminationStatus == 0 && entries.components(separatedBy: .newlines).contains("word/document.xml") else {
            throw Failure(message: "Word 未保存为有效的 DOCX。结果暂存在 \(workspace.path)，未写入新版目录。", stopBatch: true)
        }
    }
    static func publish(_ generated:URL, in directory:URL, new:URL) throws -> URL {
        let fm = FileManager.default
        let stem = new.deletingPathExtension().lastPathComponent
        let label = generated.pathExtension == "txt" ? "无差别" : "redline"
        for index in 1...10000 {
            let suffix = index == 1 ? "" : " (\(index))"
            let destination = directory.appendingPathComponent(stem + " - " + label + suffix + "." + generated.pathExtension)
            do {
                // copyItem fails if a destination already exists, including concurrent writes.
                try fm.copyItem(at: generated, to: destination)
                return destination
            } catch let error as NSError {
                if error.domain == NSCocoaErrorDomain && error.code == NSFileWriteFileExistsError { continue }
                throw Failure(message: "保存失败：\(error.localizedDescription)。比较结果保留在 \(generated.path)", stopBatch: false)
            }
        }
        throw Failure(message: "同名结果过多。比较结果保留在 \(generated.path)", stopBatch: false)
    }
}
