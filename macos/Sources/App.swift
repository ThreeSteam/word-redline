import AppKit
import SwiftUI
import UniformTypeIdentifiers

struct PairRow: Identifiable {
    let id = UUID()
    var new: URL
    var oldIndex: Int
    var selected = true
    var status: String
    var output: URL?
    var step = 0
}

@MainActor final class RedlineModel: ObservableObject {
    @Published var oldFiles: [URL] = []
    @Published var newFiles: [URL] = []
    @Published var rows: [PairRow] = []
    @Published var running = false
    @Published var useFolder = false
    @Published var folder = "Legal"
    @Published var alert = false
    @Published var mode = 1
    @Published var noticeTitle = "请检查比对设置"
    @Published var success = false
    private let workers = OperationQueue()
    private let word = NSLock()
    private var completed = 0, failed = 0, unchanged = 0, skipped = 0
    private var failures = [String]()
    private var batch = [Int]()
    private func stage(_ i: Int, _ step: Int, _ label: String) {
        rows[i].step = step
        if step > 0 { rows[i].status = "\(step) / 5  " + label }
        let partial = batch.reduce(0) { $0 + rows[$1].step }
        progress = (Double(completed) + Double(partial)/6) / Double(batch.count)
    }
    @Published var progress = 0.0
    func notify(_ text:String) { message = text; alert = true }
    @Published var stopRequested = false
    @Published var message = "拖入文件只生成配对建议，确认后点击开始比对。"
    func add(_ urls: [URL], old: Bool) {
        guard !running else { return }
        var files = old ? oldFiles : newFiles
        var ignored = 0
        for url in urls {
            let clean = url.standardizedFileURL
            var isDirectory: ObjCBool = false
            guard ["docx", "doc", "docm"].contains(clean.pathExtension.lowercased()),
                  !clean.lastPathComponent.hasPrefix("~$"),
                  FileManager.default.fileExists(atPath: clean.path, isDirectory: &isDirectory), !isDirectory.boolValue else { ignored += 1; continue }
            if !files.contains(clean) { files.append(clean) }
        }
        if old { oldFiles = files } else { newFiles = files }
        refresh()
        if ignored > 0 { message += " 已忽略 \(ignored) 个不支持的文件。" }
    }
    func refresh() {
        let matches = Matcher.suggest(old: oldFiles, new: newFiles)
        rows = newFiles.indices.map { PairRow(new: newFiles[$0], oldIndex: matches[$0], status: matches[$0] < 0 ? "待手动配对" : "建议配对 · 请核对") }
        message = "旧版 \(oldFiles.count) 份 / 新版 \(newFiles.count) 份；建议 \(matches.filter { $0 >= 0 }.count) 对。确认后点击开始比对。"
    }
    func remove(_ url: URL, old: Bool) {
        guard !running else { return }
        if old { oldFiles.removeAll { $0 == url } } else { newFiles.removeAll { $0 == url } }
        refresh()
    }
    func choose(old: Bool) {
        let panel = NSOpenPanel()
        panel.allowsMultipleSelection = true
        panel.canChooseDirectories = false
        panel.allowedContentTypes = ["docx","doc","docm"].compactMap { UTType(filenameExtension: $0) }
        if panel.runModal() == .OK { add(panel.urls, old: old) }
    }
    func start() {
        guard !running else { return }
        success = false; noticeTitle = "请检查比对设置"
        let selected = rows.indices.filter { rows[$0].selected }
        guard !selected.isEmpty else { notify("请添加文件并勾选至少一组配对。"); return }
        guard !useFolder || WordWorker.valid(folder) else { notify("请输入单个有效的子文件夹名称。"); return }
        let target = useFolder ? folder : nil
        for i in selected {
            let o = rows[i].oldIndex
            guard oldFiles.indices.contains(o) else { notify("第 \(i+1) 行未配对，请选择旧版或取消勾选。"); return }
            guard oldFiles[o].resolvingSymlinksInPath() != rows[i].new.resolvingSymlinksInPath() else { notify("同一个文件不能与自己比较。"); return }
            guard [oldFiles[o],rows[i].new].allSatisfy({FileManager.default.isReadableFile(atPath:$0.path)}) else { notify("第 \(i+1) 行文件无法读取，请重新添加。"); return }
        }
        guard NSWorkspace.shared.urlForApplication(withBundleIdentifier: "com.microsoft.Word") != nil else {
            notify("未找到 Microsoft Word for Mac，请先安装并正常启动 Word 桌面版。"); return
        }
        guard let script = Bundle.main.url(forResource: "Compare", withExtension: "applescript") else { notify("缺少比对组件，请重新解压完整 App。"); return }
        progress = 0
        running = true
        stopRequested = false
        for i in selected { rows[i].status = "等待比对"; rows[i].output = nil }
        batch = selected
        completed = 0; failed = 0; unchanged = 0; skipped = 0; failures.removeAll()
        message = "正在准备文件。若 Word 请求自动化或文件访问权限，请处理提示。"
        workers.maxConcurrentOperationCount = mode
        let gate = word
        for i in selected {
            let original = oldFiles[rows[i].oldIndex], revised = rows[i].new
            workers.addOperation { [self] in
                var output: URL?
                var failure: Error?
                defer {
                    DispatchQueue.main.sync { self.complete(i, output:output, error:failure) }
                }
                guard DispatchQueue.main.sync(execute: { !self.stopRequested }) else { return }
                do {
                    let job = try WordWorker.prepare(old: original, new: revised, folder:target) { step in
                        DispatchQueue.main.sync { self.stage(i, step, step == 2 ? "准备旧版" : "准备新版") }
                    }
                    DispatchQueue.main.sync { self.stage(i, 3, "等待 Word") }
                    let count: Int
                    do {
                        gate.lock()
                        defer { gate.unlock() }
                        let proceed = DispatchQueue.main.sync { () -> Bool in
                            guard !self.stopRequested else { return false }
                            self.stage(i, 4, "Word 比较")
                            self.message = "已完成 \(self.completed) / \(selected.count)  ·  正在比较 \(revised.lastPathComponent)"
                            return true
                        }
                        guard proceed else { job.discard(); return }
                        do { count = try WordWorker.compare(job, script:script) }
                        catch {
                            DispatchQueue.main.sync { self.stopRequested = true }
                            throw error
                        }
                    }
                    DispatchQueue.main.sync { self.stage(i, 5, "校验并保存") }
                    output = try WordWorker.finish(job, count:count)
                } catch {
                    failure = error
                    if (error as? WordWorker.Failure)?.stopBatch == true {
                        DispatchQueue.main.sync { self.stopRequested = true }
                    }
                }
            }
        }
    }
    private func complete(_ i: Int, output: URL?, error: Error?) {
        if let output {
            rows[i].output = output
            let same = output.pathExtension == "txt"
            rows[i].status = same ? "无差别" : "存在修订"
            if same { unchanged += 1 }
        } else if let error {
            failed += 1
            failures.append(rows[i].new.lastPathComponent + "  " + error.localizedDescription)
            rows[i].status = error.localizedDescription
        } else {
            skipped += 1
            rows[i].status = "未执行"
        }
        completed += 1
        stage(i, 0, "")
        guard completed == batch.count else { return }
        running = false
        success = failed == 0 && skipped == 0
        noticeTitle = failed > 0 ? "比对出现错误" : skipped > 0 ? "已停止比对" : batch.count > 1 ? "批量比对完成" : "比对完成"
        if unchanged == 1 && batch.count == 1 {
            noticeTitle = "新旧文件无差别"
            notify("已生成比对记录。\n" + (output?.path ?? ""))
        } else {
            var summary = "存在修订 \(completed-skipped-failed-unchanged) 组，无差别 \(unchanged) 组。"
            if failed > 0 || skipped > 0 { summary += "失败 \(failed) 组，未执行 \(skipped) 组。" }
            if failed > 0 { summary += "\n" + failures.prefix(3).joined(separator:"\n") }
            notify(summary)
        }
    }
}

struct FilePane: View {
    @ObservedObject var model: RedlineModel
    let old: Bool
    @State private var highlighted = false
    var files: [URL] { old ? model.oldFiles : model.newFiles }
    var body: some View {
        VStack(alignment: .leading, spacing: 8) {
            Text(old ? "旧版 · Original" : "新版 · Revised").font(.headline)
            ScrollView {
                VStack(alignment: .leading, spacing: 8) {
                    if files.isEmpty { Text("拖入一份或多份 Word 文件").foregroundColor(.secondary).padding(.vertical, 35) }
                    ForEach(files, id: \.self) { url in
                        HStack {
                            Text(url.lastPathComponent).lineLimit(1).truncationMode(.middle).help(url.path)
                            Spacer()
                            Button { model.remove(url, old: old) } label: { Image(systemName: "xmark.circle") }.buttonStyle(.borderless).disabled(model.running)
                        }
                    }
                }.frame(maxWidth: .infinity, alignment: .leading).padding(12)
            }
            .frame(height: 150)
            .background(highlighted ? Color.accentColor.opacity(0.12) : Color(NSColor.controlBackgroundColor))
            .cornerRadius(8)
            .overlay(RoundedRectangle(cornerRadius: 8).stroke(Color.secondary.opacity(0.3)))
            .onDrop(of: [UTType.fileURL.identifier], isTargeted: $highlighted) { providers in
                guard !model.running else { return false }
                for provider in providers {
                    _ = provider.loadObject(ofClass: URL.self) { url, _ in
                        if let url = url { Task { @MainActor in model.add([url], old: old) } }
                    }
                }
                return true
            }
            Button("添加文件…") { model.choose(old: old) }.disabled(model.running)
        }.padding(14).frame(maxWidth: .infinity).background(.regularMaterial,in:RoundedRectangle(cornerRadius:16)).shadow(color:.black.opacity(0.06),radius:8,y:3)
    }
}

struct MainView: View {
    @StateObject private var model = RedlineModel()
    var body: some View {
        VStack(alignment: .leading, spacing: 16) {
            HStack {
                Image(nsImage:NSApplication.shared.applicationIconImage).resizable().frame(width:44,height:44)
                Text("Word Redline").font(.title.bold())
                Spacer()
                Text("macOS  2.5 · 预览版").foregroundColor(.secondary)
            }
            HStack(alignment: .top, spacing: 20) { FilePane(model: model, old: true); FilePane(model: model, old: false) }
            HStack {
                Text("确认配对").font(.headline)
                Spacer()
                Text("文件准备与校验并发，Word 逐组比较").font(.caption).foregroundStyle(.secondary)
                Picker("模式", selection: $model.mode) {
                    Text("稳定 · 1 组").tag(1)
                    Text("高效 · 3 组").tag(3)
                    Text("极速 · 7 组").tag(7)
                }.labelsHidden().pickerStyle(.segmented).frame(width: 300).disabled(model.running)
            }
            ScrollView {
                VStack(spacing: 0) {
                    HStack { Text("比对").frame(width: 38); Text("新版文件").frame(maxWidth: .infinity, alignment: .leading); Text("对应旧版").frame(width: 290, alignment: .leading); Text("状态 / 结果").frame(width: 180, alignment: .leading) }.font(.headline).padding(10)
                    Divider()
                    ForEach($model.rows) { $row in
                        HStack(spacing: 12) {
                            Toggle("", isOn: $row.selected).labelsHidden().frame(width: 28).disabled(model.running)
                            Text(row.new.lastPathComponent).lineLimit(2).frame(maxWidth: .infinity, alignment: .leading).help(row.new.path)
                            Picker("对应旧版", selection: $row.oldIndex) {
                                Text("— 请选择旧版 —").tag(-1)
                                ForEach(model.oldFiles.indices, id: \.self) { i in Text("\(i+1). \(model.oldFiles[i].lastPathComponent)").tag(i) }
                            }.labelsHidden().frame(width: 290).disabled(model.running)
                            .onChange(of:row.oldIndex) { _ in row.output = nil; row.status = "请核对配对" }
                            VStack(alignment: .leading, spacing: 4) {
                                Text(row.status).font(.caption).lineLimit(3).help(row.status)
                                if row.step > 0 { ProgressView(value:Double(row.step),total:5).progressViewStyle(.linear).animation(.easeOut,value:row.step) }
                                if let output = row.output { Button("打开结果") { NSWorkspace.shared.open(output) }.help(output.path) }
                            }.frame(width: 180, alignment: .leading)
                        }.padding(10).background(row.oldIndex < 0 ? Color.orange.opacity(0.08) : Color.clear)
                        Divider()
                    }
                }
            }.frame(minHeight: 180).background(Color(NSColor.controlBackgroundColor)).cornerRadius(8)
            HStack {
                Toggle("保存到子文件夹",isOn:$model.useFolder).toggleStyle(.switch)
                TextField("Legal",text:$model.folder).frame(width:180).disabled(!model.useFolder)
                Spacer()
                Text("有修订保存 DOCX，无差别保存 TXT").foregroundColor(.secondary)
            }.padding(12).background(.regularMaterial,in:RoundedRectangle(cornerRadius:12)).disabled(model.running)
            Text(model.message).font(.callout).lineLimit(2).foregroundColor(.secondary).textSelection(.enabled).frame(minHeight: 38, alignment: .leading)
            HStack {
                Button("开始比对") { model.start() }.buttonStyle(.borderedProminent).disabled(model.running)
                Button("停止后续比对") { model.stopRequested = true; model.message = "当前组完成后停止；已生成的结果保留。" }.disabled(!model.running || model.stopRequested)
                Button("清空 / 下一组") { model.oldFiles = []; model.newFiles = []; model.refresh() }.disabled(model.running)
                Spacer()
                if model.running { ProgressView(value:model.progress).progressViewStyle(.linear) }
            }
        }.padding(24).frame(minWidth: 980, minHeight: 740)
        .background(LinearGradient(colors:[Color.blue.opacity(0.10),Color.indigo.opacity(0.04)],startPoint:.topLeading,endPoint:.bottomTrailing))
        .sheet(isPresented: $model.alert) {
            VStack(alignment: .leading, spacing: 18) {
                HStack(spacing: 12) {
                    Image(systemName: model.success ? "checkmark" : "exclamationmark.triangle")
                        .font(.title3.bold()).foregroundColor(model.success ? .blue : .orange)
                        .frame(width:38,height:38).background((model.success ? Color.blue : Color.orange).opacity(0.12), in:Circle())
                    Text(model.noticeTitle).font(.title2.bold())
                }
                ViewThatFits(in: .vertical) {
                    Text(model.message).fixedSize(horizontal:false, vertical:true)
                    ScrollView { Text(model.message).frame(maxWidth:.infinity,alignment:.leading) }
                }.frame(maxHeight:220,alignment:.topLeading).textSelection(.enabled).foregroundStyle(.secondary)
                HStack {
                    Spacer()
                    Button(model.success ? "完成" : "知道了") { model.alert = false }
                        .keyboardShortcut(.defaultAction).buttonStyle(.borderedProminent).controlSize(.large)
                }
            }.padding(24).frame(width:460).background(.regularMaterial, in:RoundedRectangle(cornerRadius:16))
            .padding(14).background(Color.blue.opacity(0.06))
        }
    }
}

struct RedlineApp: App {
    var body: some Scene { WindowGroup("Word Redline 2.5") { MainView() }.commands { CommandGroup(replacing: .newItem) {} } }
}

@main enum EntryPoint {
    @MainActor
    static func main() {
        if CommandLine.arguments.contains("--self-test") { Matcher.selfTest(); try! WordWorker.selfTest(); return }
        if CommandLine.arguments.contains("--smoke-test") {
            DispatchQueue.main.asyncAfter(deadline: .now() + 3) {
                guard NSApp.windows.contains(where: { $0.isVisible }) else {
                    fputs("FAIL: no visible application window\n", stderr)
                    exit(1)
                }
                print("PASS: macOS application window created")
                NSApp.terminate(nil)
            }
        }
        RedlineApp.main()
    }
}
