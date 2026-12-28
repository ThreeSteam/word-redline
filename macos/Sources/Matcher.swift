import Foundation

enum Matcher {
    static func replace(_ text: String, _ pattern: String) -> String {
        text.replacingOccurrences(of: pattern, with: "", options: .regularExpression)
    }
    struct Name {
        static let patterns = [
            "补充协议|补充合同",
            "章程修正案|章程修订案",
            "股东会决议|股东大会决议|股东决定|股东决议|shareholders?resolution",
            "董事会决议|董事决定|boardresolution",
            "股东协议|股東協議|股东协定|shareholders?agreement",
            "公司章程|章程|articlesofassociation|constitution",
            "股权转让|股份转让|股权购买|sharepurchase|equitytransfer",
            "投资协议|增资协议|增资扩股协议|增资认购|股份认购|投资合同|investmentagreement|subscriptionagreement",
            "保密协议|保密合同|nondisclosureagreement|confidentialityagreement",
            "合伙协议|partnershipagreement",
            "意向书|投资条款清单|termsheet",
            "认购协议|认购合同",
            "回购协议|回购合同",
            "借款协议|借款合同|loanagreement",
            "股权质押|股份质押",
            "保证合同|保证协议",
            "交割确认|交割证明",
            "股东名册|股东名单",
            "出资证明",
            "授权委托书|授权书|powerofattorney",
        ]
        static let aliases = ["sha":4,"aoa":5,"spa":6,"ssa":7,"nda":8,"lpa":9,"loi":10,"poa":19]
        let url: URL
        let text: String
        let key: String
        let kind: Int
        let grams: Set<String>
        init(_ file:URL) {
            url = file.standardizedFileURL
            let raw = Matcher.replace(file.deletingPathExtension().lastPathComponent.precomposedStringWithCompatibilityMapping.lowercased(), #"(?<![a-z])v(?:er)?[ ._-]?\d+(?:\.\d+)*|20\d{2}[-_.年]?\d{1,2}[-_.月]?\d{1,2}日?|(?<!\d)\d{4,8}(?!\d)|^\s*\d{1,3}[、._ -]+|清洁版|修订版|定稿|初稿|草稿|终稿|最终版|签署版|修改版|最新版|新版|旧版|反馈版|对比版|无修订版|(?<![a-z])(?:clean|final|draft|revised|redline|markup)(?![a-z])"#)
            let clean = Matcher.replace(raw, #"[^\p{L}\d]"#)
            text = clean
            var type = Self.patterns.firstIndex { clean.range(of:$0,options:.regularExpression) != nil } ?? -1
            var core = type < 0 ? clean : Matcher.replace(clean,Self.patterns[type])
            if let range = raw.range(of:"(?<![a-z])(sha|aoa|spa|ssa|nda|lpa|loi|poa)(?![a-z])",options:.regularExpression),
               let code = Self.aliases[String(raw[range])] {
                if type < 0 { type = code }
                if type == code { core = Matcher.replace(core,String(raw[range])) }
            }
            kind = type
            key = Matcher.replace(core,"有限责任公司|股份有限公司|有限公司|公司|项目|协议书|协议|合同|律师|反馈|修订|修改|版本|agreement|limited")
            let chars = Array(key)
            grams = Set(zip(chars,chars.dropFirst()).map { String([$0.0,$0.1]) })
        }
    }
    static func score(_ a: Name, _ b: Name) -> Double {
        if a.url == b.url || a.kind != b.kind { return -1 }
        if !a.text.isEmpty && a.text == b.text { return 1 }
        if !a.key.isEmpty && a.key == b.key { return 0.98 }
        let common = Double(a.grams.intersection(b.grams).count)
        let smaller = min(a.grams.count,b.grams.count)
        let overlap = smaller == 0 ? 0.0 : 0.6*common/Double(smaller)+0.8*common/Double(a.grams.count+b.grams.count)
        if a.kind >= 0 { return 0.60+0.36*overlap }
        return common < 2 ? 0 : overlap
    }
    static func suggest(old: [URL], new: [URL]) -> [Int] {
        if old.count == 1 { return new.map { $0.standardizedFileURL == old[0].standardizedFileURL ? -1 : 0 } }
        let names = old.map(Name.init)
        return new.map { file in
            let b = Name(file)
            var best = -1.0, second = -1.0, index = -1
            for (i,a) in names.enumerated() {
                let value = score(a,b)
                if value > best { second = best; best = value; index = i }
                else if value > second { second = value }
            }
            return best >= 0.58 && best-second >= 0.10 ? index : -1
        }
    }
    static func selfTest() {
        func urls(_ names: [String]) -> [URL] { names.map { URL(fileURLWithPath: "/test/" + $0) } }
        let old = urls(["01甲公司投资协议A轮定稿20260706.docx", "02甲公司股东协议.docx", "03甲公司章程.docx"])
        let new = urls(["新公司章程修订版0914.docx", "新公司增资协议2026.docx", "新公司股东协议最终版.docx"])
        precondition(suggest(old: old, new: new) == [2,0,1], "Shuffled keyword pairs")
        precondition(suggest(old: urls(["甲投资协议.docx", "乙投资协议.docx"]), new: urls(["丙投资协议.docx"])) == [-1], "Ambiguous pairing")
        precondition(suggest(old: urls(["old.docx"]), new: urls(["new.docx"])) == [0], "Single pair")
        precondition(suggest(old: urls(["same.docx"]), new: urls(["same.docx"])) == [-1], "Same file")
        precondition(score(Name(old[0]), Name(old[1])) < 0, "Conflicting kinds")
        precondition(suggest(old: urls(["甲章程.docx"]), new: urls(["甲章程修订版.docx", "甲章程最终版.docx"])) == [0,0])
        precondition(suggest(old: old, new: [new[0],new[0],new[1]]) == [2,2,0])
        precondition(suggest(old:urls(["远山股东协议","云帆股东协议","远山保密协议","远山公司章程"]), new:urls(["云帆_SHA_final","远山_NDA_v3","AOA_远山","SHA_远山"])) == [1,2,3,0])
        precondition(suggest(old:urls(["1号基金合伙协议","2号基金合伙协议"]), new:urls(["2号基金_LPA_20261201","１号基金_合伙协议_修订版"])) == [1,0])
        precondition(suggest(old:urls(["董事会决议","股东会决议","公司章程","章程修正案"]), new:urls(["20261201 花城股东决定","花城董事决定","花城章程修订案","花城章程"])) == [1,0,3,2])
        precondition(suggest(old:urls(["交割清单","付款通知书"]), new:urls(["云帆新能源A轮融资项目-付款通知书-内部反馈","华南某项目第3轮交割清单"])) == [1,0])
        precondition(suggest(old:urls(["华北投资协议","华南投资协议"]), new:urls(["投资协议最终版","西部投资协议","华南增资协议"])) == [-1,-1,1])
        precondition(suggest(old:urls(["甲股份转让协议","乙保密合同"]), new:urls(["甲SPA","乙NDA","甲股份转让协议（受让方）"])) == [0,1,0])
    }
}
