import Foundation
import Speech
import AVFoundation

struct TranscribeItem: Codable {
    let path: String
    let ok: Bool
    let text: String
    let error: String?
}

struct TranscribeOutput: Codable {
    let results: [TranscribeItem]
}

@available(macOS 26.0, *)
func transcribeModern(paths: [String], localeId: String) async -> [TranscribeItem] {
    let locale = Locale(identifier: localeId)
    guard let supported = await SpeechTranscriber.supportedLocale(equivalentTo: locale) else {
        return paths.map { TranscribeItem(path: $0, ok: false, text: "", error: "Unsupported locale \(localeId)") }
    }

    // Ensure on-device asset is installed once
    do {
        let probe = SpeechTranscriber(locale: supported, preset: .transcription)
        if let req = try await AssetInventory.assetInstallationRequest(supporting: [probe]) {
            try await req.downloadAndInstall()
        }
    } catch {
        return paths.map { TranscribeItem(path: $0, ok: false, text: "", error: "Asset error: \(error.localizedDescription)") }
    }

    var results: [TranscribeItem] = []
    results.reserveCapacity(paths.count)

    for p in paths {
        let wavURL = URL(fileURLWithPath: p)
        do {
            let transcriber = SpeechTranscriber(locale: supported, preset: .transcription)
            let analyzer = SpeechAnalyzer(modules: [transcriber])
            let audioFile = try AVAudioFile(forReading: wavURL)

            async let collectTask: String = {
                var finals: [String] = []
                var lastVolatile = ""
                for try await res in transcriber.results {
                    let seg = String(res.text.characters)
                    if res.isFinal {
                        if !seg.isEmpty { finals.append(seg) }
                        lastVolatile = ""
                    } else if !seg.isEmpty {
                        lastVolatile = seg
                    }
                }
                let joined = finals.joined().trimmingCharacters(in: .whitespacesAndNewlines)
                return joined.isEmpty ? lastVolatile.trimmingCharacters(in: .whitespacesAndNewlines) : joined
            }()

            let lastTime = try await analyzer.analyzeSequence(from: audioFile)
            if let lastTime {
                try await analyzer.finalizeAndFinish(through: lastTime)
            } else {
                await analyzer.cancelAndFinishNow()
            }

            let text = try await collectTask
            results.append(TranscribeItem(path: p, ok: true, text: text, error: nil))
        } catch {
            results.append(TranscribeItem(path: p, ok: false, text: "", error: error.localizedDescription))
        }
    }
    return results
}

@main
struct WxSpeechCLI {
    static func main() async {
        var localeId = "zh-CN"
        var paths: [String] = []
        var i = 1
        let args = CommandLine.arguments
        while i < args.count {
            if args[i] == "--locale" && i + 1 < args.count {
                localeId = args[i + 1]
                i += 2
            } else {
                paths.append(args[i])
                i += 1
            }
        }

        guard !paths.isEmpty else {
            fputs("usage: wx_speech [--locale zh-CN] <wav1> [wav2 ...]\n", stderr)
            exit(2)
        }

        let items: [TranscribeItem]
        if #available(macOS 26.0, *) {
            items = await transcribeModern(paths: paths, localeId: localeId)
        } else {
            items = paths.map { TranscribeItem(path: $0, ok: false, text: "", error: "Requires macOS 26+ SpeechAnalyzer") }
        }

        let encoder = JSONEncoder()
        encoder.outputFormatting = [.withoutEscapingSlashes]
        if let data = try? encoder.encode(TranscribeOutput(results: items)),
           let jsonStr = String(data: data, encoding: .utf8) {
            print(jsonStr)
        } else {
            fputs("{\"results\":[]}\n", stdout)
            exit(1)
        }
    }
}
