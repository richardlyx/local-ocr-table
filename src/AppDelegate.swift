#!/usr/bin/swift

import Cocoa
import WebKit
import Foundation

class AppDelegate: NSObject, NSApplicationDelegate, WKNavigationDelegate {
    var window: NSWindow!
    var webView: WKWebView!
    var serverProcess: Process?
    var serverPort: Int = 8765
    var serverURL: URL!
    var portFileObserver: DispatchSourceFileSystemObject?
    var portFileDescriptor: Int32 = -1

    func applicationDidFinishLaunching(_ notification: Notification) {
        // Locate the bundled Python server
        let bundle = Bundle.main
        let resources = bundle.resourceURL!

        // Start the Python server
        startServer(in: resources)

        // Create window
        let screenSize = NSScreen.main?.frame.size ?? NSSize(width: 1200, height: 800)
        let windowSize = NSSize(width: max(1000, min(1400, screenSize.width * 0.85)),
                              height: max(700, min(900, screenSize.height * 0.85)))
        let rect = NSRect(x: (screenSize.width - windowSize.width) / 2,
                         y: (screenSize.height - windowSize.height) / 2,
                         width: windowSize.width,
                         height: windowSize.height)

        window = NSWindow(contentRect: rect,
                          styleMask: [.titled, .closable, .miniaturizable, .resizable],
                          backing: .buffered,
                          defer: false)
        window.title = "本地 OCR 表格整理工具"
        window.isReleasedWhenClosed = false

        // Create WKWebView
        let config = WKWebViewConfiguration()
        config.preferences.setValue(true, forKey: "developerExtrasEnabled")
        webView = WKWebView(frame: rect, configuration: config)
        webView.navigationDelegate = self
        webView.wantsLayer = true
        webView.layer?.backgroundColor = NSColor.white.cgColor

        window.contentView = webView
        window.makeKeyAndOrderFront(nil)
        NSApplication.shared.activate(ignoringOtherApps: true)

        // Wait for server to be ready, then load
        waitForServerAndLoad()
    }

    func startServer(in resources: URL) {
        let serverURL = resources.appendingPathComponent("server/local_ocr_server")

        guard FileManager.default.fileExists(atPath: serverURL.path) else {
            showError("找不到服务器程序：\n\(serverURL.path)")
            return
        }

        // Make sure it's executable
        try? FileManager.default.setAttributes([.posixPermissions: 0o755], ofItemAtPath: serverURL.path)

        serverProcess = Process()
        serverProcess?.executableURL = serverURL
        serverProcess?.currentDirectoryURL = resources
        serverProcess?.environment = [
            "LOCAL_OCR_OUTPUT_ROOT": NSTemporaryDirectory() + "LocalOCRTable",
            "PATH": "/usr/bin:/bin:/usr/local/bin:/opt/homebrew/bin"
        ]

        let pipe = Pipe()
        serverProcess?.standardOutput = pipe
        serverProcess?.standardError = pipe

        do {
            try serverProcess?.run()
            print("[LocalOCR] Server started, PID: \(self.serverProcess?.processIdentifier ?? -1)")
        } catch {
            showError("启动服务器失败：\n\(error.localizedDescription)")
        }
    }

    func waitForServerAndLoad() {
        // Try to read port from a port file that web_app.py writes
        let portFilePath = NSTemporaryDirectory() + "LocalOCRTable/.server_port"
        let fallbackURL = URL(string: "http://127.0.0.1:8765")!

        // Try connecting to the server with exponential backoff
        attemptLoadServer(url: fallbackURL, attempts: 0)
    }

    func attemptLoadServer(url: URL, attempts: Int) {
        guard attempts < 30 else {
            // Server might be on a different port, try reading port file
            let portFile = URL(fileURLWithPath: NSTemporaryDirectory()).appendingPathComponent("LocalOCRTable/.server_port")
            if let portStr = try? String(contentsOf: portFile, encoding: .utf8).trimmingCharacters(in: .whitespacesAndNewlines),
               let port = Int(portStr) {
                let newURL = URL(string: "http://127.0.0.1:\(port)")!
                self.webView.load(URLRequest(url: newURL))
                return
            }
            self.webView.loadHTMLString("""
            <html><body style="font-family:system-ui;display:flex;align-items:center;justify-content:center;height:100vh;color:#d32f2f">
            <div style="text-align:center">
                <h2>服务器启动失败</h2>
                <p>请检查控制台日志</p>
            </div>
            </body></html>
            """, baseURL: nil)
            return
        }

        var request = URLRequest(url: url)
        request.timeoutInterval = 1.0
        let task = URLSession.shared.dataTask(with: request) { [weak self] _, _, error in
            DispatchQueue.main.async {
                if let error = error {
                    print("[LocalOCR] Server not ready (attempt \(attempts + 1)): \(error.localizedDescription)")
                    Thread.sleep(forTimeInterval: 0.5)
                    self?.attemptLoadServer(url: url, attempts: attempts + 1)
                } else {
                    print("[LocalOCR] Server ready, loading \(url.absoluteString)")
                    self?.webView.load(URLRequest(url: url))
                }
            }
        }
        task.resume()
    }

    func webView(_ webView: WKWebView, didFailProvisionalNavigation navigation: WKNavigation!, withError error: Error) {
        print("[LocalOCR] WebView load failed: \(error.localizedDescription)")
    }

    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool {
        return true
    }

    func applicationWillTerminate(_ notification: Notification) {
        serverProcess?.terminate()
        serverProcess?.waitUntilExit()
        print("[LocalOCR] Server stopped")
    }

    func showError(_ message: String) {
        DispatchQueue.main.async {
            let alert = NSAlert()
            alert.messageText = "错误"
            alert.informativeText = message
            alert.alertStyle = .critical
            alert.runModal()
        }
    }
}

let app = NSApplication.shared
let delegate = AppDelegate()
app.delegate = delegate
app.setActivationPolicy(.regular)
app.run()
