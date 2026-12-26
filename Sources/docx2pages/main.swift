import AppKit
import ArgumentParser
import Foundation

@main
struct Docx2Pages: ParsableCommand {
    static let version = "1.4.0"

    static let configuration = CommandConfiguration(
        commandName: "docx2pages",
        abstract: "Convert DOCX files to Pages documents using a template.",
        discussion: """
            Convert headings, paragraphs, lists and tables. On macOS 26 and later,
            the HTML pipeline applies supported template fonts, sizes and colors.
            It cannot attach named paragraph styles or reproduce page layout.
            """,
        version: version
    )

    @Option(name: .shortAndLong, help: "Input DOCX file path")
    var input: String

    @Option(name: .shortAndLong, help: "Output .pages file path")
    var output: String

    @Option(name: .shortAndLong, help: "Pages template file path")
    var template: String

    @Flag(name: .long, help: "Prefix deep headings (beyond template max) with 'HN:'")
    var prefixDeepHeadings: Bool = false

    @Option(name: .long, help: "Table style name to apply from template")
    var tableStyle: String?

    @Flag(name: .long, help: "Fail on any style pollution or fallback behavior")
    var strict: Bool = false

    @Flag(name: .long, help: "Convert page/section breaks to blank paragraphs")
    var preserveBreaks: Bool = false

    @Flag(name: .long, help: "Overwrite output file if it exists")
    var overwrite: Bool = false

    @Flag(name: .shortAndLong, help: "Enable verbose logging")
    var verbose: Bool = false

    @Flag(name: .long, help: "Disable concurrency lock (advanced)")
    var noLock: Bool = false

    @Flag(name: .long, help: "Fail immediately if lock is held (don't wait)")
    var noWait: Bool = false

    @Flag(name: .long, help: "Skip style API (macOS 26+ compatibility, outputs plain text)")
    var forceText: Bool = false

    @Option(name: .long, help: "Write JSON summary to file (use '-' for stdout)")
    var jsonSummary: String?

    @Option(name: .long, help: "Paragraph batch size for Pages writer (default: 50)")
    var batchSize: Int = 50

    @Option(name: .long, help: "Directory containing scripts (parse_docx.py, pages_writer.js)")
    var scriptsDir: String?

    @Option(name: .long, help: "Process timeout in seconds (default: 120)")
    var timeout: Int = 120

    // Lock file descriptor for concurrency safety
    private static var lockFd: Int32 = -1

    /// Check if running on macOS 26+, where Pages offers scripts no paragraph styles
    private var isMacOS26Plus: Bool {
        ProcessInfo.processInfo.operatingSystemVersion.majorVersion >= 26
    }

    mutating func validate() throws {
        // Validate batch size
        if batchSize < 1 || batchSize > 1000 {
            throw ValidationError("--batch-size must be between 1 and 1000 (got \(batchSize))")
        }

        // Validate timeout
        if timeout < 1 || timeout > 3600 {
            throw ValidationError("--timeout must be between 1 and 3600 seconds (got \(timeout))")
        }

        // Early Python validation - fail fast if Python 3 is not available
        guard findPython3() != nil else {
            throw ValidationError("Python 3 not found. Install Python 3 or set PYTHON3 environment variable.")
        }
    }

    // Lock info for stale detection
    private struct LockInfo: Codable {
        let pid: Int32
        let startTime: Date
        let command: String

        var isStale: Bool {
            // Check if PID is still running
            if kill(pid, 0) != 0 && errno == ESRCH {
                return true  // Process doesn't exist
            }
            return false
        }

        var ageDescription: String {
            let age = Date().timeIntervalSince(startTime)
            if age < 60 {
                return "\(Int(age))s ago"
            } else if age < 3600 {
                return "\(Int(age / 60))m ago"
            } else {
                return "\(Int(age / 3600))h ago"
            }
        }
    }

    func run() throws {
        let startTime = Date()

        // Determine output destinations based on --json-summary
        let useStdoutForJson = jsonSummary == "-"
        let logOutput: (String) -> Void = useStdoutForJson
            ? { msg in FileHandle.standardError.write("\(msg)\n".data(using: .utf8)!) }
            : { msg in print(msg) }

        func log(_ message: String) {
            logOutput(message)
        }

        func verboseLog(_ message: String) {
            if verbose {
                logOutput("[verbose] \(message)")
            }
        }

        log("docx2pages v\(Self.version)")
        log("================")

        // Acquire lock unless --no-lock
        if !noLock {
            try acquireLock(blocking: !noWait)
            verboseLog("Acquired conversion lock")
        }

        defer {
            if !noLock {
                releaseLock()
            }
        }

        // Validate inputs
        let inputURL = URL(fileURLWithPath: input)
        let outputURL = URL(fileURLWithPath: output)
        let templateURL = URL(fileURLWithPath: template)

        guard FileManager.default.fileExists(atPath: inputURL.path) else {
            throw ValidationError("Input file not found: \(input)")
        }

        guard FileManager.default.fileExists(atPath: templateURL.path) else {
            throw ValidationError("Template file not found: \(template)")
        }

        guard input.lowercased().hasSuffix(".docx") else {
            throw ValidationError("Input must be a .docx file")
        }

        guard output.lowercased().hasSuffix(".pages") else {
            throw ValidationError("Output must be a .pages file")
        }

        guard template.lowercased().hasSuffix(".pages") else {
            throw ValidationError("Template must be a .pages file")
        }

        // Ensure output parent directory exists
        let outputParent = outputURL.deletingLastPathComponent()
        if !FileManager.default.fileExists(atPath: outputParent.path) {
            verboseLog("Creating output directory: \(outputParent.path)")
            do {
                try FileManager.default.createDirectory(at: outputParent, withIntermediateDirectories: true)
            } catch {
                throw ValidationError("Cannot create output directory '\(outputParent.path)': \(error.localizedDescription)")
            }
        }

        // Check output exists
        if FileManager.default.fileExists(atPath: outputURL.path) {
            if overwrite {
                verboseLog("Output exists, will overwrite: \(output)")
            } else {
                throw ValidationError("Output file already exists: \(output). Use --overwrite to replace.")
            }
        }

        // Check for Pages app
        guard let pagesPath = findPagesApp() else {
            throw ValidationError("Pages.app not found. Please install Pages from the App Store.")
        }
        verboseLog("Found Pages at: \(pagesPath)")

        log("Input:    \(input)")
        log("Output:   \(output)")
        log("Template: \(template)")
        if strict {
            log("Mode:     strict (fail on pollution/fallback)")
        }
        log("")

        // Step 1: Parse DOCX
        log("Step 1: Parsing DOCX...")
        let parseResult = try parseDocx(inputURL: inputURL, verboseLog: verboseLog)

        // In strict mode, fail on severe parser warnings
        if strict {
            let severeWarnings = parseResult.stats.warnings.filter { warning in
                // These indicate structural problems that make conversion unreliable
                warning.contains("Invalid ZIP") ||
                warning.contains("invalid DOCX") ||
                warning.contains("No word/document.xml") ||
                warning.contains("Malformed") ||
                warning.contains("No body element")
            }
            if !severeWarnings.isEmpty {
                throw ValidationError("Strict mode: Parser encountered severe issues: \(severeWarnings.joined(separator: "; "))")
            }

            // Also fail if document appears empty but file is not
            if parseResult.blocks.isEmpty {
                let fileSize = try FileManager.default.attributesOfItem(atPath: inputURL.path)[.size] as? Int ?? 0
                if fileSize > 1000 {  // Minimal DOCX is ~1KB
                    throw ValidationError("Strict mode: Parser returned zero blocks from a non-trivial file (\(fileSize) bytes)")
                }
            }
        }

        // Print parsing stats
        printParseStats(parseResult.stats, log: log)

        // Determine which pipeline to use
        // Applying styles through Pages needs a scripting dictionary that offers them.
        let useHTMLPipeline = isMacOS26Plus && !forceText && !offersParagraphStyles(appPath: pagesPath)

        var writeResult: WriteResult
        var strictFailures: [String] = []
        let elapsed: Double

        if useHTMLPipeline {
            // HTML Pipeline: macOS 26+ workaround
            // Reads the template's styles from its file and applies them through HTML and RTF
            log("")
            log("Step 2: Generating HTML (macOS 26+ mode)...")

            let tempDir = FileManager.default.temporaryDirectory
            let pid = ProcessInfo.processInfo.processIdentifier
            let jsonFile = tempDir.appendingPathComponent("docx2pages_blocks_\(pid).json")
            let htmlFile = tempDir.appendingPathComponent("docx2pages_temp_\(pid).html")

            defer {
                try? FileManager.default.removeItem(at: jsonFile)
                try? FileManager.default.removeItem(at: htmlFile)
            }

            // Write blocks JSON for HTML writer
            let blocksData = try JSONEncoder().encode(parseResult)
            try blocksData.write(to: jsonFile)

            // Generate HTML from JSON
            let templateProblem = try runHTMLWriter(
                jsonPath: jsonFile, outputPath: htmlFile, template: templateURL, verboseLog: verboseLog)
            if let templateProblem = templateProblem {
                if strict {
                    throw ValidationError("Strict mode: \(templateProblem)")
                }
                log("Warning: \(templateProblem). Using default styles instead.")
            }

            log("")
            log("Step 3: Exporting to Pages...")

            // Export beside the destination. A refused or failed Pages import
            // must leave an earlier conversion intact, even with --overwrite.
            let staged = outputParent.appendingPathComponent(".docx2pages-\(UUID().uuidString).pages")
            defer { try? FileManager.default.removeItem(at: staged) }
            try runHTMLToPages(
                htmlPath: htmlFile, outputPath: staged, pagesApp: pagesPath, verboseLog: verboseLog)
            try safeMove(from: staged, to: outputURL, overwrite: overwrite)

            elapsed = Date().timeIntervalSince(startTime)

            // Create minimal write result for HTML pipeline
            writeResult = WriteResult(
                success: true,
                headingsWritten: parseResult.stats.headings.values.reduce(0, +),
                paragraphsWritten: parseResult.stats.paragraphs,
                listsWritten: parseResult.stats.lists.bulleted + parseResult.stats.lists.numbered,
                tablesWritten: parseResult.stats.tables.count
            )

            // Print HTML pipeline results
            log("")
            log("Pages Output (HTML mode):")
            log("-------------------------")
            log("  Headings:   \(writeResult.headingsWritten)")
            log("  Paragraphs: \(writeResult.paragraphsWritten)")
            log("  Lists:      \(writeResult.listsWritten)")
            log("  Tables:     \(writeResult.tablesWritten)")
            log("")
            log(templateProblem == nil
                ? "Note: Template fonts, sizes and colors applied"
                : "Note: Semantic HTML styling applied (not template styles)")

        } else {
            // Standard JXA Pipeline: macOS 12-15 or --force-text mode

            // Step 2: Copy template to TEMP output (atomic write pattern)
            log("")
            log("Step 2: Preparing output from template...")
            let tempOutputURL = try prepareTempOutput(from: templateURL, finalOutput: outputURL)
            verboseLog("Temp output: \(tempOutputURL.path)")

            // Step 3: Write to Pages (opens the temp copy)
            log("")
            log("Step 3: Writing to Pages document...")

            do {
                writeResult = try writeToPagesDocument(
                    blocks: parseResult,
                    outputURL: tempOutputURL,
                    verboseLog: verboseLog
                )
            } catch {
                // Clean up temp file on failure
                try? FileManager.default.removeItem(at: tempOutputURL)
                throw error
            }

            // Step 4: Validate results

            // Check style pollution
            if !writeResult.pollutingStyles.isEmpty {
                let msg = "Style pollution: \(writeResult.pollutingStyles.joined(separator: ", "))"
                if strict {
                    strictFailures.append(msg)
                }
            }

            // Check table fallback
            if writeResult.tableFallbackCount > 0 {
                let msg = "Table fallback: \(writeResult.tableFallbackCount) table(s) rendered as text"
                if strict {
                    strictFailures.append(msg)
                }
            }

            // Check list fallback (only if lists exist)
            let hasLists = parseResult.stats.lists.bulleted + parseResult.stats.lists.numbered > 0
            if hasLists && !writeResult.listStyleUsed {
                let msg = "List fallback: lists rendered as formatted text (no list styles in template)"
                if strict {
                    strictFailures.append(msg)
                }
            }

            // Print write results
            printWriteResults(writeResult, strict: strict, log: log)

            // Step 5: Atomic move to final location
            elapsed = Date().timeIntervalSince(startTime)

            if strictFailures.isEmpty {
                log("")
                log("Step 4: Finalizing output...")
                try safeMove(from: tempOutputURL, to: outputURL, overwrite: overwrite)
                verboseLog("Safely moved to: \(output)")
            } else {
                // Clean up temp on strict failure
                try? FileManager.default.removeItem(at: tempOutputURL)

                log("")
                log("✗ Strict mode failures:")
                for failure in strictFailures {
                    log("  • \(failure)")
                }
            }
        }

        let finalSuccess = strictFailures.isEmpty
        let finalError: String? = strictFailures.isEmpty ? nil : "Strict mode: \(strictFailures.count) failure(s) detected"

        log("")
        log(String(format: "Completed in %.2f seconds", elapsed))
        if finalSuccess {
            log("Output: \(output)")
        }

        // Write JSON summary if requested
        if let summaryPath = jsonSummary {
            let summary = JSONSummary(
                toolVersion: Self.version,
                input: input,
                output: output,
                template: template,
                strict: strict,
                parseStats: parseResult.stats,
                writeResult: writeResult,
                elapsedSeconds: elapsed,
                success: finalSuccess,
                error: finalError
            )

            let encoder = JSONEncoder()
            encoder.outputFormatting = [.prettyPrinted, .sortedKeys]
            let jsonData = try encoder.encode(summary)

            if summaryPath == "-" {
                // Write to stdout
                print(String(data: jsonData, encoding: .utf8)!)
            } else {
                // Write to file
                try jsonData.write(to: URL(fileURLWithPath: summaryPath))
                log("JSON summary written to: \(summaryPath)")
            }
        }

        if !finalSuccess {
            throw ValidationError(finalError!)
        }
    }

    /// Whether the scripting dictionary of the given Pages app mentions paragraph styles.
    private func offersParagraphStyles(appPath: String) -> Bool {
        let bundle = Bundle(path: appPath)
        guard let name = bundle?.object(forInfoDictionaryKey: "OSAScriptingDefinition") as? String,
              let url = bundle?.url(forResource: name, withExtension: nil),
              let dictionary = try? String(contentsOf: url, encoding: .utf8) else {
            return false
        }
        return dictionary.contains("\"paragraph style\"")
    }

    private func findPagesApp() -> String? {
        // The app's file name varies between editions, so ask by bundle identifier first.
        for identifier in ["com.apple.Pages", "com.apple.iWork.Pages"] {
            if let url = NSWorkspace.shared.urlForApplication(withBundleIdentifier: identifier) {
                return url.path
            }
        }

        let possiblePaths = [
            "/Applications/Pages.app",
            "/System/Applications/Pages.app",
            NSHomeDirectory() + "/Applications/Pages.app"
        ]

        for path in possiblePaths {
            if FileManager.default.fileExists(atPath: path) {
                return path
            }
        }

        return nil
    }

    private func findPython3() -> String? {
        // Priority 1: Check PYTHON3 environment variable
        if let envPython = ProcessInfo.processInfo.environment["PYTHON3"],
           FileManager.default.fileExists(atPath: envPython) {
            return envPython
        }

        // Priority 2: Use 'which python3' to find it in PATH
        let whichProcess = Process()
        whichProcess.executableURL = URL(fileURLWithPath: "/usr/bin/which")
        whichProcess.arguments = ["python3"]

        let pipe = Pipe()
        whichProcess.standardOutput = pipe
        whichProcess.standardError = FileHandle.nullDevice

        do {
            try whichProcess.run()
            whichProcess.waitUntilExit()

            if whichProcess.terminationStatus == 0 {
                let data = pipe.fileHandleForReading.readDataToEndOfFile()
                if let path = String(data: data, encoding: .utf8)?.trimmingCharacters(in: .whitespacesAndNewlines),
                   !path.isEmpty {
                    return path
                }
            }
        } catch {
            // Fall through to hardcoded paths
        }

        // Priority 3: Common hardcoded locations as fallback
        let possiblePaths = [
            "/opt/homebrew/bin/python3",      // Apple Silicon Homebrew
            "/usr/local/bin/python3",          // Intel Homebrew
            "/usr/bin/python3",                // System Python
            "/Library/Frameworks/Python.framework/Versions/Current/bin/python3"
        ]

        for path in possiblePaths {
            if FileManager.default.fileExists(atPath: path) {
                return path
            }
        }

        return nil
    }

    /// Runs a process with a timeout, killing it if it exceeds the limit.
    private func runWithTimeout(_ process: Process, timeout: TimeInterval, processName: String) throws -> Int32 {
        try process.run()

        let timeoutWorkItem = DispatchWorkItem {
            if process.isRunning {
                process.terminate()
                Thread.sleep(forTimeInterval: 0.5)
                if process.isRunning {
                    kill(process.processIdentifier, SIGKILL)
                }
            }
        }

        DispatchQueue.global().asyncAfter(deadline: .now() + timeout, execute: timeoutWorkItem)
        process.waitUntilExit()
        timeoutWorkItem.cancel()

        // Check if we terminated due to timeout (SIGTERM=15, SIGKILL=9 shows as 137)
        if process.terminationStatus == 15 || process.terminationStatus == 137 || process.terminationStatus == 9 {
            throw ValidationError("\(processName) timed out after \(Int(timeout)) seconds")
        }

        return process.terminationStatus
    }

    private func acquireLock(blocking: Bool) throws {
        let lockPath = "/tmp/docx2pages.lock"

        // Try atomic creation first (O_EXCL ensures only one process creates)
        var fd = open(lockPath, O_CREAT | O_EXCL | O_RDWR, 0o644)

        if fd < 0 && errno == EEXIST {
            // Lock file already exists - open existing file
            fd = open(lockPath, O_RDWR)
        }

        guard fd >= 0 else {
            let errorMsg = String(cString: strerror(errno))
            throw ValidationError("Could not open lock file '\(lockPath)': \(errorMsg)")
        }

        // Try non-blocking first to check for stale locks
        var result = flock(fd, LOCK_EX | LOCK_NB)

        if result != 0 && errno == EWOULDBLOCK {
            // Lock is held - check if it's stale
            if let existingLock = readLockInfo(fd: fd), existingLock.isStale {
                // Stale lock detected - force release
                FileHandle.standardError.write(
                    "Clearing stale lock from PID \(existingLock.pid) (started \(existingLock.ageDescription))\n".data(using: .utf8)!
                )
                // Truncate and retry
                ftruncate(fd, 0)
                result = flock(fd, LOCK_EX | LOCK_NB)
            }
        }

        if result != 0 && errno == EWOULDBLOCK {
            // Still can't get lock
            if blocking {
                // Show waiting message with lock holder info
                if let info = readLockInfo(fd: fd) {
                    FileHandle.standardError.write(
                        "Waiting for lock held by PID \(info.pid) (started \(info.ageDescription))...\n".data(using: .utf8)!
                    )
                }
                result = flock(fd, LOCK_EX)  // Blocking wait
            } else {
                close(fd)
                if let info = readLockInfo(fd: fd) {
                    throw ValidationError(
                        "Lock held by PID \(info.pid) (started \(info.ageDescription)). " +
                        "Use without --no-wait to wait, or use --no-lock to skip."
                    )
                }
                throw ValidationError(
                    "Another docx2pages process is running. " +
                    "Use without --no-wait to wait, or use --no-lock to skip locking."
                )
            }
        }

        if result != 0 {
            close(fd)
            throw ValidationError("Could not acquire lock: \(String(cString: strerror(errno)))")
        }

        // Write our lock info
        writeLockInfo(fd: fd)

        Docx2Pages.lockFd = fd
    }

    private func readLockInfo(fd: Int32) -> LockInfo? {
        // Seek to beginning
        lseek(fd, 0, SEEK_SET)

        // Read up to 1KB
        var buffer = [UInt8](repeating: 0, count: 1024)
        let bytesRead = read(fd, &buffer, buffer.count)

        guard bytesRead > 0 else { return nil }

        let data = Data(buffer.prefix(Int(bytesRead)))
        let decoder = JSONDecoder()
        decoder.dateDecodingStrategy = .iso8601
        return try? decoder.decode(LockInfo.self, from: data)
    }

    private func writeLockInfo(fd: Int32) {
        let info = LockInfo(
            pid: getpid(),
            startTime: Date(),
            command: CommandLine.arguments.joined(separator: " ")
        )

        let encoder = JSONEncoder()
        encoder.dateEncodingStrategy = .iso8601
        guard let data = try? encoder.encode(info) else { return }

        // Seek to beginning and truncate
        lseek(fd, 0, SEEK_SET)
        ftruncate(fd, 0)

        // Write lock info
        data.withUnsafeBytes { ptr in
            _ = write(fd, ptr.baseAddress, data.count)
        }
    }

    private func releaseLock() {
        if Docx2Pages.lockFd >= 0 {
            // Clear lock file content before releasing
            ftruncate(Docx2Pages.lockFd, 0)
            flock(Docx2Pages.lockFd, LOCK_UN)
            close(Docx2Pages.lockFd)
            Docx2Pages.lockFd = -1
        }
    }

    private func prepareTempOutput(from template: URL, finalOutput: URL) throws -> URL {
        let fm = FileManager.default

        // Create unique temp path with PID and UUID to prevent collisions
        // Keep .pages extension for macOS 26+ JXA compatibility
        let pid = ProcessInfo.processInfo.processIdentifier
        let uuid = UUID().uuidString.prefix(8)
        let tempName = ".\(finalOutput.deletingPathExtension().lastPathComponent).\(pid).\(uuid).pages"
        let tempURL = finalOutput.deletingLastPathComponent().appendingPathComponent(tempName)

        // Remove existing temp if present
        if fm.fileExists(atPath: tempURL.path) {
            try fm.removeItem(at: tempURL)
        }

        // Copy template to temp location
        try fm.copyItem(at: template, to: tempURL)

        return tempURL
    }

    private func safeMove(from source: URL, to destination: URL, overwrite: Bool) throws {
        let fm = FileManager.default

        if fm.fileExists(atPath: destination.path) && overwrite {
            // Safe overwrite: backup existing, move new, remove backup
            // This avoids the gap where destination is deleted but move hasn't happened
            let backupName = ".docx2pages-\(UUID().uuidString).backup"
            let backupURL = destination.deletingLastPathComponent().appendingPathComponent(backupName)

            // Move existing to backup
            try fm.moveItem(at: destination, to: backupURL)

            do {
                // Move temp to destination
                try fm.moveItem(at: source, to: destination)
                // Success - remove backup
                try? fm.removeItem(at: backupURL)
            } catch {
                // Restore from backup on failure
                try? fm.moveItem(at: backupURL, to: destination)
                throw error
            }
        } else {
            // No existing file or not overwriting
            try fm.moveItem(at: source, to: destination)
        }
    }

    private func parseDocx(inputURL: URL, verboseLog: (String) -> Void) throws -> ParseResult {
        // Find Python 3
        guard let python3Path = findPython3() else {
            throw ValidationError("Python 3 not found. Install Python 3 or set PYTHON3 environment variable.")
        }
        verboseLog("Using Python: \(python3Path)")

        // Find the Python parser script
        let scriptPath = findScript("parse_docx.py")

        guard let scriptPath = scriptPath else {
            throw ValidationError("Could not find parse_docx.py script")
        }

        verboseLog("Using parser: \(scriptPath)")

        // Create temp file for output
        let tempDir = FileManager.default.temporaryDirectory
        let blocksFile = tempDir.appendingPathComponent("docx2pages_blocks_\(ProcessInfo.processInfo.processIdentifier).json")

        defer {
            try? FileManager.default.removeItem(at: blocksFile)
        }

        // Run Python parser with timeout
        let process = Process()
        process.executableURL = URL(fileURLWithPath: python3Path)
        process.arguments = [scriptPath, inputURL.path, "-o", blocksFile.path]

        if verbose {
            process.arguments?.append("-v")
        }

        if preserveBreaks {
            process.arguments?.append("--preserve-breaks")
        }

        let errorPipe = Pipe()
        process.standardError = errorPipe

        let status = try runWithTimeout(process, timeout: TimeInterval(timeout), processName: "DOCX parser")

        if status != 0 {
            let errorData = errorPipe.fileHandleForReading.readDataToEndOfFile()
            let errorMessage = String(data: errorData, encoding: .utf8) ?? "Unknown error"
            throw ValidationError("DOCX parsing failed: \(errorMessage)")
        }

        // Read the JSON output
        let jsonData = try Data(contentsOf: blocksFile)
        let result = try JSONDecoder().decode(ParseResult.self, from: jsonData)

        return result
    }

    private func writeToPagesDocument(blocks: ParseResult, outputURL: URL, verboseLog: (String) -> Void) throws -> WriteResult {
        // Find the JXA script
        let scriptPath = findScript("pages_writer.js")

        guard let scriptPath = scriptPath else {
            throw ValidationError("Could not find pages_writer.js script")
        }

        verboseLog("Using writer: \(scriptPath)")

        // Create temp file for blocks JSON
        let tempDir = FileManager.default.temporaryDirectory
        let pid = ProcessInfo.processInfo.processIdentifier
        let blocksFile = tempDir.appendingPathComponent("docx2pages_blocks_\(pid).json")

        defer {
            try? FileManager.default.removeItem(at: blocksFile)
        }

        // Write blocks JSON
        let blocksData = try JSONEncoder().encode(blocks)
        try blocksData.write(to: blocksFile)

        // Build arguments for pages_writer.js
        var args = [
            "-l", "JavaScript",
            scriptPath,
            "--doc", outputURL.path,
            "--json", blocksFile.path
        ]

        if strict {
            args.append("--strict")
        }

        if prefixDeepHeadings {
            args.append("--prefix-deep-headings")
        }

        if verbose {
            args.append("--verbose")
        }

        if let tableStyle = tableStyle {
            args.append("--table-style")
            args.append(tableStyle)
        }

        if batchSize != 50 {
            args.append("--batch-size")
            args.append(String(batchSize))
        }

        if forceText {
            args.append("--force-text")
        }

        // Run JXA script via osascript
        let process = Process()
        process.executableURL = URL(fileURLWithPath: "/usr/bin/osascript")
        process.arguments = args

        let outputPipe = Pipe()
        let errorPipe = Pipe()
        process.standardOutput = outputPipe
        process.standardError = errorPipe

        verboseLog("Running Pages automation...")

        _ = try runWithTimeout(process, timeout: TimeInterval(timeout), processName: "Pages automation")

        let outputData = outputPipe.fileHandleForReading.readDataToEndOfFile()
        let errorData = errorPipe.fileHandleForReading.readDataToEndOfFile()

        if verbose {
            if let errorOutput = String(data: errorData, encoding: .utf8), !errorOutput.isEmpty {
                for line in errorOutput.components(separatedBy: "\n") {
                    if !line.isEmpty {
                        verboseLog("[pages] \(line)")
                    }
                }
            }
        }

        guard let outputString = String(data: outputData, encoding: .utf8)?.trimmingCharacters(in: .whitespacesAndNewlines),
              !outputString.isEmpty else {
            throw ValidationError("Pages automation returned no output")
        }

        // Parse result JSON
        guard let resultData = outputString.data(using: .utf8) else {
            throw ValidationError("Could not parse Pages result")
        }

        do {
            let result = try JSONDecoder().decode(WriteResult.self, from: resultData)
            if !result.success {
                throw ValidationError("Pages automation failed: \(result.error ?? "Unknown error")")
            }
            return result
        } catch {
            verboseLog("Raw output: \(outputString)")
            throw ValidationError("Failed to parse Pages result: \(error)")
        }
    }

    // MARK: - HTML Pipeline (macOS 26+ workaround)

    /// Run the HTML writer to convert JSON blocks to HTML
    /// Returns a message if the template's styles could not be read and defaults were used.
    private func runHTMLWriter(
        jsonPath: URL, outputPath: URL, template: URL?, verboseLog: (String) -> Void
    ) throws -> String? {
        guard let python3Path = findPython3() else {
            throw ValidationError("Python 3 not found for HTML writer")
        }

        guard let scriptPath = findScript("html_writer.py") else {
            throw ValidationError("Could not find html_writer.py script")
        }

        verboseLog("Using HTML writer: \(scriptPath)")

        let process = Process()
        process.executableURL = URL(fileURLWithPath: python3Path)
        process.arguments = [scriptPath, jsonPath.path, outputPath.path] + (template.map { [$0.path] } ?? [])

        let errorPipe = Pipe()
        process.standardError = errorPipe
        // Standard output is reserved for --json-summary
        process.standardOutput = FileHandle.nullDevice

        let status = try runWithTimeout(process, timeout: TimeInterval(timeout), processName: "HTML writer")

        if status != 0 {
            let errorData = errorPipe.fileHandleForReading.readDataToEndOfFile()
            let errorMessage = String(data: errorData, encoding: .utf8) ?? "Unknown error"
            if status == 3, template != nil {
                // Only the template styles were unreadable: write the HTML with defaults
                _ = try runHTMLWriter(
                    jsonPath: jsonPath, outputPath: outputPath, template: nil, verboseLog: verboseLog)
                return errorMessage
                    .replacingOccurrences(of: "Error: ", with: "")
                    .trimmingCharacters(in: .whitespacesAndNewlines)
            }
            throw ValidationError("HTML generation failed: \(errorMessage)")
        }

        verboseLog("HTML written to: \(outputPath.path)")
        return nil
    }

    /// Run the HTML to Pages exporter
    private func runHTMLToPages(
        htmlPath: URL, outputPath: URL, pagesApp: String, verboseLog: (String) -> Void
    ) throws {
        guard let scriptPath = findScript("html_to_pages.js") else {
            throw ValidationError("Could not find html_to_pages.js script")
        }

        verboseLog("Using HTML exporter: \(scriptPath)")

        let process = Process()
        process.executableURL = URL(fileURLWithPath: "/usr/bin/osascript")
        process.arguments = ["-l", "JavaScript", scriptPath, htmlPath.path, outputPath.path, pagesApp]

        let outputPipe = Pipe()
        let errorPipe = Pipe()
        process.standardOutput = outputPipe
        process.standardError = errorPipe

        verboseLog("Opening HTML in Pages and exporting...")

        _ = try runWithTimeout(process, timeout: TimeInterval(timeout), processName: "HTML to Pages export")

        let outputData = outputPipe.fileHandleForReading.readDataToEndOfFile()

        guard let outputString = String(data: outputData, encoding: .utf8)?.trimmingCharacters(in: .whitespacesAndNewlines),
              !outputString.isEmpty else {
            throw ValidationError("HTML to Pages export returned no output")
        }

        // Parse result JSON
        guard let resultData = outputString.data(using: .utf8) else {
            throw ValidationError("Could not parse HTML export result")
        }

        struct ExportResult: Decodable {
            let success: Bool
            let error: String?
            let output: String?
        }

        do {
            let result = try JSONDecoder().decode(ExportResult.self, from: resultData)
            if !result.success {
                throw ValidationError("HTML to Pages export failed: \(result.error ?? "Unknown error")")
            }
            verboseLog("Exported to: \(result.output ?? outputPath.path)")
        } catch let error as ValidationError {
            throw error
        } catch {
            verboseLog("Raw output: \(outputString)")
            throw ValidationError("Failed to parse export result: \(error)")
        }
    }

    private func findScript(_ name: String) -> String? {
        var searchPaths: [String] = []

        // Priority 1: Explicit --scripts-dir if provided
        if let explicitDir = scriptsDir {
            let explicitPath = (explicitDir as NSString).appendingPathComponent(name)
            searchPaths.append(explicitPath)
        }

        // Priority 2: Relative to executable (for dist package: <exe>/../scripts/)
        if let executablePath = Bundle.main.executablePath {
            let execDir = (executablePath as NSString).deletingLastPathComponent
            let distPath = (execDir as NSString).appendingPathComponent("../scripts/\(name)")
            searchPaths.append(distPath)
        }

        // Priority 3: Development paths
        searchPaths.append(contentsOf: [
            // Development: relative to executable bundle
            Bundle.main.bundlePath + "/../scripts/\(name)",
            // Development: relative to working directory
            FileManager.default.currentDirectoryPath + "/scripts/\(name)",
            // Built product with resources
            Bundle.main.resourcePath.map { $0 + "/scripts/\(name)" },
            // Homebrew style installation
            "/usr/local/share/docx2pages/scripts/\(name)",
            // User installation
            NSHomeDirectory() + "/.docx2pages/scripts/\(name)"
        ].compactMap { $0 })

        for path in searchPaths {
            // Normalize path to resolve ../ components
            let normalizedPath = (path as NSString).standardizingPath
            if FileManager.default.fileExists(atPath: normalizedPath) {
                return normalizedPath
            }
        }

        return nil
    }

    private func printParseStats(_ stats: ParseStats, log: (String) -> Void) {
        log("")
        log("Document Structure:")
        log("-------------------")

        // Headings
        var totalHeadings = 0
        if let title = stats.headings["title"], title > 0 {
            log("  Title:      \(title)")
            totalHeadings += title
        }
        if let subtitle = stats.headings["subtitle"], subtitle > 0 {
            log("  Subtitle:   \(subtitle)")
            totalHeadings += subtitle
        }
        for level in 1...9 {
            let key = "level_\(level)"
            if let count = stats.headings[key], count > 0 {
                log("  Heading \(level):  \(count)")
                totalHeadings += count
            }
        }
        if totalHeadings > 0 {
            log("  Total:      \(totalHeadings) headings")
        }

        // Paragraphs
        if stats.paragraphs > 0 {
            log("  Paragraphs: \(stats.paragraphs)")
        }

        // Lists
        let totalLists = stats.lists.bulleted + stats.lists.numbered
        if totalLists > 0 {
            log("  Lists:      \(totalLists) (\(stats.lists.bulleted) bulleted, \(stats.lists.numbered) numbered)")
        }

        // Tables
        if stats.tables.count > 0 {
            log("  Tables:     \(stats.tables.count) (max \(stats.tables.maxRows)×\(stats.tables.maxCols))")
        }

        // Breaks dropped
        if stats.droppedBreaks > 0 {
            log("  Breaks:     \(stats.droppedBreaks) dropped")
        }

        // Warnings
        if !stats.warnings.isEmpty {
            log("")
            log("Warnings:")
            for warning in stats.warnings {
                log("  ⚠ \(warning)")
            }
        }
    }

    private func printWriteResults(_ result: WriteResult, strict: Bool, log: (String) -> Void) {
        log("")
        log("Pages Output:")
        log("-------------")
        log("  Headings:   \(result.headingsWritten)")
        log("  Paragraphs: \(result.paragraphsWritten)")
        log("  Lists:      \(result.listsWritten)")
        log("  Tables:     \(result.tablesWritten)")

        if result.listStyleUsed {
            log("  List mode:  native styles")
        } else if result.listsWritten > 0 {
            log("  List mode:  text fallback")
        }

        if result.tableFallbackCount > 0 {
            log("  Table mode: \(result.tableFallbackCount) fell back to text")
        }

        if !result.stylesUsed.isEmpty {
            log("")
            log("Styles Applied:")
            for style in result.stylesUsed.sorted() {
                log("  • \(style)")
            }
        }

        // Report unused baseline styles (informational)
        if !result.unusedBaselineStyles.isEmpty {
            log("")
            log("Unused Template Styles:")
            for style in result.unusedBaselineStyles.sorted().prefix(5) {
                log("  • \(style)")
            }
            if result.unusedBaselineStyles.count > 5 {
                log("  ... and \(result.unusedBaselineStyles.count - 5) more")
            }
        }

        // Check for style pollution
        if !result.pollutingStyles.isEmpty {
            log("")
            if strict {
                log("✗ Style Pollution (strict mode will fail):")
            } else {
                log("⚠ Style Pollution Detected:")
            }
            for style in result.pollutingStyles.sorted() {
                log("  • \(style)")
            }
        } else if !result.baselineStyles.isEmpty {
            log("")
            log("✓ No style pollution detected")
        }

        if !result.warnings.isEmpty {
            log("")
            log("Warnings:")
            for warning in result.warnings {
                log("  ⚠ \(warning)")
            }
        }
    }
}

// MARK: - Models

struct ParseResult: Codable {
    let blocks: [Block]
    let stats: ParseStats
}

struct Block: Codable {
    let type: String
    let text: String?
    let level: Int?
    let ordered: Bool?
    let items: [ListItem]?
    // A merged cell continuation is JSON null. Both writers leave that cell blank.
    let rows: [[String?]]?
    let merges: [TableMerge]?
}

struct TableMerge: Codable {
    let row: Int
    let col: Int
    let rowspan: Int
    let colspan: Int
}

struct ListItem: Codable {
    let text: String
    let level: Int?
}

struct ParseStats: Codable {
    let headings: [String: Int]
    let paragraphs: Int
    let lists: ListStats
    let tables: TableStats
    let warnings: [String]
    let droppedBreaks: Int

    enum CodingKeys: String, CodingKey {
        case headings
        case paragraphs
        case lists
        case tables
        case warnings
        case droppedBreaks = "dropped_breaks"
    }

    init(from decoder: Decoder) throws {
        let container = try decoder.container(keyedBy: CodingKeys.self)
        headings = try container.decode([String: Int].self, forKey: .headings)
        paragraphs = try container.decode(Int.self, forKey: .paragraphs)
        lists = try container.decode(ListStats.self, forKey: .lists)
        tables = try container.decode(TableStats.self, forKey: .tables)
        warnings = try container.decode([String].self, forKey: .warnings)
        droppedBreaks = try container.decodeIfPresent(Int.self, forKey: .droppedBreaks) ?? 0
    }
}

struct ListStats: Codable {
    let bulleted: Int
    let numbered: Int
}

struct TableStats: Codable {
    let count: Int
    let maxRows: Int
    let maxCols: Int

    enum CodingKeys: String, CodingKey {
        case count
        case maxRows = "max_rows"
        case maxCols = "max_cols"
    }
}

struct WriteResult: Codable {
    let success: Bool
    let error: String?
    let headingsWritten: Int
    let paragraphsWritten: Int
    let listsWritten: Int
    let tablesWritten: Int
    let tableFallbackCount: Int
    let warnings: [String]
    let baselineStyles: [String]
    let finalStyles: [String]
    let stylesUsed: [String]
    let pollutingStyles: [String]
    let unusedBaselineStyles: [String]
    let listStyleUsed: Bool

    init(from decoder: Decoder) throws {
        let container = try decoder.container(keyedBy: CodingKeys.self)
        success = try container.decode(Bool.self, forKey: .success)
        error = try container.decodeIfPresent(String.self, forKey: .error)
        headingsWritten = try container.decodeIfPresent(Int.self, forKey: .headingsWritten) ?? 0
        paragraphsWritten = try container.decodeIfPresent(Int.self, forKey: .paragraphsWritten) ?? 0
        listsWritten = try container.decodeIfPresent(Int.self, forKey: .listsWritten) ?? 0
        tablesWritten = try container.decodeIfPresent(Int.self, forKey: .tablesWritten) ?? 0
        tableFallbackCount = try container.decodeIfPresent(Int.self, forKey: .tableFallbackCount) ?? 0
        warnings = try container.decodeIfPresent([String].self, forKey: .warnings) ?? []
        baselineStyles = try container.decodeIfPresent([String].self, forKey: .baselineStyles) ?? []
        finalStyles = try container.decodeIfPresent([String].self, forKey: .finalStyles) ?? []
        stylesUsed = try container.decodeIfPresent([String].self, forKey: .stylesUsed) ?? []
        pollutingStyles = try container.decodeIfPresent([String].self, forKey: .pollutingStyles) ?? []
        unusedBaselineStyles = try container.decodeIfPresent([String].self, forKey: .unusedBaselineStyles) ?? []
        listStyleUsed = try container.decodeIfPresent(Bool.self, forKey: .listStyleUsed) ?? false
    }

    enum CodingKeys: String, CodingKey {
        case success
        case error
        case headingsWritten
        case paragraphsWritten
        case listsWritten
        case tablesWritten
        case tableFallbackCount
        case warnings
        case baselineStyles
        case finalStyles
        case stylesUsed
        case pollutingStyles
        case unusedBaselineStyles
        case listStyleUsed
    }

    /// Convenience initializer for HTML pipeline (minimal result)
    init(success: Bool, headingsWritten: Int, paragraphsWritten: Int, listsWritten: Int, tablesWritten: Int) {
        self.success = success
        self.error = nil
        self.headingsWritten = headingsWritten
        self.paragraphsWritten = paragraphsWritten
        self.listsWritten = listsWritten
        self.tablesWritten = tablesWritten
        self.tableFallbackCount = 0
        self.warnings = []
        self.baselineStyles = []
        self.finalStyles = []
        self.stylesUsed = []
        self.pollutingStyles = []
        self.unusedBaselineStyles = []
        self.listStyleUsed = true  // HTML uses semantic list tags
    }
}

struct JSONSummary: Codable {
    let toolVersion: String
    let input: String
    let output: String
    let template: String
    let strict: Bool
    let parseStats: ParseStats
    let writeResult: WriteResultSummary
    let elapsedSeconds: Double
    let success: Bool
    let error: String?
}

struct WriteResultSummary: Codable {
    let headingsWritten: Int
    let paragraphsWritten: Int
    let listsWritten: Int
    let tablesWritten: Int
    let tableFallbackCount: Int
    let warnings: [String]
    let stylesUsed: [String]
    let pollutingStyles: [String]
    let unusedBaselineStyles: [String]
    let listStyleUsed: Bool

    init(from result: WriteResult) {
        self.headingsWritten = result.headingsWritten
        self.paragraphsWritten = result.paragraphsWritten
        self.listsWritten = result.listsWritten
        self.tablesWritten = result.tablesWritten
        self.tableFallbackCount = result.tableFallbackCount
        self.warnings = result.warnings
        self.stylesUsed = result.stylesUsed
        self.pollutingStyles = result.pollutingStyles
        self.unusedBaselineStyles = result.unusedBaselineStyles
        self.listStyleUsed = result.listStyleUsed
    }
}

extension JSONSummary {
    init(toolVersion: String, input: String, output: String, template: String,
         strict: Bool, parseStats: ParseStats, writeResult: WriteResult,
         elapsedSeconds: Double, success: Bool, error: String?) {
        self.toolVersion = toolVersion
        self.input = input
        self.output = output
        self.template = template
        self.strict = strict
        self.parseStats = parseStats
        self.writeResult = WriteResultSummary(from: writeResult)
        self.elapsedSeconds = elapsedSeconds
        self.success = success
        self.error = error
    }
}

struct ValidationError: Error, CustomStringConvertible {
    let message: String

    init(_ message: String) {
        self.message = message
    }

    var description: String { message }
}
