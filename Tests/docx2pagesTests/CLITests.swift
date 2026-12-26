import XCTest
import Foundation

/// Integration tests for the docx2pages CLI.
/// These tests invoke the compiled binary and verify CLI behavior.
final class CLITests: XCTestCase {

    /// Path to the built binary
    var binaryPath: String {
        // During `swift test`, the binary is in .build/debug/
        let debugPath = URL(fileURLWithPath: #file)
            .deletingLastPathComponent()
            .deletingLastPathComponent()
            .deletingLastPathComponent()
            .appendingPathComponent(".build/debug/docx2pages")
        return debugPath.path
    }

    /// Run the CLI with arguments and return (stdout, stderr, exitCode)
    func runCLI(_ args: [String]) throws -> (stdout: String, stderr: String, exitCode: Int32) {
        let process = Process()
        process.executableURL = URL(fileURLWithPath: binaryPath)
        process.arguments = args

        let stdoutPipe = Pipe()
        let stderrPipe = Pipe()
        process.standardOutput = stdoutPipe
        process.standardError = stderrPipe

        try process.run()
        process.waitUntilExit()

        let stdoutData = stdoutPipe.fileHandleForReading.readDataToEndOfFile()
        let stderrData = stderrPipe.fileHandleForReading.readDataToEndOfFile()

        let stdout = String(data: stdoutData, encoding: .utf8) ?? ""
        let stderr = String(data: stderrData, encoding: .utf8) ?? ""

        return (stdout, stderr, process.terminationStatus)
    }

    // MARK: - Version Tests

    func testVersionFlag() throws {
        // Skip if binary doesn't exist (not built yet)
        guard FileManager.default.fileExists(atPath: binaryPath) else {
            throw XCTSkip("Binary not built yet. Run 'swift build' first.")
        }

        let result = try runCLI(["--version"])

        // Version should be in output (either stdout or combined)
        let combined = result.stdout + result.stderr
        XCTAssertTrue(combined.contains("1."), "Version output should contain version number")
    }

    // MARK: - Help Tests

    func testHelpFlag() throws {
        guard FileManager.default.fileExists(atPath: binaryPath) else {
            throw XCTSkip("Binary not built yet. Run 'swift build' first.")
        }

        let result = try runCLI(["--help"])

        let combined = result.stdout + result.stderr
        XCTAssertTrue(combined.contains("--input"), "Help should mention --input flag")
        XCTAssertTrue(combined.contains("--output"), "Help should mention --output flag")
        XCTAssertTrue(combined.contains("--template"), "Help should mention --template flag")
        XCTAssertTrue(combined.contains("--force-text"), "Help should mention --force-text flag")
        XCTAssertTrue(combined.contains("--timeout"), "Help should mention --timeout flag")
    }

    // MARK: - Validation Tests

    func testMissingRequiredArgs() throws {
        guard FileManager.default.fileExists(atPath: binaryPath) else {
            throw XCTSkip("Binary not built yet. Run 'swift build' first.")
        }

        let result = try runCLI([])

        // Should fail with non-zero exit code
        XCTAssertNotEqual(result.exitCode, 0, "Should fail without required args")

        // Should mention missing argument
        let combined = result.stdout + result.stderr
        XCTAssertTrue(
            combined.contains("--input") || combined.contains("Missing"),
            "Error should mention missing input argument"
        )
    }

    func testInvalidBatchSize() throws {
        guard FileManager.default.fileExists(atPath: binaryPath) else {
            throw XCTSkip("Binary not built yet. Run 'swift build' first.")
        }

        // Test batch-size below minimum
        let result = try runCLI([
            "--input", "/tmp/fake.docx",
            "--output", "/tmp/fake.pages",
            "--template", "/tmp/fake.pages",
            "--batch-size", "0"
        ])

        XCTAssertNotEqual(result.exitCode, 0, "Should fail with invalid batch-size")
        let combined = result.stdout + result.stderr
        XCTAssertTrue(
            combined.contains("batch-size") || combined.contains("between"),
            "Error should mention batch-size constraint"
        )
    }

    func testInvalidTimeout() throws {
        guard FileManager.default.fileExists(atPath: binaryPath) else {
            throw XCTSkip("Binary not built yet. Run 'swift build' first.")
        }

        // Test timeout above maximum
        let result = try runCLI([
            "--input", "/tmp/fake.docx",
            "--output", "/tmp/fake.pages",
            "--template", "/tmp/fake.pages",
            "--timeout", "9999"
        ])

        XCTAssertNotEqual(result.exitCode, 0, "Should fail with invalid timeout")
        let combined = result.stdout + result.stderr
        XCTAssertTrue(
            combined.contains("timeout") || combined.contains("between"),
            "Error should mention timeout constraint"
        )
    }

    func testNonexistentInputFile() throws {
        guard FileManager.default.fileExists(atPath: binaryPath) else {
            throw XCTSkip("Binary not built yet. Run 'swift build' first.")
        }

        let result = try runCLI([
            "--input", "/tmp/definitely-does-not-exist-12345.docx",
            "--output", "/tmp/out.pages",
            "--template", "/tmp/template.pages"
        ])

        XCTAssertNotEqual(result.exitCode, 0, "Should fail with nonexistent input")
        let combined = result.stdout + result.stderr
        XCTAssertTrue(
            combined.lowercased().contains("not found") || combined.lowercased().contains("does not exist"),
            "Error should mention file not found"
        )
    }

    func testWrongInputExtension() throws {
        guard FileManager.default.fileExists(atPath: binaryPath) else {
            throw XCTSkip("Binary not built yet. Run 'swift build' first.")
        }

        // Create temporary files - both input and template need to exist for extension check
        let tempDir = FileManager.default.temporaryDirectory
        let inputFile = tempDir.appendingPathComponent("test_\(UUID().uuidString).txt")
        let templateFile = tempDir.appendingPathComponent("test_\(UUID().uuidString).pages")

        try "test".write(to: inputFile, atomically: true, encoding: .utf8)
        try "test".write(to: templateFile, atomically: true, encoding: .utf8)
        defer {
            try? FileManager.default.removeItem(at: inputFile)
            try? FileManager.default.removeItem(at: templateFile)
        }

        let result = try runCLI([
            "--input", inputFile.path,
            "--output", "/tmp/out.pages",
            "--template", templateFile.path
        ])

        XCTAssertNotEqual(result.exitCode, 0, "Should fail with wrong extension")
        let combined = result.stdout + result.stderr
        XCTAssertTrue(
            combined.contains(".docx") || combined.contains("Input must be"),
            "Error should mention .docx requirement"
        )
    }

    // MARK: - Template Style Tests

    /// Runs a conversion with the exporter replaced by one that saves the generated
    /// document as is, so Pages is found but never opened.
    private func convertWithoutPages(
        template: Data, extraArgs: [String] = [], refuseExport: Bool = false, fixture: String = "minimal"
    )
        throws -> (result: (stdout: String, stderr: String, exitCode: Int32), written: String?) {
        guard FileManager.default.fileExists(atPath: binaryPath) else {
            throw XCTSkip("Binary not built yet. Run 'swift build' first.")
        }
        guard ProcessInfo.processInfo.operatingSystemVersion.majorVersion >= 26 else {
            throw XCTSkip("The HTML pipeline is used on macOS 26 and later")
        }

        let files = FileManager.default
        let root = URL(fileURLWithPath: #file)
            .deletingLastPathComponent().deletingLastPathComponent().deletingLastPathComponent()
        let work = files.temporaryDirectory.appendingPathComponent("docx2pages_\(UUID().uuidString)")
        let scripts = work.appendingPathComponent("scripts")
        try files.createDirectory(at: scripts, withIntermediateDirectories: true)
        defer { try? files.removeItem(at: work) }

        for name in ["parse_docx.py", "html_writer.py", "template_styles.py"] {
            try files.copyItem(at: root.appendingPathComponent("scripts/\(name)"),
                               to: scripts.appendingPathComponent(name))
        }
        try """
            function run(argv) {
                if (!argv[2] || !argv[2].endsWith('.app')) {
                    return JSON.stringify({success: false, error: 'missing Pages app path'});
                }
                if (\(refuseExport)) {
                    return JSON.stringify({success: false, error: 'test refused export'});
                }
                const text = $.NSString.stringWithContentsOfFileEncodingError(argv[0], 4, null);
                text.writeToFileAtomicallyEncodingError(argv[1], true, 4, null);
                return JSON.stringify({ success: true, output: argv[1] });
            }
            """.write(to: scripts.appendingPathComponent("html_to_pages.js"),
                      atomically: true, encoding: .utf8)

        let templateFile = work.appendingPathComponent("template.pages")
        try template.write(to: templateFile)
        let output = work.appendingPathComponent("out.pages")
        if refuseExport {
            try "original document".write(to: output, atomically: true, encoding: .utf8)
        }
        let result = try runCLI([
            "--input", root.appendingPathComponent("fixtures/\(fixture).docx").path,
            "--output", output.path,
            "--template", templateFile.path,
            "--scripts-dir", scripts.path,
            "--no-lock"
        ] + extraArgs)

        let combined = result.stdout + result.stderr
        if combined.contains("Pages.app not found") || combined.contains("defusedxml not installed") {
            throw XCTSkip("Needs Pages and the Python package defusedxml")
        }
        return (result, try? String(contentsOf: output, encoding: .utf8))
    }

    func testTemplateStylesAreApplied() throws {
        // One uncompressed archive member: a 'Body' style in Georgia, 13 points.
        let template = try XCTUnwrap(Data(base64Encoded: "UEsDBBQAAAAAAAAAIQBM/2HMKgAAACoAAAAcAAAASW5kZXgvRG9jdW1lbnRTdHlsZXNoZWV0Lml3YQAmAAAi9CEACQgBEgUI5g8YGAoGCgRCb2R5Wg4dAABQQSoHR2VvcmdpYVBLAQIUAxQAAAAAAAAAIQBM/2HMKgAAACoAAAAcAAAAAAAAAAAAAACAAQAAAABJbmRleC9Eb2N1bWVudFN0eWxlc2hlZXQuaXdhUEsFBgAAAAABAAEASgAAAGQAAAAAAA=="))
        let (result, written) = try convertWithoutPages(template: template, extraArgs: ["--strict"])

        XCTAssertEqual(result.exitCode, 0, result.stderr)
        XCTAssertTrue(result.stdout.contains("Template fonts, sizes and colors applied"))
        XCTAssertTrue(try XCTUnwrap(written).contains("font-family: 'Georgia'; font-size: 13px;"))
    }

    func testMergedCellPlaceholdersSurviveConversion() throws {
        let (result, written) = try convertWithoutPages(
            template: Data("test".utf8), fixture: "merged_cells")
        XCTAssertEqual(result.exitCode, 0, result.stderr)
        let html = try XCTUnwrap(written)
        XCTAssertTrue(html.contains("<td>Wide Header</td>"))
        XCTAssertTrue(html.contains("<td></td>"))
        XCTAssertTrue(html.contains("<td>Data1</td>"))
    }

    func testStrictEmptyDocumentStopsBeforeExport() throws {
        let (result, written) = try convertWithoutPages(
            template: Data("test".utf8), extraArgs: ["--strict"], fixture: "empty")
        XCTAssertEqual(result.exitCode, 1)
        XCTAssertTrue(result.stderr.contains("Strict mode: Parser returned zero blocks from a non-trivial file"))
        XCTAssertNil(written)
    }

    func testRefusedExportPreservesExistingOutput() throws {
        let (result, written) = try convertWithoutPages(
            template: Data("test".utf8), extraArgs: ["--overwrite"], refuseExport: true)
        XCTAssertNotEqual(result.exitCode, 0)
        XCTAssertTrue(result.stderr.contains("test refused export"), result.stderr)
        XCTAssertEqual(written, "original document")
    }

    func testUnreadableTemplateFallsBackWithWarning() throws {
        let (result, written) = try convertWithoutPages(template: Data("test".utf8))

        XCTAssertEqual(result.exitCode, 0, result.stderr)
        XCTAssertTrue(result.stdout.contains("Warning: cannot read styles from template"))
        XCTAssertNotNil(written)
    }

    func testUnreadableTemplateFailsInStrictMode() throws {
        let (result, written) = try convertWithoutPages(template: Data("test".utf8), extraArgs: ["--strict"])

        XCTAssertNotEqual(result.exitCode, 0)
        XCTAssertTrue(result.stderr.contains("cannot read styles from template"))
        XCTAssertNil(written)
    }
}
