#!/usr/bin/env osascript -l JavaScript
/**
 * Export HTML via an RTF import on macOS 26+, where Pages.open() can return null.
 * Usage: osascript -l JavaScript html_to_pages.js input.html output.pages [Pages.app]
 */
function quoted(value) {
    return "'" + value.replace(/'/g, "'\\''") + "'";
}

// Document indexes change when windows gain focus. Only use an ID that
// appeared after open and has the exact name of this invocation's RTF.
function importedDocument(documents, previous, stem) {
    const found = [];
    for (const id of documents.id()) {
        if (previous.indexOf(id) !== -1) continue;
        const doc = documents.byId(id);
        const name = doc.name();
        if (name === stem || name === stem + '.rtf') found.push(doc);
    }
    if (found.length > 1) throw Error('Ambiguous Pages import');
    return found[0];
}

function run(argv) {
    if (argv.length < 2) {
        return JSON.stringify({success: false, error: 'Expected input.html and output.pages'});
    }
    ObjC.import('Foundation');
    const pagesApp = argv[2] || 'Pages';
    const app = Application.currentApplication();
    app.includeStandardAdditions = true;
    const stem = 'docx2pages-' + ObjC.unwrap($.NSUUID.UUID.UUIDString);
    const rtf = ObjC.unwrap($.NSTemporaryDirectory()) + stem + '.rtf';
    try {
        app.doShellScript('/usr/bin/textutil -convert rtf ' + quoted(argv[0]) + ' -output ' + quoted(rtf));
        const pages = Application(pagesApp);
        pages.activate();
        const previous = pages.documents.id();
        app.doShellScript('/usr/bin/open -a ' + quoted(pagesApp) + ' ' + quoted(rtf));
        for (let attempt = 0; attempt < 50; attempt++) {
            const doc = importedDocument(pages.documents, previous, stem);
            if (doc) {
                doc.export({to: Path(argv[1]), as: 'Pages 09'});
                doc.close({saving: 'no'});
                return JSON.stringify({success: true, output: argv[1]});
            }
            delay(0.1);
        }
        throw Error('Could not identify the imported RTF in Pages');
    } catch (error) {
        return JSON.stringify({success: false, error: String(error)});
    } finally {
        try { app.doShellScript('/bin/rm -f ' + quoted(rtf)); } catch (_) {}
    }
}
