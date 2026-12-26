// Exercise the real JXA entry point with a private, in-memory Pages model.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const source = fs.readFileSync(path.join(__dirname, 'html_to_pages.js'), 'utf8');
const appPath = '/Applications/Pages Creator Studio.app';
const stem = 'docx2pages-1926B1E4-2C43-409E-ACB9-75841EC2A10B';

function simulate(names, failExport = false) {
    const actions = [];
    const commands = [];
    const documents = [];
    function add(id, name) {
        documents.push({
            id: () => id,
            name: () => name,
            export: options => {
                actions.push(['export', id, options.to]);
                if (failExport) throw Error('export refused');
                documents.reverse();
            },
            close: () => actions.push(['close', id])
        });
    }
    add('existing', 'Other work');
    documents.id = () => documents.map(doc => doc.id());
    documents.byId = id => documents.find(doc => doc.id() === id);
    const system = {
        doShellScript(command) {
            commands.push(command);
            if (/\bopen\s/.test(command)) {
                names.forEach((name, i) => add(String(i), name));
            }
        }
    };
    const applications = [];
    function Application(name) {
        applications.push(name);
        return {documents, activate() {}};
    }
    Application.currentApplication = () => system;
    const context = {
        Application, Path: value => value, delay() {},
        ObjC: {import() {}, unwrap: value => value},
        $: {
            NSProcessInfo: {processInfo: {processIdentifier: 42}},
            NSUUID: {UUID: {UUIDString: stem.slice('docx2pages-'.length)}},
            NSTemporaryDirectory: () => '/scratch/user files/'
        }
    };
    vm.runInNewContext(source, context);
    const result = JSON.parse(context.run(["/input/John's notes.html", '/out.pages', appPath]));
    return {result, actions, commands, applications};
}

test('targets the resolved app and the unique import even if window order changes', () => {
    for (const name of [stem, stem + '.rtf']) {
        const run = simulate(['Other new work', name]);
        assert.equal(run.result.success, true);
        assert.deepEqual(run.actions, [['export', '1', '/out.pages'], ['close', '1']]);
        assert.deepEqual(run.applications, [appPath]);
        assert.ok(run.commands.some(command => command.includes("open -a '" + appPath + "'")));
        assert.ok(run.commands.some(command => command.includes("John'\\''s notes.html")));
    }
});

test('refuses a missing or ambiguous import and leaves all windows alone', () => {
    for (const names of [[], ['Untitled'], [stem, stem + '.rtf']]) {
        const run = simulate(names);
        assert.equal(run.result.success, false);
        assert.deepEqual(run.actions, []);
    }
});

test('a rejected export never closes or exports the first window', () => {
    const run = simulate([stem], true);
    assert.equal(run.result.success, false);
    assert.deepEqual(run.actions, [['export', '0', '/out.pages']]);
});
