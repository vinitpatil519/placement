// Runs the pure parts of apps-script/Code.gs under Node: `node tests/test.mjs [real.xlsx]`
import fs from 'node:fs';
import vm from 'node:vm';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';

const ctx = {};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(new URL('../apps-script/Code.gs', import.meta.url), 'utf8'), ctx);
const { searchXlsxFiles_, checkEligibility_, mergeMail_, neoIdRegex_ } = ctx;

// NeoID boundaries
assert.ok(neoIdRegex_().test('Selected: l2a6y1v3,'));
assert.ok(!neoIdRegex_().test('XL2A6Y1V3Z'));

// xlsx: shared strings across rich-text runs + inline string on second sheet
const files = {
  'xl/workbook.xml': '<workbook><sheets><sheet name="Round 1" sheetId="1" r:id="rId1"/><sheet name="Final" sheetId="2" r:id="rId2"/></sheets></workbook>',
  'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="/xl/worksheets/sheet2.xml"/></Relationships>',
  'xl/sharedStrings.xml': '<sst><si><t>Name</t></si><si><r><t>L2A6</t></r><r><t xml:space="preserve">Y1V3</t></r></si></sst>',
  'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row><c r="A1" t="s"><v>0</v></c><c r="B7" t="s"><v>1</v></c></row></sheetData></worksheet>',
  'xl/worksheets/sheet2.xml': '<worksheet><sheetData><row><c r="C3" t="inlineStr"><is><t>someone</t></is></c></row></sheetData></worksheet>',
};
assert.equal(searchXlsxFiles_(files, neoIdRegex_()), 'Round 1 cell B7');
files['xl/sharedStrings.xml'] = '<sst><si><t>Name</t></si><si><t>L2A6Y1V4</t></si></sst>';
assert.equal(searchXlsxFiles_(files, neoIdRegex_()), null);

// Real xlsx file (built with openpyxl if available, or passed as argv)
let real = process.argv[2];
if (!real) {
  real = '/tmp/claude-1000/s/706370458390/scratchpad/sample.xlsx';
  try {
    execFileSync('python3', ['-c', `import openpyxl;wb=openpyxl.Workbook();ws=wb.active;ws.title='Shortlist';ws.append(['S.No','Name','NeoID']);ws.append([1,'A','L2A6Y1V2']);ws.append([2,'Vinit','L2A6Y1V3']);wb.save('${real}')`]);
  } catch { real = null; console.log('skip real xlsx (no openpyxl)'); }
}
if (real) {
  const dir = '/tmp/claude-1000/s/706370458390/scratchpad/unz';
  fs.rmSync(dir, { recursive: true, force: true });
  execFileSync('unzip', ['-q', '-o', real, '-d', dir]);
  const f = {};
  const walk = p => fs.readdirSync(p, { withFileTypes: true }).forEach(e => {
    const full = p + '/' + e.name;
    if (e.isDirectory()) walk(full); else f[full.slice(dir.length + 1)] = fs.readFileSync(full, 'utf8');
  });
  walk(dir);
  console.log('real xlsx ->', searchXlsxFiles_(f, neoIdRegex_()));
}

// Eligibility
const c = (o) => Object.assign({ min_cgpa: null, min_10th: null, min_12th: null, arrears_allowed: null, branches: [], other_criteria: null }, o);
assert.equal(checkEligibility_(c({ min_cgpa: 7, min_10th: 60, min_12th: 60, branches: ['B.Tech CSE', 'IT'] })).status, 'yes');
assert.equal(checkEligibility_(c({ min_cgpa: 7, min_12th: 75 })).status, 'no');
assert.equal(checkEligibility_(c({ min_cgpa: 8.5 })).status, 'no');
assert.equal(checkEligibility_(c({ branches: ['ECE', 'EEE'] })).status, 'no');
assert.equal(checkEligibility_(c({})).status, 'check');
assert.equal(checkEligibility_(c({ branches: ['All B.Tech branches'] })).status, 'yes');

// Merge: new opportunity, then shortlist mail marks it
const msg = (subject, thread) => ({ getThread: () => ({ getId: () => thread }), getDate: () => new Date('2026-12-08T10:00:00Z'), getSubject: () => subject });
const data = { opportunities: [], shortlists: [] };
const comp = { company: 'Acme Technologies Pvt Ltd', role: 'SDE Intern', stipend: '50k/month', ppo_ctc: '18 LPA', location: 'Bengaluru', apply_via: 'NeoPAT + company careers page', apply_link: 'https://acme.example/careers', deadline: '10 Dec, 5 PM', min_cgpa: 7.5, min_10th: 70, min_12th: 70, arrears_allowed: 0, branches: ['CSE'], other_criteria: null, round: null };
assert.ok(mergeMail_(data, msg('Acme hiring', 't1'), { kind: 'new_opportunity', companies: [comp] }, []));
assert.equal(data.opportunities[0].eligible, 'yes');
mergeMail_(data, msg('Acme shortlist', 't2'), { kind: 'shortlist', companies: [{ ...comp, company: 'ACME Technologies', round: 'Interview' }] }, ['Shortlist.xlsx (Shortlist cell C3)']);
assert.equal(data.shortlists.length, 1);
assert.equal(data.opportunities[0].shortlisted, 'Interview');
// Same mail again must not duplicate
mergeMail_(data, msg('Acme shortlist', 't2'), { kind: 'shortlist', companies: [{ ...comp, company: 'ACME Technologies', round: 'Interview' }] }, ['x']);
assert.equal(data.shortlists.length, 1);

console.log('all tests passed');

// Gemini output cleanup
const cleaned = ctx.cleanExtraction_({ kind: 'shortlist', companies: [{ company: 'X', min_cgpa: '7.5', branches: null }, { role: 'no name' }] });
assert.equal(cleaned.companies.length, 1);
assert.equal(cleaned.companies[0].min_cgpa, 7.5);
assert.equal(cleaned.companies[0].apply_via, 'Not mentioned');
assert.equal(ctx.cleanExtraction_({ kind: 'weird' }).kind, 'not_placement');
console.log('gemini cleanup ok');
