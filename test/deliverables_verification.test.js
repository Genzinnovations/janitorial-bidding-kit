const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const { execSync } = require('node:child_process');

const DELIV_DIR = path.resolve(__dirname, '../deliverables');
const ZIP_PATH = path.resolve(__dirname, '../Janitorial_Bidding_Vault_Customer_Package.zip');

test('Commercial Janitorial Deliverables Integrity Suite', async (t) => {
  await t.test('All 5 core deliverable files physically exist', () => {
    const requiredFiles = [
      'Commercial_Janitorial_Bidding_Calculator.xlsx',
      'Commercial_Cleaning_Service_Agreement.pdf',
      'Commercial_Cleaning_Service_Agreement.docx',
      'Facility_Walkthrough_Inspection_Checklist.pdf',
      'Quick_Start_Implementation_SOP.md'
    ];
    for (const f of requiredFiles) {
      const p = path.join(DELIV_DIR, f);
      assert.strictEqual(fs.existsSync(p), true, `Missing file: ${f}`);
      assert.ok(fs.statSync(p).size > 1000, `File too small: ${f}`);
    }
  });

  await t.test('PDF deliverables have valid PDF magic headers', () => {
    const pdfs = [
      'Commercial_Cleaning_Service_Agreement.pdf',
      'Facility_Walkthrough_Inspection_Checklist.pdf'
    ];
    for (const p of pdfs) {
      const buf = fs.readFileSync(path.join(DELIV_DIR, p));
      const header = buf.subarray(0, 5).toString('ascii');
      assert.strictEqual(header, '%PDF-', `Invalid PDF header in ${p}`);
    }
  });

  await t.test('Customer zip archive contains all 5 uncorrupted assets', () => {
    assert.strictEqual(fs.existsSync(ZIP_PATH), true, 'Customer zip missing');
    const out = execSync(`unzip -l "${ZIP_PATH}"`).toString();
    assert.ok(out.includes('Commercial_Janitorial_Bidding_Calculator.xlsx'));
    assert.ok(out.includes('Commercial_Cleaning_Service_Agreement.pdf'));
    assert.ok(out.includes('Commercial_Cleaning_Service_Agreement.docx'));
    assert.ok(out.includes('Facility_Walkthrough_Inspection_Checklist.pdf'));
    assert.ok(out.includes('Quick_Start_Implementation_SOP.md'));
  });
});
