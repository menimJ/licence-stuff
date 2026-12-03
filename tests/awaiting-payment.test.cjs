const { test } = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const path = require('node:path');

function server(role = 'Admin') {
  const ctx = vm.createContext({});
  for (const file of ['ApplicationCorrections.js', 'AdminAuth.js', 'AdminPortal.js']) {
    vm.runInContext(fs.readFileSync(path.join(__dirname, '..', file), 'utf8'), ctx);
  }
  ctx.requireAdminSession_ = () => ({ role });
  const row = (id, overrides = {}) => Object.assign({
    'Application ID': id, 'Full Name': 'Jane Doe', 'Company Name': 'Example Ltd',
    'Application Information Status': 'Confirmed', 'Document Status': 'Complete',
    'Payment Status': 'Awaiting Payment'
  }, overrides);
  ctx.getAdminDashboardLatestRows_ = () => [
    row('UNPAID'), row('BLANK', { 'Payment Status': '' }),
    row('PROOF', { 'Payment Proof File ID': 'file' }),
    row('URL', { 'Receipt PDF URL': 'https://example.com/receipt' }),
    row('PAID', { 'Payment Status': 'Confirmed' }),
    row('LICENCE', { 'Record Status': 'Approved - Awaiting Licence Creation' }),
    row('INFO', { 'Application Information Status': 'Pending' }),
    row('DOCS', { 'Document Status': 'Correction Required' })
  ];
  return ctx;
}
const ids = result => Array.from(result.items, item => item.applicationId);

test('awaiting payment requires completed review and excludes submitted or confirmed payments', () => {
  const ctx = server();
  assert.deepEqual(ids(ctx.getAdminAwaitingPaymentPage('session', {})), ['UNPAID', 'BLANK']);
  assert.deepEqual(ids(ctx.getAdminPaymentsPage('session', {})), ['PROOF', 'URL']);
});

test('search runs before pagination and supports names and companies', () => {
  const ctx = server();
  const page = ctx.getAdminAwaitingPaymentPage('session', { search: 'EXAMPLE', pageSize: 1, page: 2 });
  assert.equal(page.totalItems, 2);
  assert.deepEqual(ids(page), ['BLANK']);
  assert.equal(ctx.getAdminAwaitingPaymentPage('session', { search: 'jane' }).totalItems, 2);
  assert.deepEqual(ids(ctx.getAdminAwaitingPaymentPage('session', { search: 'unpaid' })), ['UNPAID']);
  assert.equal(ctx.getAdminAwaitingPaymentPage('session', { search: 'missing' }).totalItems, 0);
});

for (const role of ['Admin', 'Super Admin', 'Payment Officer']) {
  test(`${role} can view awaiting payments`, () => {
    assert.equal(server(role).getAdminAwaitingPaymentPage('session', {}).totalItems, 2);
  });
}
for (const role of ['Application Reviewer', 'Licence Officer', '']) {
  test(`${role || 'unknown role'} cannot view awaiting payments`, () => {
    assert.throws(() => server(role).getAdminAwaitingPaymentPage('session', {}), /permission/);
  });
}

test('detail reuses application data and document summaries without requiring payment proof', () => {
  const ctx = server('Payment Officer');
  ctx.getAdminApplicationDetail_ = (id, token) => {
    assert.equal(id, 'UNPAID');
    assert.equal(token, 'session');
    return { ok: true, application: { applicationId: id, fullName: 'Jane Doe' } };
  };
  ctx.getAdminDashboardSupportingDocuments_ = () => [{ type: 'identity', uploaded: true }];
  const result = ctx.getAdminDashboardAwaitingPaymentDetail('session', 'UNPAID');
  assert.equal(result.application.fullName, 'Jane Doe');
  assert.equal(result.application.supportingDocuments[0].type, 'identity');
  ctx.getAdminApplicationDetail_ = () => ({ ok: false, message: 'Application not found.' });
  assert.equal(ctx.getAdminDashboardAwaitingPaymentDetail('session', 'missing').ok, false);
});

test('detail requires payment access before reading applicant data', () => {
  const ctx = server('Application Reviewer');
  ctx.getAdminApplicationDetail_ = () => assert.fail('Unauthorized data read');
  assert.throws(() => ctx.getAdminDashboardAwaitingPaymentDetail('session', 'UNPAID'), /permission/);
});

test('detail contains information sections without workflow action controls', () => {
  const html = fs.readFileSync(path.join(__dirname, '..', 'AdminAwaitingPayment.html'), 'utf8');
  const detail = html.slice(html.indexOf('<div id="dashboardAwaitingPaymentDetail"'));
  for (const heading of ['Applicant Information', 'Company Information', 'Professional Information', 'Supporting Documents']) {
    assert.ok(detail.includes(heading));
  }
  assert.doesNotMatch(detail, /<button|onclick=/);
});
