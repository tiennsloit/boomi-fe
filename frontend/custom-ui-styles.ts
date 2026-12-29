// The CSS the UI injects into the page.
// Moved out of index.ts unchanged.

// Styles for the app's own components — the create-connection panel and its
// provider picker, the copy panels, the connection list and the test-upload
// rows. The Boomi panel supplies the chrome classes the markup leans on
// (r-*, top-tab, action-btn, form-row) but knows nothing about these, so
// they ship here rather than in styles.css, which is only the dev harness's
// approximation of that chrome.
export const CUSTOM_UI_STYLES = `
/* First-login account setup form */

/* Account Id picker (setup users): one text box whose list of saved accounts
   opens in the flow under it, since the form scrolls and would clip a popup. */
.account-picker__list {
  margin: 4px 0 0;
  padding: 4px 0;
  list-style: none;
  max-height: 220px;
  overflow-y: auto;
  background: #fff;
  border: 1px solid #c9d6e2;
  border-radius: 4px;
  box-shadow: 0 2px 6px rgba(44, 62, 80, 0.08);
}
.account-picker__list[hidden] {
  display: none;
}
.account-picker__option {
  padding: 6px 10px;
  font-family: ui-monospace, Menlo, Consolas, monospace;
  font-size: 13px;
  color: #2c3e50;
  cursor: pointer;
}
.account-picker__option mark {
  background: #fff3c4;
  color: inherit;
  padding: 0;
}
.account-picker__option[aria-selected="true"],
.account-picker__option:hover {
  background: #e8f1fa;
}
.account-picker__option--new {
  font-family: inherit;
  color: #4a5b6b;
  border-top: 1px solid #eef2f5;
}
.account-picker__empty {
  padding: 6px 10px;
  font-size: 12px;
  color: #6b7885;
}

.account-setup {
  margin: 16px;
  padding: 16px;
  background-color: #f4f7fa;
  border: 1px solid #c9d6e2;
  border-radius: 4px;
}

/* Appended straight to the panel root, which does not scroll: keep the form
   within the viewport and scrollable so the Create button stays reachable. */
#account-setup,
#account-setup-summary {
  max-height: 70vh;
  overflow-y: auto;
  overflow-x: hidden;
  -webkit-overflow-scrolling: touch;
}

.account-setup__intro {
  margin: 0 0 12px;
  font-size: 14px;
  color: #2c3e50;
}

.account-setup__heading {
  margin: 12px 0 4px;
  font-size: 14px;
  font-weight: bold;
  color: #2c3e50;
}

.account-setup__fields {
  display: grid;
  grid-template-columns: max-content 1fr;
  gap: 2px 12px;
  margin: 0;
  font-size: 13px;
}

.account-setup__fields dt {
  color: #666;
}

.account-setup__fields dd {
  margin: 0;
  color: #2c3e50;
  overflow-wrap: anywhere;
}

.account-setup__help {
  margin: 4px 0 0;
  font-size: 12px;
  color: #666;
}

.account-setup__message {
  margin: 8px 0 0;
  font-size: 14px;
}

/* User management: users of a deleted environment or runtime. */
.user-management__unavailable {
  margin-top: 12px;
}
.user-management__badge {
  display: inline-block;
  padding: 1px 8px;
  border-radius: 10px;
  background: #eceff1;
  color: #6b7885;
  font-size: 12px;
}

/* Saved-setup lookup, right under the Account Id field. */
.account-setup__saved {
  margin: 6px 0 0;
  font-size: 13px;
}
.account-setup__saved:empty {
  display: none;
}

/* A message still in progress: green spinner in front of its text. */
.is-busy::before {
  content: "";
  display: inline-block;
  width: 12px;
  height: 12px;
  margin-right: 8px;
  vertical-align: -2px;
  border: 2px solid #27ae60;
  border-top-color: transparent;
  border-radius: 50%;
  animation: usage-spin 0.8s linear infinite;
}
@media (prefers-reduced-motion: reduce) {
  .is-busy::before {
    animation-duration: 2.4s;
  }
}

/* Test upload row, under each API URL */

.api-url-test {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 6px;
  margin-top: 6px;
}

.api-url-test__file-input {
  display: none;
}

.api-url-test__file-name {
  font-size: 12px;
  color: #6b7885;
  word-break: break-all;
}

/* "Create Connection", separated from the provider-driven actions above it */

.create-connection-section {
  margin-bottom: 16px;
  padding-top: 12px;
  border-top: 1px solid #e2e7ec;
}

.create-connection-section .form-actions {
  margin-bottom: 0;
}

.create-connection-section .xero-copy-panel {
  margin-top: 10px;
}

/* Copy Process panel, under each connection row */

.xero-result-row {
  display: flex;
  align-items: stretch;
  gap: 6px;
}

.xero-result-row .xero-result-btn {
  flex: 1;
}

.xero-result-row__copy-btn {
  flex: 0 0 auto;
  align-self: center;
  white-space: nowrap;
}

.xero-copy-panel {
  margin: 6px 0 2px;
  padding: 10px 12px;
  background: #fbfcfd;
  border: 1px solid #d5dbe1;
  border-radius: 3px;
}

.xero-copy-panel__field {
  margin-bottom: 8px;
}

.xero-copy-panel__field > label {
  display: block;
  margin-bottom: 4px;
  font-size: 13px;
  color: #4a5b6b;
}

.xero-copy-panel__field input,
.xero-copy-panel__field select {
  width: 100%;
  padding: 7px 9px;
  font-size: 13px;
  color: #2c3e50;
  background: #fff;
  border: 1px solid #bbc4cd;
  border-radius: 3px;
}

.xero-copy-panel__warning {
  margin-bottom: 8px;
  font-size: 12px;
  color: #a04400;
}

.xero-copy-panel__token-row {
  display: flex;
  align-items: center;
  gap: 8px;
}

.xero-copy-panel__token-row input {
  flex: 1;
  min-width: 0;
}

.xero-copy-panel__token-row .action-btn {
  flex: 0 0 auto;
}

.xero-copy-panel__actions {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 8px;
}

/* Each later stage stays hidden until the one before it succeeds. */

.xero-copy-panel__stage2,
.xero-copy-panel__stage3 {
  margin-top: 10px;
  padding-top: 10px;
  border-top: 1px dashed #d5dbe1;
}

.xero-copy-panel__heading {
  margin-bottom: 8px;
  font-size: 13px;
  font-weight: 600;
  color: #2c3e50;
}

.xero-copy-panel__fields .form-row {
  margin-bottom: 8px;
}

/* Connection list */

.xero-results-list {
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.xero-result-btn {
  display: flex;
  flex-direction: column;
  gap: 2px;
  width: 100%;
  padding: 10px 12px;
  text-align: left;
  background: #f7f9fb;
  border: 1px solid #d5dbe1;
  border-radius: 3px;
  cursor: pointer;
}

.xero-result-btn:hover {
  background: #eef4fa;
  border-color: #1a4f8a;
}

/* Shown beside a delete icon while its usage check runs */
.usage-spinner {
  display: inline-block;
  flex: 0 0 auto;
  align-self: center;
  width: 14px;
  height: 14px;
  margin-left: 4px;
  border: 2px solid #1a4f8a;
  border-top-color: transparent;
  border-radius: 50%;
  animation: usage-spin 0.8s linear infinite;
}

@keyframes usage-spin {
  from { transform: rotate(0deg); }
  to { transform: rotate(360deg); }
}

/* Delete buttons stay greyed out while the process is in use */
.template-connection-editor .action-btn:disabled,
.template-connection-editor .action-btn:disabled:hover,
.xero-result-row .action-btn:disabled,
.xero-result-row .action-btn:disabled:hover {
  opacity: 0.4;
  cursor: not-allowed;
  filter: grayscale(1);
}

/* The template whose connection editor is open below it */
.xero-result-btn.is-active {
  background: #eef4fa;
  border-color: #1a4f8a;
}

.xero-result-btn__name {
  font-weight: 600;
  color: #2c3e50;
}

.xero-result-btn__meta {
  font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
  font-size: 11px;
  color: #7b8794;
}

/* Load Connection: the small "find template" link in a row's details */
.find-template-link {
  padding: 0 4px;
  border: 1px solid #c9d3dd;
  border-radius: 3px;
  background: #fff;
  color: #1a4f8a;
  cursor: pointer;
}

.find-template-link:hover,
.find-template-link:focus-visible {
  border-color: #1a4f8a;
  background: #eef4fa;
}

/* Status */

#status-output {
  margin: 0;
  padding: 10px 12px;
  font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
  font-size: 12px;
  color: #4a5b6b;
  background: #f7f9fb;
  border: 1px solid #e2e7ec;
  border-radius: 3px;
}

#status {
  font-size: 13px;
  color: #4a5b6b;
}
`;
