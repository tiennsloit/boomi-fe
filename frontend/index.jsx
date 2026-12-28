<div class="r-view custom-ui-background">
  <header class="r-titlebar">
    <h1 class="r-titlebar__title">Boomi Settings</h1>
  </header>

  <div class="r-grid r-ptm r-plm r-prm" style="background-color: #f5f5f5; border-bottom: 1px solid #ddd; padding: 8px 16px;">
    <div class="r-grid__item">
      <p style="margin: 0; font-size: 14px; color: #666;">
        Hello, <a href="#" id="logged-in-user" style="font-weight: bold; color: #2c3e50; text-decoration: underline; cursor: pointer;">Initializing...</a>
      </p>
    </div>
  </div>

  <div class="r-grid r-ptm r-plm r-prm">
    <div class="r-grid__item">
      <div class="form-actions">
        <a href="#" class="action-btn action-btn--primary" id="global-initialize-button" style="display: none;">Initialize</a>
      </div>
    </div>
  </div>

  <div class="r-grid r-ptm r-plm r-prm">
    <div class="r-grid__item">
      <div class="top-tabs" role="tablist">
        <a href="#" class="top-tab is-active" id="tab-settings" data-top-tab="settings">Settings</a>
        <a href="#" class="top-tab" id="tab-connections" data-top-tab="connections">Connections</a>
        <a href="#" class="top-tab" id="tab-create-template" data-top-tab="create-template">Templates</a>
        <a href="#" class="top-tab" id="tab-user-password" data-top-tab="user-password">User</a>
        <a href="#" class="top-tab" id="tab-environments" data-top-tab="environments">Environments</a>
      </div>

      <div class="top-pane is-active" id="pane-settings">
        <div class="top-pane-scroll">
          <div class="form-row">
            <label for="provider-select">Provider:</label>
            <!-- Options are populated at runtime from the customer's OpenAPI spec. -->
            <select id="provider-select" disabled>
              <option value="">Loading providers...</option>
            </select>
          </div>

          <div class="form-row">
            <p id="provider-message" style="margin: 0;"></p>
          </div>

          <div class="form-actions">
            <a href="#" class="action-btn action-btn--primary" id="load-connection-btn">Load Connection</a>
          </div>

          <div class="form-row xero-results" id="xero-results" style="display: none;">
            <label id="xero-results-label">Your Salesforce connections in Boomi</label>
            <div id="xero-results-list" class="xero-results-list"></div>
          </div>

          <div class="form-row oauth-connection-form" id="oauth-connection-form" style="display: none;">
            <div class="form-row">
              <label style="font-weight: bold;">API URLs</label>
            </div>
            <!-- Rows come from the customer's OpenAPI spec, per provider tag. -->
            <div id="api-url-list"></div>

            <!-- Reveals the connector fields below. -->
            <div class="form-actions" id="connector-toggle-actions" style="display: none;">
              <button type="button" class="action-btn action-btn--primary" id="show-connector-btn">Show Connector</button>
            </div>

            <!-- Shown in place of the button when the connection carries no
                 OAuth 2.0 credentials. -->
            <div class="form-row" id="connector-message"
              style="display: none; padding: 10px 12px; font-size: 14px; font-weight: 700; color: #a04400; background: #fff6ec; border: 1px solid #f0cfae; border-radius: 3px;">No Oauth2 Connector</div>

            <div id="connector-section" style="display: none;">
              <div class="form-row">
                <label style="font-weight: bold;">Connector</label>
              </div>
              <!-- Fields come from the connection XML itself. -->
              <div id="oauth-field-list"></div>
            </div>

            <!-- Test upload controls for every endpoint above, collapsed by
                 default so they stay out of the way of the connector fields. -->
            <div id="test-upload-section"></div>
          </div>

          <pre id="status-output" style="white-space: pre-wrap; word-break: break-word;">Waiting for action.</pre>
        </div>
      </div>

      <!-- Creating a connection picks its own provider, so this pane shares
           no state with the Settings tab's provider dropdown. -->
      <div class="top-pane" id="pane-connections">
        <div class="top-pane-scroll">
          <div class="form-row">
            <p style="margin: 0;">Create a new connection from a provider's template process: name it and publish an API endpoint for it. It uses the login saved on the template.</p>
          </div>

          <div class="form-actions">
            <button type="button" class="action-btn action-btn--primary" id="create-connection-btn">Create Connection</button>
          </div>

          <div id="create-connection-panel" style="display: none;"></div>
        </div>
      </div>

      <!-- Authors a brand-new template for a provider from scratch (folder +
           connection + operation + process) rather than copying an existing
           one — for when no template exists yet. -->
      <div class="top-pane" id="pane-create-template">
        <div class="top-pane-scroll">
          <div class="form-row">
            <p style="margin: 0;">Build a new provider template from scratch: a folder, an OAuth 2.0 HTTP connection, an HTTP operation, and a process — ready to be found by Create Connection.</p>
          </div>

          <div class="form-actions">
            <button type="button" class="action-btn action-btn--primary" id="create-template-btn">Create Template</button>
            <button type="button" class="action-btn action-btn--primary" id="load-templates-btn">Load Templates</button>
          </div>

          <div id="create-template-panel" style="display: none;"></div>
          <div id="load-templates-panel" style="display: none;"></div>
        </div>
      </div>

      <div class="top-pane" id="pane-user-password">
        <div class="top-pane-scroll">
          <!-- Admins see the runtime's users here instead of their own token. -->
          <div id="user-management-section" style="display: none;"></div>
          <div id="user-token-section">
          <div class="form-row">
            <label style="font-weight: bold; margin-bottom: 6px; display: block;">Your Token (API Password)</label>
            <div id="user-token-display" style="font-family: monospace; font-size: 13px; padding: 10px 12px; background: #f9f9f9; border: 1px solid #ddd; border-radius: 3px; word-break: break-all; color: #2c3e50;">Loading...</div>
          </div>

          <div class="form-actions" style="margin-top: 12px;">
            <button type="button" class="action-btn action-btn--primary" id="reset-token-btn">Reset Token</button>
          </div>

          <div id="user-password-status" style="margin-top: 10px; font-size: 13px;"></div>
          </div>
        </div>
      </div>

      <!-- The account's Test / Production environments: load one to see its
           runtime and Shared Web Server, or create whichever is missing. -->
      <div class="top-pane" id="pane-environments">
        <div class="top-pane-scroll">
          <div class="form-row">
            <label for="environment-select">Environment</label>
            <select id="environment-select"></select>
          </div>

          <div class="form-actions" id="environment-actions">
            <button type="button" class="action-btn action-btn--primary" id="load-environment-btn">Load</button>
          </div>

          <div id="environments-status" style="margin-top: 10px; font-size: 13px;"></div>
          <div id="environment-details"></div>
        </div>
      </div>
    </div>
  </div>

  <div class="r-grid r-ptm r-plm r-prm">
    <div class="r-grid__item">
      <div style="display: flex; align-items: center; gap: 10px;">
        <div id="status">Ready.</div>
        <div id="oauth-form-actions" style="display: none; gap: 6px; align-items: center;">
          <button type="button" class="action-btn action-btn--primary" id="oauth-update-btn">Update</button>
          <button type="button" class="action-btn action-btn--primary" id="oauth-login-btn" disabled>Login</button>
          <span id="oauth-login-result" class="api-url-test__result"></span>
        </div>
      </div>
    </div>
  </div>
</div>