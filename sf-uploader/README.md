# sf-uploader

Local tool: get a Salesforce access token (Client Credentials flow) and upload a file as a ContentVersion.

    node server.js      # then open http://127.0.0.1:3737

No dependencies, Node 18+. Binds to 127.0.0.1 only. Credentials are never stored.

Salesforce setup: the External Client App / Connected App needs the Client Credentials Flow enabled
with a "Run As" user, and the scope `api`.
