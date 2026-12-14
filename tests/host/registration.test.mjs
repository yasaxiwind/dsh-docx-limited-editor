import test from 'node:test';
import assert from 'node:assert/strict';

import { apply } from '../../index.js';

function fakeResponse() {
  const response = {
    status: 0,
    headers: {},
    body: '',
    writeHead(status, headers) {
      this.status = status;
      this.headers = headers ?? {};
    },
    end(body = '') {
      this.body = String(body);
    },
  };
  return response;
}

function loadRegistration() {
  let registration = null;
  const ctx = {
    effect(factory) {
      factory();
    },
    webServer: {
      register(options) {
        registration = options;
        return () => {};
      },
    },
    logger: { warn() {} },
  };
  apply(ctx);
  assert.ok(registration, 'apply must register the API prefix');
  return { ctx, registration };
}

test('registers the API prefix as an authenticated route', () => {
  const { registration } = loadRegistration();
  assert.equal(registration.kind, 'prefix');
  assert.equal(registration.path, '/docx-edit/api');
  assert.equal(registration.auth, 'required');
});

test('serves a 405 without the legacy Connection fence', async () => {
  const { ctx, registration } = loadRegistration();
  ctx.connection = {}; // DSH 0.3: requestRejection was removed
  const response = fakeResponse();
  await registration.handler({ url: '/docx-edit/api/read', method: 'GET' }, response);
  assert.equal(response.status, 405);
  assert.equal(response.headers.allow, 'POST');
});

test('keeps the legacy Connection fence when it is available', async () => {
  const { ctx, registration } = loadRegistration();
  ctx.connection = { requestRejection: () => 401 };
  const response = fakeResponse();
  await registration.handler({ url: '/docx-edit/api/read', method: 'POST' }, response);
  assert.equal(response.status, 401);
  assert.equal(response.body, 'unauthorized');
});
