import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import type { AddressInfo } from 'node:net';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createLocalJWKSet, exportJWK, generateKeyPair, SignJWT } from 'jose';
import { afterAll, beforeAll, expect, it } from 'vitest';
import { WebSocket } from 'ws';
import { service } from '../src/app.js';
import { remote, remoteFromEnv } from '../src/remote.js';

type Key = Awaited<ReturnType<typeof generateKeyPair>>['privateKey'];
const team = 'team.cloudflareaccess.com',
  host = 'mail.example.org',
  origin = 'https://' + host;
let dir: string,
  svc: ReturnType<typeof service>,
  port: number,
  key: Key,
  stranger: Key;

const token = (
  claims: { email?: string; aud?: string; iss?: string; exp?: number } = {},
  signer = key,
) =>
  new SignJWT({ email: claims.email ?? 'owner@example.org' })
    .setProtectedHeader({ alg: 'RS256', kid: 'k' })
    .setAudience(claims.aud ?? 'app')
    .setIssuer(claims.iss ?? 'https://' + team)
    .setExpirationTime(claims.exp ?? Math.floor(Date.now() / 1000) + 60)
    .sign(signer);
const get = (url: string, headers: Record<string, string> = {}) =>
  svc.app.inject({ url, headers: { host, ...headers } });
const signed = async (extra: Record<string, string> = {}) => ({
  'cf-access-jwt-assertion': await token(),
  ...extra,
});

beforeAll(async () => {
  dir = mkdtempSync(join(tmpdir(), 'uh-remote-'));
  const webDir = join(dir, 'web');
  mkdirSync(join(webDir, 'assets'), { recursive: true });
  writeFileSync(join(webDir, 'index.html'), '<title>app</title>');
  writeFileSync(join(webDir, 'assets', 'app-1.js'), '1');
  const pair = await generateKeyPair('RS256');
  key = pair.privateKey;
  stranger = (await generateKeyPair('RS256')).privateKey;
  const jwk = { ...(await exportJWK(pair.publicKey)), kid: 'k', alg: 'RS256' };
  svc = service(
    join(dir, 'data'),
    7777,
    undefined,
    30000,
    remote(
      {
        url: origin,
        team,
        audience: 'app',
        email: 'Owner@example.org',
        webDir,
      },
      createLocalJWKSet({ keys: [jwk] }),
    ),
  );
  await svc.app.listen({ host: '127.0.0.1', port: 0 });
  port = (svc.app.server.address() as AddressInfo).port;
});
afterAll(async () => {
  await svc?.app.close();
  rmSync(dir, { recursive: true, force: true });
});

it('requires a valid owner token on every public path', async () => {
  const bad = [
    undefined,
    'garbage',
    await token({ email: 'other@example.org' }),
    await token({ aud: 'other' }),
    await token({ iss: 'https://evil.cloudflareaccess.com' }),
    await token({ exp: Math.floor(Date.now() / 1000) - 60 }),
    await token({}, stranger),
  ];
  for (const url of ['/', '/0/inbox', '/assets/app-1.js', '/api/accounts', '/oauth2/callback'])
    for (const value of bad)
      expect(
        (
          await get(
            url,
            value === undefined ? {} : { 'cf-access-jwt-assertion': value },
          )
        ).statusCode,
      ).toBe(403);
  expect((await get('/api/accounts', await signed())).statusCode).toBe(200);
});

it('accepts only its own origin, and keeps loopback rules unchanged', async () => {
  const status = async (headers: Record<string, string>) =>
    (await get('/api/accounts', headers)).statusCode;
  expect(await status(await signed({ origin }))).toBe(200);
  for (const other of ['https://evil.example', 'null', 'http://localhost:5173'])
    expect(await status(await signed({ origin: other }))).toBe(403);
  expect(await status(await signed({ host: 'other.example' }))).toBe(403);
  expect(await status({ host: '127.0.0.1:7777' })).toBe(200);
  expect(await status({ host: '127.0.0.1:7777', origin })).toBe(403);
});

it('serves the renderer with an SPA fallback that never hides API errors', async () => {
  const html = { accept: 'text/html' };
  const page = await get('/0/inbox', await signed(html));
  expect(page.body).toContain('<title>app</title>');
  expect(page.headers['cache-control']).toBe('no-store');
  expect(page.headers['content-security-policy']).toContain('frame-ancestors');
  const asset = await get('/assets/app-1.js', await signed());
  expect(asset.headers['cache-control']).toContain('immutable');
  for (const url of ['/api/nope/nope/nope', '/assets/missing.js'])
    expect((await get(url, await signed(html))).statusCode).toBe(404);
});

it('guards the event socket and closes it when the session expires', async () => {
  const open = (headers: Record<string, string>) =>
    new WebSocket(`ws://127.0.0.1:${port}/events`, {
      headers: { host, ...headers },
    });
  const refused = open({ origin });
  await new Promise<void>((resolve, reject) => {
    refused.on('error', () => resolve());
    refused.on('open', () => reject(new Error('opened without a token')));
  });
  const exp = Math.floor(Date.now() / 1000) + 2;
  const socket = open({
    origin,
    'cf-access-jwt-assertion': await token({ exp }),
  });
  await new Promise<void>((resolve, reject) => {
    socket.on('open', resolve);
    socket.on('error', reject);
  });
  await new Promise<void>((resolve) => socket.on('close', () => resolve()));
  expect(Date.now()).toBeGreaterThanOrEqual(exp * 1000 - 50);
});

it('uses the public callback and refuses partial configuration', () => {
  expect(svc.auth.redirect).toBe(origin + '/oauth2/callback');
  expect(remoteFromEnv({})).toBeUndefined();
  expect(() => remoteFromEnv({ ULTRAHUMAN_PUBLIC_URL: origin })).toThrow(
    'requires',
  );
  expect(() =>
    remote({ url: 'http://x.org', team, audience: 'a', email: 'e' }),
  ).toThrow('https');
});
