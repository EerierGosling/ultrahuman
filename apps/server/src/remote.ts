import { createRemoteJWKSet, jwtVerify, type JWTVerifyGetKey } from 'jose';

/** Serving the app on a public hostname behind Cloudflare Access. */
export interface Remote {
  /** Public origin, such as https://mail.example.org */
  origin: string;
  host: string;
  /** Directory holding the built renderer. */
  webDir?: string;
  /** Resolves to the token's expiry in milliseconds; rejects unless the owner signed in. */
  verify(token: string | undefined): Promise<number>;
  /**
   * AI clients use their own hostname and Access application, so a token issued to one
   * opens the MCP endpoint and nothing else.
   */
  mcp?: Remote;
}

export function remote(
  options: {
    url: string;
    team: string;
    audience: string;
    email: string;
    webDir?: string;
  },
  keys?: JWTVerifyGetKey,
): Remote {
  const url = new URL(options.url);
  if (url.protocol !== 'https:' || url.href !== url.origin + '/')
    throw new Error('ULTRAHUMAN_PUBLIC_URL must be an https origin');
  if (!/^[a-z0-9-]+\.cloudflareaccess\.com$/.test(options.team))
    throw new Error(
      'ULTRAHUMAN_ACCESS_TEAM must look like name.cloudflareaccess.com',
    );
  const issuer = 'https://' + options.team,
    email = options.email.toLowerCase(),
    jwks =
      keys ?? createRemoteJWKSet(new URL(issuer + '/cdn-cgi/access/certs'));
  return {
    origin: url.origin,
    host: url.host,
    webDir: options.webDir,
    async verify(token) {
      if (!token) throw new Error('Missing Access token');
      const { payload } = await jwtVerify(token, jwks, {
        issuer,
        audience: options.audience,
        algorithms: ['RS256'],
        requiredClaims: ['exp', 'email'],
      });
      if (String(payload.email).toLowerCase() !== email)
        throw new Error('Unexpected Access identity');
      return payload.exp! * 1000;
    },
  };
}

/** Undefined when no public URL is set. A partial configuration refuses to start. */
export function remoteFromEnv(env: NodeJS.ProcessEnv): Remote | undefined {
  const url = env.ULTRAHUMAN_PUBLIC_URL;
  if (!url) return undefined;
  const {
    ULTRAHUMAN_ACCESS_TEAM: team,
    ULTRAHUMAN_ACCESS_AUD: audience,
    ULTRAHUMAN_ACCESS_EMAIL: email,
  } = env;
  if (!team || !audience || !email)
    throw new Error(
      'ULTRAHUMAN_PUBLIC_URL requires ULTRAHUMAN_ACCESS_TEAM, ULTRAHUMAN_ACCESS_AUD and ULTRAHUMAN_ACCESS_EMAIL',
    );
  const { ULTRAHUMAN_MCP_URL: mcpUrl, ULTRAHUMAN_MCP_AUD: mcpAudience } = env;
  if (!mcpUrl !== !mcpAudience)
    throw new Error('Set ULTRAHUMAN_MCP_URL and ULTRAHUMAN_MCP_AUD together');
  const result = remote({
    url,
    team,
    audience,
    email,
    webDir: env.ULTRAHUMAN_WEB_DIR || undefined,
  });
  if (mcpUrl && mcpAudience) {
    if (mcpAudience === audience || new URL(mcpUrl).host === result.host)
      throw new Error('MCP needs its own hostname and Access application');
    result.mcp = remote({ url: mcpUrl, team, audience: mcpAudience, email });
  }
  return result;
}
