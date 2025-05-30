# Generic OAuth 2.1 Provider

A complete OAuth 2.1 provider implementation for Node.js, adapted from Cloudflare's `workers-oauth-provider` but designed to work in any environment.

## Features

- ✅ **OAuth 2.1 compliant** with PKCE support
- ✅ **Authorization Code flow** with refresh tokens
- ✅ **Implicit flow** (optional, discouraged)
- ✅ **Dynamic client registration** (RFC 7591)
- ✅ **Authorization server metadata** (RFC 8414)
- ✅ **Pluggable storage** (memory, Redis, filesystem)
- ✅ **Express integration** with middleware
- ✅ **Token encryption** and secure key management
- ✅ **Third-party auth integration** via callbacks

## Quick Start

```typescript
import express from 'express';
import { ExpressOAuthProvider, MemoryOAuthStorage } from './oauth/index.js';

const app = express();
const storage = new MemoryOAuthStorage();

// Create OAuth provider
const oauthProvider = new ExpressOAuthProvider({
  storage,
  authorizeEndpoint: '/authorize',
  tokenEndpoint: '/token',
  clientRegistrationEndpoint: '/register',
  apiRoute: '/api',
  apiHandler: {
    fetch: async (req, env, ctx) => {
      // Your protected API logic here
      // ctx.props contains user data from OAuth token
      return {
        status: 200,
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ user: ctx.props, message: 'Hello from protected API!' })
      };
    }
  },
  accessTokenTTL: 3600, // 1 hour
  scopesSupported: ['read', 'write'],
});

// Mount OAuth provider
app.use('/', oauthProvider.getApp());

app.listen(3000, () => {
  console.log('OAuth provider running on http://localhost:3000');
});
```

## Usage with SharePoint MCP

```typescript
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StreamableHTTPServerTransport } from '@modelcontextprotocol/sdk/server/streamableHttp.js';
import { ExpressOAuthProvider, MemoryOAuthStorage } from './oauth/index.js';
import { PublicClientApplication } from '@azure/msal-node';

const storage = new MemoryOAuthStorage();
const mcpServer = new McpServer({ name: 'sharepoint-mcp', version: '1.0.0' });

// Your MCP server tools
mcpServer.tool('listSites', 'List SharePoint sites', {}, async (params, { oauth }) => {
  // Use oauth.props to get Microsoft Graph tokens
  const graphClient = createGraphClient(oauth.props.accessToken);
  const sites = await graphClient.sites.get();
  return { content: [{ type: 'text', text: JSON.stringify(sites) }] };
});

const transport = new StreamableHTTPServerTransport({
  sessionIdGenerator: () => randomUUID(),
});

mcpServer.connect(transport);

// OAuth provider with Microsoft integration
const oauthProvider = new ExpressOAuthProvider({
  storage,
  authorizeEndpoint: '/authorize',
  tokenEndpoint: '/token',
  apiRoute: '/mcp',
  apiHandler: {
    fetch: async (req, env, ctx) => {
      // Forward to MCP transport with OAuth context
      req.oauth = { props: ctx.props };
      return transport.expressMiddleware(req, env, ctx);
    }
  },
  tokenExchangeCallback: async ({ grantType, userId, scope, props }) => {
    if (grantType === 'authorization_code') {
      // Exchange authorization code for Microsoft Graph tokens
      const msalTokens = await pca.acquireTokenByCode({
        code: props.microsoftCode,
        scopes: ['Sites.Read.All', 'Files.Read.All']
      });

      return {
        newProps: {
          accessToken: msalTokens.accessToken,
          refreshToken: msalTokens.refreshToken,
          account: msalTokens.account
        }
      };
    }

    if (grantType === 'refresh_token') {
      // Refresh Microsoft tokens if needed
      try {
        const refreshedTokens = await pca.acquireTokenSilent({
          account: props.account,
          scopes: ['Sites.Read.All', 'Files.Read.All']
        });

        return {
          newProps: {
            ...props,
            accessToken: refreshedTokens.accessToken
          }
        };
      } catch (error) {
        // Keep existing props if refresh fails
        return {};
      }
    }
  }
});

app.use('/', oauthProvider.getApp());
```

## Storage Options

### Memory Storage (Development)
```typescript
import { MemoryOAuthStorage } from './oauth/storage.js';

const storage = new MemoryOAuthStorage();
// Note: Data is lost when process restarts
```

### Redis Storage (Production)
```typescript
import { RedisOAuthStorage } from './oauth/storage.js';
import Redis from 'ioredis';

const redis = new Redis(process.env.REDIS_URL);
const storage = new RedisOAuthStorage(redis);
```

### File System Storage (Development)
```typescript
import { FileSystemOAuthStorage } from './oauth/storage.js';

const storage = new FileSystemOAuthStorage('./oauth-data');
```

### Custom Storage
```typescript
import { OAuthStorage } from './oauth/types.js';

class CustomStorage implements OAuthStorage {
  async get(key: string): Promise<any> { /* ... */ }
  async put(key: string, value: any, options?: { expirationTtl?: number }): Promise<void> { /* ... */ }
  async delete(key: string): Promise<void> { /* ... */ }
  async list(options: { prefix: string; limit?: number; cursor?: string }): Promise<any> { /* ... */ }
}
```

## OAuth Flow Examples

### 1. Client Registration
```bash
curl -X POST http://localhost:3000/register \\
  -H "Content-Type: application/json" \\
  -d '{
    "redirect_uris": ["http://localhost:8080/callback"],
    "client_name": "My App",
    "token_endpoint_auth_method": "none"
  }'
```

### 2. Authorization Request
```
GET /authorize?response_type=code&client_id=CLIENT_ID&redirect_uri=http://localhost:8080/callback&scope=read&state=STATE&code_challenge=CHALLENGE&code_challenge_method=S256
```

### 3. Token Exchange
```bash
curl -X POST http://localhost:3000/token \\
  -H "Content-Type: application/x-www-form-urlencoded" \\
  -d "grant_type=authorization_code&code=AUTH_CODE&client_id=CLIENT_ID&code_verifier=VERIFIER"
```

### 4. API Access
```bash
curl -H "Authorization: Bearer ACCESS_TOKEN" \\
  http://localhost:3000/api/some-endpoint
```

## Configuration Options

```typescript
interface OAuthProviderOptions {
  // Required
  storage: OAuthStorage;
  authorizeEndpoint: string;
  tokenEndpoint: string;
  
  // API handlers (choose one approach)
  apiRoute?: string | string[];
  apiHandler?: HandlerWithFetch;
  // OR
  apiHandlers?: Record<string, HandlerWithFetch>;
  
  defaultHandler: HandlerWithFetch;

  // Optional
  clientRegistrationEndpoint?: string;
  accessTokenTTL?: number; // seconds, default 3600
  scopesSupported?: string[];
  allowImplicitFlow?: boolean; // default false
  disallowPublicClientRegistration?: boolean; // default false
  
  // Callbacks
  tokenExchangeCallback?: (options: TokenExchangeCallbackOptions) => Promise<TokenExchangeCallbackResult | void>;
  onError?: (error: { code: string; description: string; status: number; headers: Record<string, string> }) => Response | void;
}
```

## Comparison with Cloudflare's Implementation

| Feature | This Implementation | Cloudflare workers-oauth-provider |
|---------|-------------------|-----------------------------------|
| **Runtime** | Any Node.js environment | Cloudflare Workers only |
| **Storage** | Pluggable (Memory/Redis/FS/Custom) | Workers KV only |
| **OAuth 2.1** | ✅ Full support | ✅ Full support |
| **PKCE** | ✅ Required for public clients | ✅ Required for public clients |
| **Dynamic Registration** | ✅ RFC 7591 | ✅ RFC 7591 |
| **Express Integration** | ✅ Native support | ❌ Workers only |
| **Token Encryption** | ✅ AES-GCM + AES-KW | ✅ AES-GCM + AES-KW |
| **Architecture** | Same patterns, Node.js APIs | Workers APIs |

## Architecture

This implementation follows the exact same architectural patterns as Cloudflare's `workers-oauth-provider`:

1. **Dual OAuth Role**: Acts as both OAuth authorization server (for MCP clients) and OAuth client (to third-party services like Microsoft)
2. **Token Separation**: Issues its own MCP tokens separate from upstream service tokens
3. **Encrypted Props**: Stores encrypted user data with tokens using token-derived keys
4. **PKCE Required**: Enforces PKCE for all public clients
5. **Pluggable Handlers**: Clean separation between OAuth logic and API handlers

The key difference is using standard Node.js APIs instead of Cloudflare Workers APIs, making it portable to any environment.

## Security Features

- **PKCE Required**: All public clients must use PKCE
- **Token Encryption**: User data encrypted with token-derived keys
- **Secure Secret Storage**: Client secrets hashed with SHA-256
- **Token Rotation**: Refresh tokens rotated on each use
- **Expiration Handling**: Automatic token cleanup
- **CORS Support**: Configurable CORS for browser clients

## License

MIT License - See LICENSE file for details.