/**
 * Generic OAuth Provider - Main exports
 * 
 * A complete OAuth 2.1 provider implementation that works with any Node.js environment.
 * Adapted from Cloudflare's workers-oauth-provider but using standard APIs.
 */

export { OAuthProvider } from './provider.js';
export { MemoryOAuthStorage, RedisOAuthStorage, FileSystemOAuthStorage } from './storage.js';
export { OAuthHelpersImpl } from './helpers.js';
export * from './types.js';
export * from './crypto.js';

// Re-export commonly used items for convenience
export type {
  OAuthProviderOptions,
  OAuthStorage,
  OAuthHelpers,
  ClientInfo,
  AuthRequest,
  Grant,
  Token,
  TokenExchangeCallbackOptions,
  TokenExchangeCallbackResult
} from './types.js';