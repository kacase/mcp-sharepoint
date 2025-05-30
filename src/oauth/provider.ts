/**
 * Generic OAuth 2.1 Provider implementation
 * Adapted from Cloudflare's workers-oauth-provider but using standard Node.js APIs
 */

import { Request, Response } from 'express';
import {
  OAuthProviderOptions,
  OAuthHelpers,
  HandlerWithFetch,
  HandlerConstructor,
  ClientInfo,
  Grant,
  Token
} from './types.js';
import { OAuthHelpersImpl } from './helpers.js';
import {
  hashSecret,
  generateRandomString,
  generateTokenId,
  wrapKeyWithToken,
  unwrapKeyWithToken,
  encryptProps,
  decryptProps,
  base64UrlEncode,
  DEFAULT_ACCESS_TOKEN_TTL,
  TOKEN_LENGTH
} from './crypto.js';

enum HandlerType {
  HANDLER_WITH_FETCH = 0,
  HANDLER_CONSTRUCTOR = 1
}

interface TypedHandler {
  type: HandlerType;
  handler: HandlerWithFetch | HandlerConstructor;
}

export class OAuthProvider {
  private typedApiHandlers: Array<[string, TypedHandler]> = [];
  private typedDefaultHandler: TypedHandler;
  private options: Required<Omit<OAuthProviderOptions, 'clientRegistrationEndpoint' | 'scopesSupported' | 'tokenExchangeCallback' | 'onError'>> & 
    Pick<OAuthProviderOptions, 'clientRegistrationEndpoint' | 'scopesSupported' | 'tokenExchangeCallback' | 'onError'>;

  constructor(options: OAuthProviderOptions) {
    const hasSingleHandlerConfig = !!(options.apiRoute && options.apiHandler);
    const hasMultiHandlerConfig = !!options.apiHandlers;

    if (hasSingleHandlerConfig && hasMultiHandlerConfig) {
      throw new TypeError(
        'Cannot use both apiRoute/apiHandler and apiHandlers. Use either apiRoute + apiHandler OR apiHandlers, not both.'
      );
    }

    if (!hasSingleHandlerConfig && !hasMultiHandlerConfig) {
      throw new TypeError(
        'Must provide either apiRoute + apiHandler OR apiHandlers. No API route configuration provided.'
      );
    }

    this.typedDefaultHandler = this.validateHandler(options.defaultHandler, 'defaultHandler');

    if (hasSingleHandlerConfig) {
      const apiHandler = this.validateHandler(options.apiHandler!, 'apiHandler');
      if (Array.isArray(options.apiRoute)) {
        options.apiRoute.forEach((route, index) => {
          this.validateEndpoint(route, `apiRoute[${index}]`);
          this.typedApiHandlers.push([route, apiHandler]);
        });
      } else {
        this.validateEndpoint(options.apiRoute!, 'apiRoute');
        this.typedApiHandlers.push([options.apiRoute!, apiHandler]);
      }
    } else {
      for (const [route, handler] of Object.entries(options.apiHandlers!)) {
        this.validateEndpoint(route, `apiHandlers key: ${route}`);
        this.typedApiHandlers.push([route, this.validateHandler(handler, `apiHandlers[${route}]`)]);
      }
    }

    this.validateEndpoint(options.authorizeEndpoint, 'authorizeEndpoint');
    this.validateEndpoint(options.tokenEndpoint, 'tokenEndpoint');
    if (options.clientRegistrationEndpoint) {
      this.validateEndpoint(options.clientRegistrationEndpoint, 'clientRegistrationEndpoint');
    }

    this.options = {
      accessTokenTTL: DEFAULT_ACCESS_TOKEN_TTL,
      allowImplicitFlow: false,
      disallowPublicClientRegistration: false,
      onError: ({ status, code, description }) => 
        console.warn(`OAuth error response: ${status} ${code} - ${description}`),
      ...options
    };
  }

  /**
   * Validates that an endpoint is either an absolute path or a full URL
   */
  private validateEndpoint(endpoint: string, name: string): void {
    if (this.isPath(endpoint)) {
      if (!endpoint.startsWith('/')) {
        throw new TypeError(`${name} path must be an absolute path starting with /`);
      }
    } else {
      try {
        new URL(endpoint);
      } catch (e) {
        throw new TypeError(`${name} must be either an absolute path starting with / or a valid URL`);
      }
    }
  }

  /**
   * Validates that a handler is either a HandlerWithFetch or constructor
   */
  private validateHandler(handler: HandlerWithFetch | HandlerConstructor, name: string): TypedHandler {
    if (typeof handler === 'object' && handler !== null && typeof handler.fetch === 'function') {
      return { type: HandlerType.HANDLER_WITH_FETCH, handler };
    }

    if (typeof handler === 'function') {
      return { type: HandlerType.HANDLER_CONSTRUCTOR, handler };
    }

    throw new TypeError(
      `${name} must be either an object with a fetch method or a constructor function`
    );
  }

  /**
   * Main middleware function for Express
   */
  middleware = async (req: Request, res: Response): Promise<void> => {
    try {
      const response = await this.handleRequest(req);
      
      // Copy response to Express response
      res.status(response.status || 200);
      
      // Set headers
      if (response.headers) {
        for (const [key, value] of Object.entries(response.headers)) {
          res.set(key, value);
        }
      }

      // Send body
      if (response.body) {
        res.send(response.body);
      } else {
        res.end();
      }
    } catch (error) {
      console.error('OAuth provider error:', error);
      res.status(500).json({ error: 'internal_server_error', error_description: 'Internal server error' });
    }
  };

  /**
   * Main request handler
   */
  private async handleRequest(request: Request): Promise<{
    status?: number;
    headers?: Record<string, string>;
    body?: any;
  }> {
    const url = new URL(request.url, `${request.protocol}://${request.get('host')}`);

    if (request.method === 'OPTIONS') {
      if (this.isApiRequest(url) || 
          url.pathname === '/.well-known/oauth-authorization-server' || 
          this.isTokenEndpoint(url) || 
          (this.options.clientRegistrationEndpoint && this.isClientRegistrationEndpoint(url))) {
        return this.addCorsHeaders({
          status: 204,
          headers: { 'Content-Length': '0' }
        }, request);
      }
    }

    if (url.pathname === '/.well-known/oauth-authorization-server') {
      const response = await this.handleMetadataDiscovery(url);
      return this.addCorsHeaders(response, request);
    }

    if (this.isTokenEndpoint(url)) {
      const response = await this.handleTokenRequest(request);
      return this.addCorsHeaders(response, request);
    }

    if (this.options.clientRegistrationEndpoint && this.isClientRegistrationEndpoint(url)) {
      const response = await this.handleClientRegistration(request);
      return this.addCorsHeaders(response, request);
    }

    if (this.isApiRequest(url)) {
      const response = await this.handleApiRequest(request);
      return this.addCorsHeaders(response, request);
    }

    // Default handler
    const ctx = { props: {} };
    if (this.typedDefaultHandler.type === HandlerType.HANDLER_WITH_FETCH) {
      const handler = this.typedDefaultHandler.handler as HandlerWithFetch;
      return await handler.fetch(request, {}, ctx) as any;
    } else {
      const HandlerClass = this.typedDefaultHandler.handler as HandlerConstructor;
      const handler = new HandlerClass(ctx, {});
      return await handler.fetch(request, {}, ctx) as any;
    }
  }

  /**
   * Determines if an endpoint configuration is a path or a full URL
   */
  private isPath(endpoint: string): boolean {
    return endpoint.startsWith('/');
  }

  /**
   * Matches a URL against an endpoint pattern
   */
  private matchEndpoint(url: URL, endpoint: string): boolean {
    if (this.isPath(endpoint)) {
      return url.pathname === endpoint;
    } else {
      const endpointUrl = new URL(endpoint);
      return url.hostname === endpointUrl.hostname && url.pathname === endpointUrl.pathname;
    }
  }

  /**
   * Checks if a URL matches the configured token endpoint
   */
  private isTokenEndpoint(url: URL): boolean {
    return this.matchEndpoint(url, this.options.tokenEndpoint);
  }

  /**
   * Checks if a URL matches the configured client registration endpoint
   */
  private isClientRegistrationEndpoint(url: URL): boolean {
    if (!this.options.clientRegistrationEndpoint) return false;
    return this.matchEndpoint(url, this.options.clientRegistrationEndpoint);
  }

  /**
   * Checks if a URL matches a specific API route
   */
  private matchApiRoute(url: URL, route: string): boolean {
    if (this.isPath(route)) {
      return url.pathname.startsWith(route);
    } else {
      const apiUrl = new URL(route);
      return url.hostname === apiUrl.hostname && url.pathname.startsWith(apiUrl.pathname);
    }
  }

  /**
   * Checks if a URL is an API request
   */
  private isApiRequest(url: URL): boolean {
    for (const [route, _] of this.typedApiHandlers) {
      if (this.matchApiRoute(url, route)) {
        return true;
      }
    }
    return false;
  }

  /**
   * Finds the appropriate API handler for a URL
   */
  private findApiHandlerForUrl(url: URL): TypedHandler | undefined {
    for (const [route, handler] of this.typedApiHandlers) {
      if (this.matchApiRoute(url, route)) {
        return handler;
      }
    }
    return undefined;
  }

  /**
   * Gets the full URL for an endpoint
   */
  private getFullEndpointUrl(endpoint: string, requestUrl: URL): string {
    if (this.isPath(endpoint)) {
      return `${requestUrl.origin}${endpoint}`;
    } else {
      return endpoint;
    }
  }

  /**
   * Adds CORS headers to a response
   */
  private addCorsHeaders(response: any, request: Request): any {
    const origin = request.headers.origin;
    if (!origin) {
      return response;
    }

    const newHeaders = {
      ...response.headers,
      'Access-Control-Allow-Origin': origin,
      'Access-Control-Allow-Methods': '*',
      'Access-Control-Allow-Headers': 'Authorization, *',
      'Access-Control-Max-Age': '86400'
    };

    return {
      ...response,
      headers: newHeaders
    };
  }

  /**
   * Handles the OAuth metadata discovery endpoint
   */
  private async handleMetadataDiscovery(requestUrl: URL): Promise<any> {
    const tokenEndpoint = this.getFullEndpointUrl(this.options.tokenEndpoint, requestUrl);
    const authorizeEndpoint = this.getFullEndpointUrl(this.options.authorizeEndpoint, requestUrl);
    let registrationEndpoint: string | undefined;

    if (this.options.clientRegistrationEndpoint) {
      registrationEndpoint = this.getFullEndpointUrl(this.options.clientRegistrationEndpoint, requestUrl);
    }

    const responseTypesSupported = ['code'];
    if (this.options.allowImplicitFlow) {
      responseTypesSupported.push('token');
    }

    const metadata = {
      issuer: new URL(tokenEndpoint).origin,
      authorization_endpoint: authorizeEndpoint,
      token_endpoint: tokenEndpoint,
      registration_endpoint: registrationEndpoint,
      scopes_supported: this.options.scopesSupported,
      response_types_supported: responseTypesSupported,
      response_modes_supported: ['query'],
      grant_types_supported: ['authorization_code', 'refresh_token'],
      token_endpoint_auth_methods_supported: ['client_secret_basic', 'client_secret_post', 'none'],
      revocation_endpoint: tokenEndpoint,
      code_challenge_methods_supported: ['plain', 'S256']
    };

    return {
      status: 200,
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(metadata)
    };
  }

  /**
   * Handles token requests
   */
  private async handleTokenRequest(request: Request): Promise<any> {
    if (request.method !== 'POST') {
      return this.createErrorResponse('invalid_request', 'Method not allowed', 405);
    }

    const contentType = request.headers['content-type'] || '';
    if (!contentType.includes('application/x-www-form-urlencoded')) {
      return this.createErrorResponse('invalid_request', 'Content-Type must be application/x-www-form-urlencoded', 400);
    }

    const body = request.body;
    const authHeader = request.headers.authorization;

    let clientId = '';
    let clientSecret = '';

    if (authHeader && authHeader.startsWith('Basic ')) {
      const credentials = Buffer.from(authHeader.substring(6), 'base64').toString();
      const [id, secret] = credentials.split(':');
      clientId = id;
      clientSecret = secret || '';
    } else {
      clientId = body.client_id;
      clientSecret = body.client_secret || '';
    }

    if (!clientId) {
      return this.createErrorResponse('invalid_client', 'Client ID is required', 401);
    }

    const clientInfo = await this.getClient(clientId);
    if (!clientInfo) {
      return this.createErrorResponse('invalid_client', 'Client not found', 401);
    }

    const isPublicClient = clientInfo.tokenEndpointAuthMethod === 'none';
    if (!isPublicClient) {
      if (!clientSecret) {
        return this.createErrorResponse('invalid_client', 'Client authentication failed: missing client_secret', 401);
      }
      if (!clientInfo.clientSecret) {
        return this.createErrorResponse(
          'invalid_client',
          'Client authentication failed: client has no registered secret',
          401
        );
      }
      const providedSecretHash = await hashSecret(clientSecret);
      if (providedSecretHash !== clientInfo.clientSecret) {
        return this.createErrorResponse('invalid_client', 'Client authentication failed: invalid client_secret', 401);
      }
    }

    const grantType = body.grant_type;
    if (grantType === 'authorization_code') {
      return this.handleAuthorizationCodeGrant(body, clientInfo);
    } else if (grantType === 'refresh_token') {
      return this.handleRefreshTokenGrant(body, clientInfo);
    } else {
      return this.createErrorResponse('unsupported_grant_type', 'Grant type not supported');
    }
  }

  /**
   * Handles authorization code grant
   */
  private async handleAuthorizationCodeGrant(body: any, clientInfo: ClientInfo): Promise<any> {
    const code = body.code;
    const redirectUri = body.redirect_uri;
    const codeVerifier = body.code_verifier;

    if (!code) {
      return this.createErrorResponse('invalid_request', 'Authorization code is required');
    }

    const codeParts = code.split(':');
    if (codeParts.length !== 3) {
      return this.createErrorResponse('invalid_grant', 'Invalid authorization code format');
    }

    const [userId, grantId, _] = codeParts;
    const grantKey = `grant:${userId}:${grantId}`;
    const grantData = await this.options.storage.get(grantKey) as Grant;

    if (!grantData) {
      return this.createErrorResponse('invalid_grant', 'Grant not found or authorization code expired');
    }

    if (!grantData.authCodeId) {
      return this.createErrorResponse('invalid_grant', 'Authorization code already used');
    }

    const codeHash = await hashSecret(code);
    if (codeHash !== grantData.authCodeId) {
      return this.createErrorResponse('invalid_grant', 'Invalid authorization code');
    }

    if (grantData.clientId !== clientInfo.clientId) {
      return this.createErrorResponse('invalid_grant', 'Client ID mismatch');
    }

    const isPkceEnabled = !!grantData.codeChallenge;
    if (!redirectUri && !isPkceEnabled) {
      return this.createErrorResponse('invalid_request', 'redirect_uri is required when not using PKCE');
    }

    if (redirectUri && !clientInfo.redirectUris.includes(redirectUri)) {
      return this.createErrorResponse('invalid_grant', 'Invalid redirect URI');
    }

    if (!isPkceEnabled && codeVerifier) {
      return this.createErrorResponse('invalid_request', 'code_verifier provided for a flow that did not use PKCE');
    }

    if (isPkceEnabled) {
      if (!codeVerifier) {
        return this.createErrorResponse('invalid_request', 'code_verifier is required for PKCE');
      }

      let calculatedChallenge: string;
      if (grantData.codeChallengeMethod === 'S256') {
        const encoder = new TextEncoder();
        const data = encoder.encode(codeVerifier);
        const hashBuffer = await crypto.subtle.digest('SHA-256', data);
        const hashArray = Array.from(new Uint8Array(hashBuffer));
        calculatedChallenge = base64UrlEncode(String.fromCharCode(...hashArray));
      } else {
        calculatedChallenge = codeVerifier;
      }

      if (calculatedChallenge !== grantData.codeChallenge) {
        return this.createErrorResponse('invalid_grant', 'Invalid PKCE code_verifier');
      }
    }

    const accessTokenSecret = generateRandomString(TOKEN_LENGTH);
    const refreshTokenSecret = generateRandomString(TOKEN_LENGTH);
    const accessToken = `${userId}:${grantId}:${accessTokenSecret}`;
    const refreshToken = `${userId}:${grantId}:${refreshTokenSecret}`;
    const accessTokenId = await generateTokenId(accessToken);
    const refreshTokenId = await generateTokenId(refreshToken);

    let accessTokenTTL = this.options.accessTokenTTL;
    const encryptionKey = await unwrapKeyWithToken(code, grantData.authCodeWrappedKey!);
    let grantEncryptionKey = encryptionKey;
    let accessTokenEncryptionKey = encryptionKey;
    let encryptedAccessTokenProps = grantData.encryptedProps;

    // Handle token exchange callback
    if (this.options.tokenExchangeCallback) {
      const decryptedProps = await decryptProps(encryptionKey, grantData.encryptedProps);
      let grantProps = decryptedProps;
      let accessTokenProps = decryptedProps;

      const callbackOptions = {
        grantType: 'authorization_code' as const,
        clientId: clientInfo.clientId,
        userId,
        scope: grantData.scope,
        props: decryptedProps
      };

      const callbackResult = await Promise.resolve(this.options.tokenExchangeCallback(callbackOptions));
      if (callbackResult) {
        if (callbackResult.newProps) {
          grantProps = callbackResult.newProps;
          if (!callbackResult.accessTokenProps) {
            accessTokenProps = callbackResult.newProps;
          }
        }
        if (callbackResult.accessTokenProps) {
          accessTokenProps = callbackResult.accessTokenProps;
        }
        if (callbackResult.accessTokenTTL !== undefined) {
          accessTokenTTL = callbackResult.accessTokenTTL;
        }
      }

      const grantResult = await encryptProps(grantProps);
      grantData.encryptedProps = grantResult.encryptedData;
      grantEncryptionKey = grantResult.key;

      if (accessTokenProps !== grantProps) {
        const tokenResult = await encryptProps(accessTokenProps);
        encryptedAccessTokenProps = tokenResult.encryptedData;
        accessTokenEncryptionKey = tokenResult.key;
      } else {
        encryptedAccessTokenProps = grantData.encryptedProps;
        accessTokenEncryptionKey = grantEncryptionKey;
      }
    }

    const now = Math.floor(Date.now() / 1000);
    const accessTokenExpiresAt = now + accessTokenTTL;
    const accessTokenWrappedKey = await wrapKeyWithToken(accessToken, accessTokenEncryptionKey);
    const refreshTokenWrappedKey = await wrapKeyWithToken(refreshToken, grantEncryptionKey);

    // Update grant
    delete grantData.authCodeId;
    delete grantData.codeChallenge;
    delete grantData.codeChallengeMethod;
    delete grantData.authCodeWrappedKey;
    grantData.refreshTokenId = refreshTokenId;
    grantData.refreshTokenWrappedKey = refreshTokenWrappedKey;
    grantData.previousRefreshTokenId = undefined;
    grantData.previousRefreshTokenWrappedKey = undefined;

    await this.options.storage.put(grantKey, grantData);

    // Store access token
    const accessTokenData: Token = {
      id: accessTokenId,
      grantId,
      userId,
      createdAt: now,
      expiresAt: accessTokenExpiresAt,
      wrappedEncryptionKey: accessTokenWrappedKey,
      grant: {
        clientId: grantData.clientId,
        scope: grantData.scope,
        encryptedProps: encryptedAccessTokenProps
      }
    };

    await this.options.storage.put(
      `token:${userId}:${grantId}:${accessTokenId}`,
      accessTokenData,
      { expirationTtl: accessTokenTTL }
    );

    return {
      status: 200,
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        access_token: accessToken,
        token_type: 'bearer',
        expires_in: accessTokenTTL,
        refresh_token: refreshToken,
        scope: grantData.scope.join(' ')
      })
    };
  }

  /**
   * Handles refresh token grant
   */
  private async handleRefreshTokenGrant(body: any, clientInfo: ClientInfo): Promise<any> {
    const refreshToken = body.refresh_token;
    if (!refreshToken) {
      return this.createErrorResponse('invalid_request', 'Refresh token is required');
    }

    const tokenParts = refreshToken.split(':');
    if (tokenParts.length !== 3) {
      return this.createErrorResponse('invalid_grant', 'Invalid token format');
    }

    const [userId, grantId, _] = tokenParts;
    const providedTokenHash = await generateTokenId(refreshToken);
    const grantKey = `grant:${userId}:${grantId}`;
    const grantData = await this.options.storage.get(grantKey) as Grant;

    if (!grantData) {
      return this.createErrorResponse('invalid_grant', 'Grant not found');
    }

    const isCurrentToken = grantData.refreshTokenId === providedTokenHash;
    const isPreviousToken = grantData.previousRefreshTokenId === providedTokenHash;

    if (!isCurrentToken && !isPreviousToken) {
      return this.createErrorResponse('invalid_grant', 'Invalid refresh token');
    }

    if (grantData.clientId !== clientInfo.clientId) {
      return this.createErrorResponse('invalid_grant', 'Client ID mismatch');
    }

    const accessTokenSecret = generateRandomString(TOKEN_LENGTH);
    const newAccessToken = `${userId}:${grantId}:${accessTokenSecret}`;
    const accessTokenId = await generateTokenId(newAccessToken);
    const refreshTokenSecret = generateRandomString(TOKEN_LENGTH);
    const newRefreshToken = `${userId}:${grantId}:${refreshTokenSecret}`;
    const newRefreshTokenId = await generateTokenId(newRefreshToken);

    let accessTokenTTL = this.options.accessTokenTTL;
    let wrappedKeyToUse: string;

    if (isCurrentToken) {
      wrappedKeyToUse = grantData.refreshTokenWrappedKey!;
    } else {
      wrappedKeyToUse = grantData.previousRefreshTokenWrappedKey!;
    }

    const encryptionKey = await unwrapKeyWithToken(refreshToken, wrappedKeyToUse);
    let grantEncryptionKey = encryptionKey;
    let accessTokenEncryptionKey = encryptionKey;
    let encryptedAccessTokenProps = grantData.encryptedProps;

    // Handle token exchange callback
    if (this.options.tokenExchangeCallback) {
      const decryptedProps = await decryptProps(encryptionKey, grantData.encryptedProps);
      let grantProps = decryptedProps;
      let accessTokenProps = decryptedProps;

      const callbackOptions = {
        grantType: 'refresh_token' as const,
        clientId: clientInfo.clientId,
        userId,
        scope: grantData.scope,
        props: decryptedProps
      };

      const callbackResult = await Promise.resolve(this.options.tokenExchangeCallback(callbackOptions));
      let grantPropsChanged = false;

      if (callbackResult) {
        if (callbackResult.newProps) {
          grantProps = callbackResult.newProps;
          grantPropsChanged = true;
          if (!callbackResult.accessTokenProps) {
            accessTokenProps = callbackResult.newProps;
          }
        }
        if (callbackResult.accessTokenProps) {
          accessTokenProps = callbackResult.accessTokenProps;
        }
        if (callbackResult.accessTokenTTL !== undefined) {
          accessTokenTTL = callbackResult.accessTokenTTL;
        }
      }

      if (grantPropsChanged) {
        const grantResult = await encryptProps(grantProps);
        grantData.encryptedProps = grantResult.encryptedData;
        if (grantResult.key !== encryptionKey) {
          grantEncryptionKey = grantResult.key;
          wrappedKeyToUse = await wrapKeyWithToken(refreshToken, grantEncryptionKey);
        } else {
          grantEncryptionKey = grantResult.key;
        }
      }

      if (accessTokenProps !== grantProps) {
        const tokenResult = await encryptProps(accessTokenProps);
        encryptedAccessTokenProps = tokenResult.encryptedData;
        accessTokenEncryptionKey = tokenResult.key;
      } else {
        encryptedAccessTokenProps = grantData.encryptedProps;
        accessTokenEncryptionKey = grantEncryptionKey;
      }
    }

    const now = Math.floor(Date.now() / 1000);
    const accessTokenExpiresAt = now + accessTokenTTL;
    const accessTokenWrappedKey = await wrapKeyWithToken(newAccessToken, accessTokenEncryptionKey);
    const newRefreshTokenWrappedKey = await wrapKeyWithToken(newRefreshToken, grantEncryptionKey);

    // Update grant with new refresh token
    grantData.previousRefreshTokenId = providedTokenHash;
    grantData.previousRefreshTokenWrappedKey = wrappedKeyToUse;
    grantData.refreshTokenId = newRefreshTokenId;
    grantData.refreshTokenWrappedKey = newRefreshTokenWrappedKey;

    await this.options.storage.put(grantKey, grantData);

    // Store new access token
    const accessTokenData: Token = {
      id: accessTokenId,
      grantId,
      userId,
      createdAt: now,
      expiresAt: accessTokenExpiresAt,
      wrappedEncryptionKey: accessTokenWrappedKey,
      grant: {
        clientId: grantData.clientId,
        scope: grantData.scope,
        encryptedProps: encryptedAccessTokenProps
      }
    };

    await this.options.storage.put(
      `token:${userId}:${grantId}:${accessTokenId}`,
      accessTokenData,
      { expirationTtl: accessTokenTTL }
    );

    return {
      status: 200,
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        access_token: newAccessToken,
        token_type: 'bearer',
        expires_in: accessTokenTTL,
        refresh_token: newRefreshToken,
        scope: grantData.scope.join(' ')
      })
    };
  }

  /**
   * Handles client registration
   */
  private async handleClientRegistration(request: Request): Promise<any> {
    if (!this.options.clientRegistrationEndpoint) {
      return this.createErrorResponse('not_implemented', 'Client registration is not enabled', 501);
    }

    if (request.method !== 'POST') {
      return this.createErrorResponse('invalid_request', 'Method not allowed', 405);
    }

    const contentLength = parseInt(request.headers['content-length'] || '0', 10);
    if (contentLength > 1048576) {
      return this.createErrorResponse('invalid_request', 'Request payload too large, must be under 1 MiB', 413);
    }

    let clientMetadata: any;
    try {
      const text = JSON.stringify(request.body);
      if (text.length > 1048576) {
        return this.createErrorResponse('invalid_request', 'Request payload too large, must be under 1 MiB', 413);
      }
      clientMetadata = request.body;
    } catch (error) {
      return this.createErrorResponse('invalid_request', 'Invalid JSON payload', 400);
    }

    const validateStringField = (field: any): string | undefined => {
      if (field === undefined) return undefined;
      if (typeof field !== 'string') throw new Error('Field must be a string');
      return field;
    };

    const validateStringArray = (arr: any): string[] | undefined => {
      if (arr === undefined) return undefined;
      if (!Array.isArray(arr)) throw new Error('Field must be an array');
      for (const item of arr) {
        if (typeof item !== 'string') throw new Error('All array elements must be strings');
      }
      return arr;
    };

    const authMethod = validateStringField(clientMetadata.token_endpoint_auth_method) || 'client_secret_basic';
    const isPublicClient = authMethod === 'none';

    if (isPublicClient && this.options.disallowPublicClientRegistration) {
      return this.createErrorResponse('invalid_client_metadata', 'Public client registration is not allowed');
    }

    const clientId = generateRandomString(16);
    let clientSecret: string | undefined;
    let hashedSecret: string | undefined;

    if (!isPublicClient) {
      clientSecret = generateRandomString(32);
      hashedSecret = await hashSecret(clientSecret);
    }

    let clientInfo: ClientInfo;
    try {
      const redirectUris = validateStringArray(clientMetadata.redirect_uris);
      if (!redirectUris || redirectUris.length === 0) {
        throw new Error('At least one redirect URI is required');
      }

      clientInfo = {
        clientId,
        redirectUris,
        clientName: validateStringField(clientMetadata.client_name),
        logoUri: validateStringField(clientMetadata.logo_uri),
        clientUri: validateStringField(clientMetadata.client_uri),
        policyUri: validateStringField(clientMetadata.policy_uri),
        tosUri: validateStringField(clientMetadata.tos_uri),
        jwksUri: validateStringField(clientMetadata.jwks_uri),
        contacts: validateStringArray(clientMetadata.contacts),
        grantTypes: validateStringArray(clientMetadata.grant_types) || ['authorization_code', 'refresh_token'],
        responseTypes: validateStringArray(clientMetadata.response_types) || ['code'],
        registrationDate: Math.floor(Date.now() / 1000),
        tokenEndpointAuthMethod: authMethod
      };

      if (!isPublicClient && hashedSecret) {
        clientInfo.clientSecret = hashedSecret;
      }
    } catch (error) {
      return this.createErrorResponse(
        'invalid_client_metadata',
        error instanceof Error ? error.message : 'Invalid client metadata'
      );
    }

    await this.options.storage.put(`client:${clientId}`, clientInfo);

    const response: any = {
      client_id: clientInfo.clientId,
      redirect_uris: clientInfo.redirectUris,
      client_name: clientInfo.clientName,
      logo_uri: clientInfo.logoUri,
      client_uri: clientInfo.clientUri,
      policy_uri: clientInfo.policyUri,
      tos_uri: clientInfo.tosUri,
      jwks_uri: clientInfo.jwksUri,
      contacts: clientInfo.contacts,
      grant_types: clientInfo.grantTypes,
      response_types: clientInfo.responseTypes,
      token_endpoint_auth_method: clientInfo.tokenEndpointAuthMethod,
      registration_client_uri: `${this.options.clientRegistrationEndpoint}/${clientId}`,
      client_id_issued_at: clientInfo.registrationDate
    };

    if (clientSecret) {
      response.client_secret = clientSecret;
    }

    return {
      status: 201,
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(response)
    };
  }

  /**
   * Handles API requests with token validation
   */
  private async handleApiRequest(request: Request): Promise<any> {
    const authHeader = request.headers.authorization;
    if (!authHeader || !authHeader.startsWith('Bearer ')) {
      return this.createErrorResponse('invalid_token', 'Missing or invalid access token', 401, {
        'WWW-Authenticate': 'Bearer realm="OAuth", error="invalid_token", error_description="Missing or invalid access token"'
      });
    }

    const accessToken = authHeader.substring(7);
    const tokenParts = accessToken.split(':');
    if (tokenParts.length !== 3) {
      return this.createErrorResponse('invalid_token', 'Invalid token format', 401, {
        'WWW-Authenticate': 'Bearer realm="OAuth", error="invalid_token"'
      });
    }

    const [userId, grantId, _] = tokenParts;
    const accessTokenId = await generateTokenId(accessToken);
    const tokenKey = `token:${userId}:${grantId}:${accessTokenId}`;
    const tokenData = await this.options.storage.get(tokenKey) as Token;

    if (!tokenData) {
      return this.createErrorResponse('invalid_token', 'Invalid access token', 401, {
        'WWW-Authenticate': 'Bearer realm="OAuth", error="invalid_token"'
      });
    }

    const now = Math.floor(Date.now() / 1000);
    if (tokenData.expiresAt < now) {
      return this.createErrorResponse('invalid_token', 'Access token expired', 401, {
        'WWW-Authenticate': 'Bearer realm="OAuth", error="invalid_token"'
      });
    }

    const encryptionKey = await unwrapKeyWithToken(accessToken, tokenData.wrappedEncryptionKey);
    const decryptedProps = await decryptProps(encryptionKey, tokenData.grant.encryptedProps);

    const ctx = { props: decryptedProps };
    const url = new URL(request.url, `${request.protocol}://${request.get('host')}`);
    const apiHandler = this.findApiHandlerForUrl(url);

    if (!apiHandler) {
      return this.createErrorResponse('invalid_request', 'No handler found for API route', 404);
    }

    if (apiHandler.type === HandlerType.HANDLER_WITH_FETCH) {
      const handler = apiHandler.handler as HandlerWithFetch;
      return await handler.fetch(request, {}, ctx) as any;
    } else {
      const HandlerClass = apiHandler.handler as HandlerConstructor;
      const handler = new HandlerClass(ctx, {});
      return await handler.fetch(request, {}, ctx) as any;
    }
  }

  /**
   * Creates OAuth helpers instance
   */
  createOAuthHelpers(): OAuthHelpers {
    return new OAuthHelpersImpl(this.options.storage, {
      allowImplicitFlow: this.options.allowImplicitFlow,
      accessTokenTTL: this.options.accessTokenTTL
    });
  }

  /**
   * Gets client information
   */
  private async getClient(clientId: string): Promise<ClientInfo | null> {
    const clientKey = `client:${clientId}`;
    return await this.options.storage.get(clientKey);
  }

  /**
   * Creates error responses
   */
  private createErrorResponse(
    code: string, 
    description: string, 
    status: number = 400, 
    headers: Record<string, string> = {}
  ): any {
    const customErrorResponse = this.options.onError?.({ code, description, status, headers });
    if (customErrorResponse) return customErrorResponse;

    const body = JSON.stringify({
      error: code,
      error_description: description
    });

    return {
      status,
      headers: {
        'Content-Type': 'application/json',
        ...headers
      },
      body
    };
  }
}