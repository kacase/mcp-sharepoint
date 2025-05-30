/**
 * OAuth helpers implementation
 * Provides utilities for OAuth operations
 */

import { Request } from 'express';
import { 
  OAuthHelpers, 
  AuthRequest, 
  ClientInfo, 
  CompleteAuthorizationOptions,
  ListOptions,
  ListResult,
  GrantSummary,
  Grant,
  OAuthStorage
} from './types.js';
import { 
  generateRandomString, 
  hashSecret, 
  encryptProps, 
  generateTokenId,
  wrapKeyWithToken,
  DEFAULT_ACCESS_TOKEN_TTL,
  TOKEN_LENGTH
} from './crypto.js';

export class OAuthHelpersImpl implements OAuthHelpers {
  constructor(
    private storage: OAuthStorage,
    private options: {
      allowImplicitFlow?: boolean;
      accessTokenTTL?: number;
    }
  ) {}

  /**
   * Parses an OAuth authorization request from the HTTP request
   */
  async parseAuthRequest(request: Request): Promise<AuthRequest> {
    const url = new URL(request.url, `${request.protocol}://${request.get('host')}`);
    
    const responseType = url.searchParams.get('response_type') || '';
    const clientId = url.searchParams.get('client_id') || '';
    const redirectUri = url.searchParams.get('redirect_uri') || '';
    const scope = (url.searchParams.get('scope') || '').split(' ').filter(Boolean);
    const state = url.searchParams.get('state') || '';
    const codeChallenge = url.searchParams.get('code_challenge') || undefined;
    const codeChallengeMethod = url.searchParams.get('code_challenge_method') || 'plain';

    if (responseType === 'token' && !this.options.allowImplicitFlow) {
      throw new Error('The implicit grant flow is not enabled for this provider');
    }

    if (clientId) {
      const clientInfo = await this.lookupClient(clientId);
      if (clientInfo && redirectUri) {
        if (!clientInfo.redirectUris.includes(redirectUri)) {
          throw new Error(
            'Invalid redirect URI. The redirect URI provided does not match any registered URI for this client.'
          );
        }
      }
    }

    return {
      responseType,
      clientId,
      redirectUri,
      scope,
      state,
      codeChallenge,
      codeChallengeMethod
    };
  }

  /**
   * Looks up a client by its client ID
   */
  async lookupClient(clientId: string): Promise<ClientInfo | null> {
    const clientKey = `client:${clientId}`;
    return await this.storage.get(clientKey);
  }

  /**
   * Completes an authorization request by creating a grant and either:
   * - For authorization code flow: generating an authorization code
   * - For implicit flow: generating an access token directly
   */
  async completeAuthorization(options: CompleteAuthorizationOptions): Promise<{ redirectTo: string }> {
    const grantId = generateRandomString(16);
    const { encryptedData, key: encryptionKey } = await encryptProps(options.props);
    const now = Math.floor(Date.now() / 1000);

    if (options.request.responseType === 'token') {
      // Implicit flow - return access token directly
      const accessTokenSecret = generateRandomString(TOKEN_LENGTH);
      const accessToken = `${options.userId}:${grantId}:${accessTokenSecret}`;
      const accessTokenId = await generateTokenId(accessToken);
      const accessTokenTTL = this.options.accessTokenTTL || DEFAULT_ACCESS_TOKEN_TTL;
      const accessTokenExpiresAt = now + accessTokenTTL;
      const accessTokenWrappedKey = await wrapKeyWithToken(accessToken, encryptionKey);

      const grant: Grant = {
        id: grantId,
        clientId: options.request.clientId,
        userId: options.userId,
        scope: options.scope,
        metadata: options.metadata,
        encryptedProps: encryptedData,
        createdAt: now
      };

      const grantKey = `grant:${options.userId}:${grantId}`;
      await this.storage.put(grantKey, grant);

      const accessTokenData = {
        id: accessTokenId,
        grantId,
        userId: options.userId,
        createdAt: now,
        expiresAt: accessTokenExpiresAt,
        wrappedEncryptionKey: accessTokenWrappedKey,
        grant: {
          clientId: options.request.clientId,
          scope: options.scope,
          encryptedProps: encryptedData
        }
      };

      await this.storage.put(
        `token:${options.userId}:${grantId}:${accessTokenId}`,
        accessTokenData,
        { expirationTtl: accessTokenTTL }
      );

      const redirectUrl = new URL(options.request.redirectUri);
      const fragment = new URLSearchParams();
      fragment.set('access_token', accessToken);
      fragment.set('token_type', 'bearer');
      fragment.set('expires_in', accessTokenTTL.toString());
      fragment.set('scope', options.scope.join(' '));
      if (options.request.state) {
        fragment.set('state', options.request.state);
      }
      redirectUrl.hash = fragment.toString();
      
      return { redirectTo: redirectUrl.toString() };
    } else {
      // Authorization code flow
      const authCodeSecret = generateRandomString(32);
      const authCode = `${options.userId}:${grantId}:${authCodeSecret}`;
      const authCodeId = await hashSecret(authCode);
      const authCodeWrappedKey = await wrapKeyWithToken(authCode, encryptionKey);

      const grant: Grant = {
        id: grantId,
        clientId: options.request.clientId,
        userId: options.userId,
        scope: options.scope,
        metadata: options.metadata,
        encryptedProps: encryptedData,
        createdAt: now,
        authCodeId,
        authCodeWrappedKey,
        codeChallenge: options.request.codeChallenge,
        codeChallengeMethod: options.request.codeChallengeMethod
      };

      const grantKey = `grant:${options.userId}:${grantId}`;
      const codeExpiresIn = 600; // 10 minutes
      await this.storage.put(grantKey, grant, { expirationTtl: codeExpiresIn });

      const redirectUrl = new URL(options.request.redirectUri);
      redirectUrl.searchParams.set('code', authCode);
      if (options.request.state) {
        redirectUrl.searchParams.set('state', options.request.state);
      }

      return { redirectTo: redirectUrl.toString() };
    }
  }

  /**
   * Creates a new OAuth client
   */
  async createClient(clientInfo: Partial<ClientInfo>): Promise<ClientInfo> {
    const clientId = generateRandomString(16);
    const tokenEndpointAuthMethod = clientInfo.tokenEndpointAuthMethod || 'client_secret_basic';
    const isPublicClient = tokenEndpointAuthMethod === 'none';

    const newClient: ClientInfo = {
      clientId,
      redirectUris: clientInfo.redirectUris || [],
      clientName: clientInfo.clientName,
      logoUri: clientInfo.logoUri,
      clientUri: clientInfo.clientUri,
      policyUri: clientInfo.policyUri,
      tosUri: clientInfo.tosUri,
      jwksUri: clientInfo.jwksUri,
      contacts: clientInfo.contacts,
      grantTypes: clientInfo.grantTypes || ['authorization_code', 'refresh_token'],
      responseTypes: clientInfo.responseTypes || ['code'],
      registrationDate: Math.floor(Date.now() / 1000),
      tokenEndpointAuthMethod
    };

    let clientSecret: string | undefined;
    if (!isPublicClient) {
      clientSecret = generateRandomString(32);
      newClient.clientSecret = await hashSecret(clientSecret);
    }

    await this.storage.put(`client:${clientId}`, newClient);

    // Return client with unhashed secret for the caller
    const clientResponse = { ...newClient };
    if (!isPublicClient && clientSecret) {
      clientResponse.clientSecret = clientSecret;
    }

    return clientResponse;
  }

  /**
   * Lists all registered OAuth clients with pagination support
   */
  async listClients(options?: ListOptions): Promise<ListResult<ClientInfo>> {
    const listOptions = {
      prefix: 'client:',
      limit: options?.limit,
      cursor: options?.cursor
    };

    const response = await this.storage.list(listOptions);
    const clients: ClientInfo[] = [];

    const promises = response.keys.map(async (key) => {
      const clientId = key.name.substring('client:'.length);
      const client = await this.lookupClient(clientId);
      if (client) {
        clients.push(client);
      }
    });

    await Promise.all(promises);

    return {
      items: clients,
      cursor: response.list_complete ? undefined : response.cursor
    };
  }

  /**
   * Updates an existing OAuth client
   */
  async updateClient(clientId: string, updates: Partial<ClientInfo>): Promise<ClientInfo | null> {
    const client = await this.lookupClient(clientId);
    if (!client) {
      return null;
    }

    const authMethod = updates.tokenEndpointAuthMethod || client.tokenEndpointAuthMethod || 'client_secret_basic';
    const isPublicClient = authMethod === 'none';

    let secretToStore = client.clientSecret;
    let originalSecret: string | undefined;

    if (isPublicClient) {
      secretToStore = undefined;
    } else if (updates.clientSecret) {
      originalSecret = updates.clientSecret;
      secretToStore = await hashSecret(updates.clientSecret);
    }

    const updatedClient: ClientInfo = {
      ...client,
      ...updates,
      clientId: client.clientId, // Ensure clientId doesn't change
      tokenEndpointAuthMethod: authMethod
    };

    if (!isPublicClient && secretToStore) {
      updatedClient.clientSecret = secretToStore;
    } else {
      delete updatedClient.clientSecret;
    }

    await this.storage.put(`client:${clientId}`, updatedClient);

    // Return client with unhashed secret if it was updated
    const response = { ...updatedClient };
    if (!isPublicClient && originalSecret) {
      response.clientSecret = originalSecret;
    }

    return response;
  }

  /**
   * Deletes an OAuth client
   */
  async deleteClient(clientId: string): Promise<void> {
    await this.storage.delete(`client:${clientId}`);
  }

  /**
   * Lists all authorization grants for a specific user with pagination support
   */
  async listUserGrants(userId: string, options?: ListOptions): Promise<ListResult<GrantSummary>> {
    const listOptions = {
      prefix: `grant:${userId}:`,
      limit: options?.limit,
      cursor: options?.cursor
    };

    const response = await this.storage.list(listOptions);
    const grantSummaries: GrantSummary[] = [];

    const promises = response.keys.map(async (key) => {
      const grantData = await this.storage.get(key.name) as Grant;
      if (grantData) {
        const summary: GrantSummary = {
          id: grantData.id,
          clientId: grantData.clientId,
          userId: grantData.userId,
          scope: grantData.scope,
          metadata: grantData.metadata,
          createdAt: grantData.createdAt
        };
        grantSummaries.push(summary);
      }
    });

    await Promise.all(promises);

    return {
      items: grantSummaries,
      cursor: response.list_complete ? undefined : response.cursor
    };
  }

  /**
   * Revokes an authorization grant and all its associated access tokens
   */
  async revokeGrant(grantId: string, userId: string): Promise<void> {
    const grantKey = `grant:${userId}:${grantId}`;
    const tokenPrefix = `token:${userId}:${grantId}:`;

    // Delete all associated tokens
    let cursor: string | undefined;
    let allTokensDeleted = false;

    while (!allTokensDeleted) {
      const listOptions = {
        prefix: tokenPrefix,
        cursor
      };

      const result = await this.storage.list(listOptions);

      if (result.keys.length > 0) {
        await Promise.all(
          result.keys.map((key) => this.storage.delete(key.name))
        );
      }

      if (result.list_complete) {
        allTokensDeleted = true;
      } else {
        cursor = result.cursor;
      }
    }

    // Delete the grant itself
    await this.storage.delete(grantKey);
  }
}