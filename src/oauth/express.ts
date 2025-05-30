/**
 * Express integration for OAuth Provider
 */

import express, { Request, Response, NextFunction, Application } from 'express';
import { OAuthProvider } from './provider.js';
import { MemoryOAuthStorage } from './storage.js';
import { OAuthProviderOptions, HandlerWithFetch } from './types.js';

/**
 * Express-specific OAuth provider that handles routing and middleware
 */
export class ExpressOAuthProvider {
  private provider: OAuthProvider;
  private app: Application;

  constructor(options: Omit<OAuthProviderOptions, 'defaultHandler'> & {
    defaultHandler?: HandlerWithFetch;
  }) {
    // Create default handler if none provided
    const defaultHandler: HandlerWithFetch = options.defaultHandler || {
      fetch: async (req: Request) => ({
        status: 404,
        headers: { 'Content-Type': 'text/plain' },
        body: 'Not Found'
      })
    };

    this.provider = new OAuthProvider({
      ...options,
      defaultHandler
    });

    this.app = express();
    this.setupMiddleware();
  }

  private setupMiddleware(): void {
    // Parse URL-encoded bodies for token endpoint
    this.app.use(express.urlencoded({ extended: true }));
    
    // Parse JSON bodies for client registration
    this.app.use(express.json());

    // Use the OAuth provider middleware
    this.app.use(this.provider.middleware);
  }

  /**
   * Get the Express app instance
   */
  getApp(): Application {
    return this.app;
  }

  /**
   * Create OAuth helpers for use in your application
   */
  createHelpers() {
    return this.provider.createOAuthHelpers();
  }

  /**
   * Mount the OAuth provider on an existing Express app
   */
  static mount(app: Application, path: string, options: Omit<OAuthProviderOptions, 'defaultHandler'> & {
    defaultHandler?: HandlerWithFetch;
  }): ExpressOAuthProvider {
    const oauthProvider = new ExpressOAuthProvider(options);
    app.use(path, oauthProvider.getApp());
    return oauthProvider;
  }
}

/**
 * Create Express middleware for token validation
 */
export function createTokenValidationMiddleware(
  storage: any,
  options: { 
    onError?: (error: any) => void;
    extractProps?: boolean;
  } = {}
) {
  return async (req: Request, res: Response, next: NextFunction) => {
    try {
      const authHeader = req.headers.authorization;
      
      if (!authHeader || !authHeader.startsWith('Bearer ')) {
        return res.status(401).json({
          error: 'invalid_token',
          error_description: 'Missing or invalid access token'
        });
      }

      const accessToken = authHeader.substring(7);
      const tokenParts = accessToken.split(':');
      
      if (tokenParts.length !== 3) {
        return res.status(401).json({
          error: 'invalid_token',
          error_description: 'Invalid token format'
        });
      }

      const [userId, grantId, _] = tokenParts;
      const { generateTokenId, unwrapKeyWithToken, decryptProps } = await import('./crypto.js');
      
      const accessTokenId = await generateTokenId(accessToken);
      const tokenKey = `token:${userId}:${grantId}:${accessTokenId}`;
      const tokenData = await storage.get(tokenKey);

      if (!tokenData) {
        return res.status(401).json({
          error: 'invalid_token',
          error_description: 'Invalid access token'
        });
      }

      const now = Math.floor(Date.now() / 1000);
      if (tokenData.expiresAt < now) {
        return res.status(401).json({
          error: 'invalid_token',
          error_description: 'Access token expired'
        });
      }

      // Attach user info to request
      req.oauth = {
        userId,
        grantId,
        accessTokenId,
        clientId: tokenData.grant.clientId,
        scope: tokenData.grant.scope
      };

      // Optionally decrypt and attach props
      if (options.extractProps) {
        try {
          const encryptionKey = await unwrapKeyWithToken(accessToken, tokenData.wrappedEncryptionKey);
          const decryptedProps = await decryptProps(encryptionKey, tokenData.grant.encryptedProps);
          req.oauth.props = decryptedProps;
        } catch (error) {
          console.warn('Failed to decrypt token props:', error);
        }
      }

      next();
    } catch (error) {
      if (options.onError) {
        options.onError(error);
      }
      res.status(500).json({
        error: 'internal_server_error',
        error_description: 'Internal server error'
      });
    }
  };
}

/**
 * Express route handler that integrates with MCP StreamableHTTPServerTransport
 */
export function createMCPOAuthHandler(
  mcpTransport: any,
  oauthProvider: ExpressOAuthProvider
) {
  const app = express();
  
  // OAuth endpoints (authorization, token, metadata)
  app.use('/', oauthProvider.getApp());
  
  // Protected MCP endpoints
  app.use('/mcp', 
    createTokenValidationMiddleware(oauthProvider.createHelpers(), { extractProps: true }),
    (req: Request, res: Response, next: NextFunction) => {
      // Add OAuth context to MCP request
      req.oauth = req.oauth || {};
      next();
    },
    mcpTransport.expressMiddleware
  );

  return app;
}

// Extend Express Request interface to include OAuth data
declare global {
  namespace Express {
    interface Request {
      oauth?: {
        userId: string;
        grantId: string;
        accessTokenId: string;
        clientId: string;
        scope: string[];
        props?: any;
      };
    }
  }
}