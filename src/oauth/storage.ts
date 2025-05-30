/**
 * Storage implementations for OAuth provider
 */

import { OAuthStorage } from './types.js';

/**
 * In-memory storage implementation for development/testing
 * WARNING: This will lose all data when the process restarts
 */
export class MemoryOAuthStorage implements OAuthStorage {
  private data = new Map<string, { value: any; expiresAt?: number }>();

  async get(key: string): Promise<any> {
    const item = this.data.get(key);
    if (!item) return null;
    
    if (item.expiresAt && Date.now() > item.expiresAt) {
      this.data.delete(key);
      return null;
    }
    
    return item.value;
  }

  async put(key: string, value: any, options?: { expirationTtl?: number }): Promise<void> {
    const item: { value: any; expiresAt?: number } = { value };
    
    if (options?.expirationTtl) {
      item.expiresAt = Date.now() + (options.expirationTtl * 1000);
    }
    
    this.data.set(key, item);
  }

  async delete(key: string): Promise<void> {
    this.data.delete(key);
  }

  async list(options: { prefix: string; limit?: number; cursor?: string }): Promise<{
    keys: Array<{ name: string }>;
    list_complete: boolean;
    cursor?: string;
  }> {
    const allKeys = Array.from(this.data.keys())
      .filter(key => key.startsWith(options.prefix))
      .sort();

    const limit = options.limit || 1000;
    let startIndex = 0;

    // Handle cursor for pagination
    if (options.cursor) {
      const cursorIndex = allKeys.indexOf(options.cursor);
      if (cursorIndex >= 0) {
        startIndex = cursorIndex + 1;
      }
    }

    const keys = allKeys
      .slice(startIndex, startIndex + limit)
      .map(name => ({ name }));

    const hasMore = startIndex + limit < allKeys.length;
    const cursor = hasMore ? allKeys[startIndex + limit - 1] : undefined;

    return {
      keys,
      list_complete: !hasMore,
      cursor
    };
  }

  /**
   * Get all keys (for debugging)
   */
  getAllKeys(): string[] {
    return Array.from(this.data.keys());
  }

  /**
   * Clear all data (for testing)
   */
  clear(): void {
    this.data.clear();
  }

  /**
   * Get data size (for debugging)
   */
  size(): number {
    return this.data.size;
  }
}

/**
 * Redis storage implementation for production use
 * Requires redis client to be passed in
 */
export class RedisOAuthStorage implements OAuthStorage {
  constructor(private redis: any) {}

  async get(key: string): Promise<any> {
    const value = await this.redis.get(key);
    return value ? JSON.parse(value) : null;
  }

  async put(key: string, value: any, options?: { expirationTtl?: number }): Promise<void> {
    const serialized = JSON.stringify(value);
    
    if (options?.expirationTtl) {
      await this.redis.setex(key, options.expirationTtl, serialized);
    } else {
      await this.redis.set(key, serialized);
    }
  }

  async delete(key: string): Promise<void> {
    await this.redis.del(key);
  }

  async list(options: { prefix: string; limit?: number; cursor?: string }): Promise<{
    keys: Array<{ name: string }>;
    list_complete: boolean;
    cursor?: string;
  }> {
    const pattern = `${options.prefix}*`;
    const limit = options.limit || 1000;
    
    // Use SCAN for pagination
    const cursor = options.cursor || '0';
    const result = await this.redis.scan(cursor, 'MATCH', pattern, 'COUNT', limit);
    
    const [nextCursor, keys] = result;
    const isComplete = nextCursor === '0';
    
    return {
      keys: keys.map((name: string) => ({ name })),
      list_complete: isComplete,
      cursor: isComplete ? undefined : nextCursor
    };
  }
}

/**
 * File system storage implementation for development
 * Stores data in JSON files
 */
export class FileSystemOAuthStorage implements OAuthStorage {
  private dataDir: string;
  private fs: any;
  private path: any;

  constructor(dataDir: string = './oauth-data') {
    this.dataDir = dataDir;
    // Dynamically import to avoid issues if fs is not available
    this.fs = require('fs').promises;
    this.path = require('path');
    
    // Ensure data directory exists
    this.ensureDataDir();
  }

  private async ensureDataDir(): Promise<void> {
    try {
      await this.fs.mkdir(this.dataDir, { recursive: true });
    } catch (error) {
      // Ignore if directory already exists
    }
  }

  private getFilePath(key: string): string {
    // Replace invalid filename characters
    const safeName = key.replace(/[/\\:*?"<>|]/g, '_');
    return this.path.join(this.dataDir, `${safeName}.json`);
  }

  async get(key: string): Promise<any> {
    try {
      const filePath = this.getFilePath(key);
      const content = await this.fs.readFile(filePath, 'utf8');
      const data = JSON.parse(content);
      
      // Check expiration
      if (data.expiresAt && Date.now() > data.expiresAt) {
        await this.delete(key);
        return null;
      }
      
      return data.value;
    } catch (error) {
      if ((error as any).code === 'ENOENT') {
        return null;
      }
      throw error;
    }
  }

  async put(key: string, value: any, options?: { expirationTtl?: number }): Promise<void> {
    const data: { value: any; expiresAt?: number } = { value };
    
    if (options?.expirationTtl) {
      data.expiresAt = Date.now() + (options.expirationTtl * 1000);
    }
    
    const filePath = this.getFilePath(key);
    await this.fs.writeFile(filePath, JSON.stringify(data, null, 2));
  }

  async delete(key: string): Promise<void> {
    try {
      const filePath = this.getFilePath(key);
      await this.fs.unlink(filePath);
    } catch (error) {
      if ((error as any).code !== 'ENOENT') {
        throw error;
      }
    }
  }

  async list(options: { prefix: string; limit?: number; cursor?: string }): Promise<{
    keys: Array<{ name: string }>;
    list_complete: boolean;
    cursor?: string;
  }> {
    const files = await this.fs.readdir(this.dataDir);
    const keys = files
      .filter((file: string) => file.endsWith('.json'))
      .map((file: string) => file.replace('.json', '').replace(/_/g, '/'))
      .filter((key: string) => key.startsWith(options.prefix))
      .sort();

    const limit = options.limit || 1000;
    let startIndex = 0;

    if (options.cursor) {
      const cursorIndex = keys.indexOf(options.cursor);
      if (cursorIndex >= 0) {
        startIndex = cursorIndex + 1;
      }
    }

    const resultKeys = keys
      .slice(startIndex, startIndex + limit)
      .map(name => ({ name }));

    const hasMore = startIndex + limit < keys.length;
    const cursor = hasMore ? keys[startIndex + limit - 1] : undefined;

    return {
      keys: resultKeys,
      list_complete: !hasMore,
      cursor
    };
  }
}