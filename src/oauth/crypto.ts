/**
 * Cryptographic utilities for OAuth provider
 * Adapted from Cloudflare's implementation but using Node.js crypto
 */

import { createHash, createHmac, randomBytes } from 'crypto';
import { webcrypto } from 'crypto';

// Use Node.js webcrypto for compatibility with browser crypto APIs
const crypto = webcrypto as any;

export const DEFAULT_ACCESS_TOKEN_TTL = 60 * 60; // 1 hour
export const TOKEN_LENGTH = 32;

/**
 * Generate a random string of specified length
 */
export function generateRandomString(length: number): string {
  const characters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
  let result = '';
  const values = randomBytes(length);
  
  for (let i = 0; i < length; i++) {
    result += characters.charAt(values[i] % characters.length);
  }
  
  return result;
}

/**
 * Hash a secret using SHA-256
 */
export async function hashSecret(secret: string): Promise<string> {
  return generateTokenId(secret);
}

/**
 * Generate a token ID by hashing the token
 */
export async function generateTokenId(token: string): Promise<string> {
  const encoder = new TextEncoder();
  const data = encoder.encode(token);
  const hashBuffer = await crypto.subtle.digest('SHA-256', data);
  const hashArray = Array.from(new Uint8Array(hashBuffer));
  const hashHex = hashArray.map(b => b.toString(16).padStart(2, '0')).join('');
  return hashHex;
}

/**
 * Base64 URL encode a string
 */
export function base64UrlEncode(str: string): string {
  return Buffer.from(str, 'binary').toString('base64')
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=/g, '');
}

/**
 * Convert ArrayBuffer to base64
 */
export function arrayBufferToBase64(buffer: ArrayBuffer): string {
  return Buffer.from(buffer).toString('base64');
}

/**
 * Convert base64 to ArrayBuffer
 */
export function base64ToArrayBuffer(base64: string): ArrayBuffer {
  return Buffer.from(base64, 'base64').buffer;
}

/**
 * Encrypt data with a new AES-GCM key
 */
export async function encryptProps(data: any): Promise<{ encryptedData: string; key: CryptoKey }> {
  const key = await crypto.subtle.generateKey(
    {
      name: 'AES-GCM',
      length: 256
    },
    true, // extractable
    ['encrypt', 'decrypt']
  );

  const iv = crypto.getRandomValues(new Uint8Array(12));
  const jsonData = JSON.stringify(data);
  const encoder = new TextEncoder();
  const encodedData = encoder.encode(jsonData);

  const encryptedBuffer = await crypto.subtle.encrypt(
    {
      name: 'AES-GCM',
      iv
    },
    key,
    encodedData
  );

  // Prepend IV to encrypted data
  const combinedBuffer = new Uint8Array(12 + encryptedBuffer.byteLength);
  combinedBuffer.set(iv, 0);
  combinedBuffer.set(new Uint8Array(encryptedBuffer), 12);

  return {
    encryptedData: arrayBufferToBase64(combinedBuffer.buffer),
    key
  };
}

/**
 * Decrypt data with the provided key
 */
export async function decryptProps(key: CryptoKey, encryptedData: string): Promise<any> {
  const combinedBuffer = base64ToArrayBuffer(encryptedData);
  const combinedArray = new Uint8Array(combinedBuffer);
  
  // Extract IV and encrypted data
  const iv = combinedArray.slice(0, 12);
  const encryptedBuffer = combinedArray.slice(12).buffer;

  const decryptedBuffer = await crypto.subtle.decrypt(
    {
      name: 'AES-GCM',
      iv
    },
    key,
    encryptedBuffer
  );

  const decoder = new TextDecoder();
  const jsonData = decoder.decode(decryptedBuffer);
  return JSON.parse(jsonData);
}

// Static HMAC key for token wrapping (in production, this should be configurable)
const WRAPPING_KEY_HMAC_KEY = new Uint8Array([
  34, 126, 38, 134, 141, 241, 225, 109, 128, 112, 234, 23, 151, 91, 71, 166,
  130, 24, 250, 135, 40, 174, 222, 133, 181, 29, 74, 217, 150, 202, 202, 67
]);

/**
 * Derive a wrapping key from a token string
 */
async function deriveKeyFromToken(tokenStr: string): Promise<CryptoKey> {
  const encoder = new TextEncoder();
  
  const hmacKey = await crypto.subtle.importKey(
    'raw',
    WRAPPING_KEY_HMAC_KEY,
    { name: 'HMAC', hash: 'SHA-256' },
    false,
    ['sign']
  );

  const hmacResult = await crypto.subtle.sign('HMAC', hmacKey, encoder.encode(tokenStr));

  return await crypto.subtle.importKey(
    'raw',
    hmacResult,
    { name: 'AES-KW' },
    false, // not extractable
    ['wrapKey', 'unwrapKey']
  );
}

/**
 * Wrap a key with a token-derived key
 */
export async function wrapKeyWithToken(tokenStr: string, keyToWrap: CryptoKey): Promise<string> {
  const wrappingKey = await deriveKeyFromToken(tokenStr);
  const wrappedKeyBuffer = await crypto.subtle.wrapKey('raw', keyToWrap, wrappingKey, { name: 'AES-KW' });
  return arrayBufferToBase64(wrappedKeyBuffer);
}

/**
 * Unwrap a key with a token-derived key
 */
export async function unwrapKeyWithToken(tokenStr: string, wrappedKeyBase64: string): Promise<CryptoKey> {
  const wrappingKey = await deriveKeyFromToken(tokenStr);
  const wrappedKeyBuffer = base64ToArrayBuffer(wrappedKeyBase64);

  return await crypto.subtle.unwrapKey(
    'raw',
    wrappedKeyBuffer,
    wrappingKey,
    { name: 'AES-KW' },
    { name: 'AES-GCM' },
    true, // extractable
    ['encrypt', 'decrypt']
  );
}