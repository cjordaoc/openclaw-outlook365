import { createHash, randomBytes } from "node:crypto";

export function base64UrlEncode(input: Buffer | string): string {
  return Buffer.from(input)
    .toString("base64")
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/g, "");
}

export function createCodeVerifier(): string {
  return base64UrlEncode(randomBytes(48));
}

export function createCodeChallenge(verifier: string): string {
  return base64UrlEncode(createHash("sha256").update(verifier).digest());
}

export function createOpaqueId(bytes = 24): string {
  return base64UrlEncode(randomBytes(bytes));
}

export function nowEpochMs(): number {
  return Date.now();
}

export function toJson<T>(value: T): string {
  return JSON.stringify(value);
}

export function parseJson<T>(value: string): T {
  return JSON.parse(value) as T;
}

