import { Outlook365AccountConfig } from "./types.js";

function normalize(value: string | undefined): string {
  return (value || "").trim().toLowerCase();
}

function matchesFromAddress(account: Outlook365AccountConfig, fromAddress: string): boolean {
  const configured = account.filters?.fromAddresses;
  if (!configured || configured.length === 0) {
    return true;
  }

  const normalizedFrom = normalize(fromAddress);
  return configured.some((value) => normalize(value) === normalizedFrom);
}

function matchesFromDomain(account: Outlook365AccountConfig, fromAddress: string): boolean {
  const configured = account.filters?.fromDomains;
  if (!configured || configured.length === 0) {
    return true;
  }

  const normalizedFrom = normalize(fromAddress);
  const domain = normalizedFrom.includes("@") ? normalizedFrom.split("@")[1] : "";

  return configured.some((value) => normalize(value) === domain);
}

function matchesSubjectPrefix(account: Outlook365AccountConfig, subject: string): boolean {
  const configured = account.filters?.subjectPrefixes;
  if (!configured || configured.length === 0) {
    return true;
  }

  const normalizedSubject = normalize(subject);
  return configured.some((value) => normalizedSubject.startsWith(normalize(value)));
}

function matchesSubjectIncludes(account: Outlook365AccountConfig, subject: string): boolean {
  const configured = account.filters?.subjectIncludes;
  if (!configured || configured.length === 0) {
    return true;
  }

  const normalizedSubject = normalize(subject);
  return configured.some((value) => normalizedSubject.includes(normalize(value)));
}

function matchesSubjectRegex(account: Outlook365AccountConfig, subject: string): boolean {
  const configured = account.filters?.subjectRegex;
  if (!configured) {
    return true;
  }

  return new RegExp(configured, "i").test(subject);
}

export function evaluateMessageFilters(input: {
  account: Outlook365AccountConfig;
  fromAddress?: string;
  subject?: string;
}): {
  matched: boolean;
  reasons: string[];
} {
  const subject = input.subject || "";
  const fromAddress = input.fromAddress || "";
  const reasons: string[] = [];

  if (!matchesFromAddress(input.account, fromAddress)) {
    reasons.push("fromAddress");
  }

  if (!matchesFromDomain(input.account, fromAddress)) {
    reasons.push("fromDomain");
  }

  if (!matchesSubjectPrefix(input.account, subject)) {
    reasons.push("subjectPrefix");
  }

  if (!matchesSubjectIncludes(input.account, subject)) {
    reasons.push("subjectIncludes");
  }

  if (!matchesSubjectRegex(input.account, subject)) {
    reasons.push("subjectRegex");
  }

  return {
    matched: reasons.length === 0,
    reasons,
  };
}

