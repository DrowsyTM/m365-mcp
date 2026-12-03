import { TEAMS_HOSTS } from '../constants.js';

/** Exact browser storage origins, in Teams host preference order. */
export const TEAMS_ORIGINS = TEAMS_HOSTS.map(host => `https://${host}`);

/** Parses an HTTPS Teams URL at its default port, without user information. */
export function parseTrustedTeamsUrl(value: string): URL | null {
  let url: URL;
  try {
    url = new URL(value);
  } catch {
    return null;
  }
  return url.protocol === 'https:' && !url.username && !url.password && TEAMS_ORIGINS.includes(url.origin) ? url : null;
}
