import type { SignInFailure } from 'ooxml-core/teams';
import { type TeamsI18n } from '../i18n/translator.js';
/** The message for a failed attempt. It never says whether the id or the password was wrong. */
export declare function signInErrorText(reason: SignInFailure, retryAfterSec?: number, i18n?: TeamsI18n): string;
