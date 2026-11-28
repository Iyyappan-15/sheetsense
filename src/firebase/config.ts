/**
 * src/firebase/config.ts
 *
 * Firebase app initialisation with App Check and safe config validation.
 * App Check has been auto-enforced for Firebase AI Logic since Nov 2 2026.
 *
 * Local development: set VITE_FIREBASE_APPCHECK_DEBUG_TOKEN in .env.local
 * Production: set VITE_FIREBASE_RECAPTCHA_SITE_KEY (reCAPTCHA Enterprise Key ID) in .env.local / hosting env
 *
 * NEVER log or commit API keys or debug tokens.
 */

import { initializeApp } from "firebase/app";
import type { FirebaseApp } from "firebase/app";
import { initializeAppCheck, ReCaptchaEnterpriseProvider } from "firebase/app-check";
import type { AppCheck } from "firebase/app-check";
import { getAI, GoogleAIBackend } from "firebase/ai";
import type { AI } from "firebase/ai";

const firebaseConfig = {
  apiKey: import.meta.env.VITE_FIREBASE_API_KEY,
  authDomain: import.meta.env.VITE_FIREBASE_AUTH_DOMAIN,
  projectId: import.meta.env.VITE_FIREBASE_PROJECT_ID,
  storageBucket: import.meta.env.VITE_FIREBASE_STORAGE_BUCKET,
  messagingSenderId: import.meta.env.VITE_FIREBASE_MESSAGING_SENDER_ID,
  appId: import.meta.env.VITE_FIREBASE_APP_ID,
};

const PLACEHOLDER_PATTERNS = [
  "your-api-key-here",
  "your-project.firebaseapp.com",
  "your-project-id",
  "your-project.firebasestorage.app",
  "your-sender-id",
  "your-app-id",
  "your-debug-token-here",
  "your-registered-debug-token-here",
  "your-recaptcha-v3-site-key",
  "your-enterprise-site-key",
];

function isMissingOrPlaceholder(value: string | undefined): boolean {
  if (!value || value.trim() === "") return true;
  return PLACEHOLDER_PATTERNS.some((p) => value.includes(p));
}

export interface ConfigValidationReport {
  isValidForCloud: boolean;
  missingOrPlaceholderKeys: string[];
  hasAppCheckDebugToken: boolean;
  hasRecaptchaSiteKey: boolean;
}

/**
 * Validates Firebase env vars without exposing any credential values.
 */
export function validateFirebaseConfig(): ConfigValidationReport {
  const missingOrPlaceholderKeys: string[] = [];

  if (isMissingOrPlaceholder(firebaseConfig.apiKey)) {
    missingOrPlaceholderKeys.push("VITE_FIREBASE_API_KEY");
  }
  if (isMissingOrPlaceholder(firebaseConfig.authDomain)) {
    missingOrPlaceholderKeys.push("VITE_FIREBASE_AUTH_DOMAIN");
  }
  if (isMissingOrPlaceholder(firebaseConfig.projectId)) {
    missingOrPlaceholderKeys.push("VITE_FIREBASE_PROJECT_ID");
  }
  if (isMissingOrPlaceholder(firebaseConfig.storageBucket)) {
    missingOrPlaceholderKeys.push("VITE_FIREBASE_STORAGE_BUCKET");
  }
  if (isMissingOrPlaceholder(firebaseConfig.messagingSenderId)) {
    missingOrPlaceholderKeys.push("VITE_FIREBASE_MESSAGING_SENDER_ID");
  }
  if (isMissingOrPlaceholder(firebaseConfig.appId)) {
    missingOrPlaceholderKeys.push("VITE_FIREBASE_APP_ID");
  }

  const debugToken = import.meta.env.DEV
    ? import.meta.env.VITE_FIREBASE_APPCHECK_DEBUG_TOKEN
    : undefined;
  const siteKey = import.meta.env.VITE_FIREBASE_RECAPTCHA_SITE_KEY;

  return {
    isValidForCloud: missingOrPlaceholderKeys.length === 0,
    missingOrPlaceholderKeys,
    hasAppCheckDebugToken: !isMissingOrPlaceholder(debugToken),
    hasRecaptchaSiteKey: !isMissingOrPlaceholder(siteKey),
  };
}

let app: FirebaseApp;
let appCheck: AppCheck | undefined;
let ai: AI;

function initFirebase(): { app: FirebaseApp; appCheck: AppCheck | undefined; ai: AI } {
  if (app) return { app, appCheck, ai };

  app = initializeApp(firebaseConfig);

  // --- App Check initialisation (runs exactly once, before Firebase AI Logic) ---
  //
  // Two supported configurations:
  //
  // 1. Dev localhost (debug mode):
  //    - Set self.FIREBASE_APPCHECK_DEBUG_TOKEN before initializeAppCheck.
  //    - ReCaptchaEnterpriseProvider still requires a real Enterprise Key ID.
  //    - App Check exchanges the debug token instead of calling reCAPTCHA.
  //    - Debug token must be registered under Firebase Console → App Check → Manage debug tokens.
  //    - Do not add localhost to the Enterprise key's production domain list.
  //
  // 2. Production:
  //    - VITE_FIREBASE_RECAPTCHA_SITE_KEY must be set to the real Enterprise Key ID.
  //    - No debug token is included in production builds.
  //
  // If neither a real Enterprise Key ID nor a debug token is configured,
  // App Check is NOT initialised and an error is thrown.

  const debugToken = import.meta.env.DEV
    ? import.meta.env.VITE_FIREBASE_APPCHECK_DEBUG_TOKEN
    : undefined;
  const siteKey = import.meta.env.VITE_FIREBASE_RECAPTCHA_SITE_KEY;

  const hasDebugToken = import.meta.env.DEV && !isMissingOrPlaceholder(debugToken);
  const hasRealSiteKey = !isMissingOrPlaceholder(siteKey);

  if (!hasRealSiteKey && !hasDebugToken) {
    throw new Error(
      "App Check cannot be initialised: VITE_FIREBASE_RECAPTCHA_SITE_KEY is missing or placeholder, " +
      "and no debug token is configured for localhost. " +
      "Set VITE_FIREBASE_RECAPTCHA_SITE_KEY to your reCAPTCHA Enterprise Key ID in .env.local, " +
      "or set VITE_FIREBASE_APPCHECK_DEBUG_TOKEN to your registered debug token for local development. " +
      "Do not use the legacy reCAPTCHA v3 test key (6LeIxAcT…)."
    );
  }

  // Inject debug token BEFORE initializeAppCheck (required by Firebase, DEV only).
  // If a registered token is in .env.local, use it; otherwise set to `true` in DEV
  // so Firebase prints a new debug token UUID in Chrome DevTools Console to register.
  // Never print or expose the token value in logs, and never enable in production.
  if (import.meta.env.DEV) {
    // @ts-expect-error — global required by Firebase App Check debug provider
    self.FIREBASE_APPCHECK_DEBUG_TOKEN = hasDebugToken ? debugToken : true;
  }

  // ReCaptchaEnterpriseProvider requires a real Enterprise Key ID even in debug mode.
  // If the site key is missing in dev, we still need one for the provider constructor.
  // We do NOT fall back to a legacy v3 test key — that is incompatible with Enterprise.
  if (!hasRealSiteKey) {
    throw new Error(
      "VITE_FIREBASE_RECAPTCHA_SITE_KEY is required for ReCaptchaEnterpriseProvider. " +
      "Set it to your reCAPTCHA Enterprise Key ID from Firebase Console → App Check → SheetSense Web → Edit configuration. " +
      "In debug mode, App Check will use the debug token instead of calling reCAPTCHA, " +
      "but the Enterprise Key ID must still be provided to the provider constructor."
    );
  }

  appCheck = initializeAppCheck(app, {
    provider: new ReCaptchaEnterpriseProvider(siteKey!),
    isTokenAutoRefreshEnabled: true,
  });

  ai = getAI(app, { backend: new GoogleAIBackend() });

  return { app, appCheck, ai };
}

export { initFirebase };
export type { AI };
