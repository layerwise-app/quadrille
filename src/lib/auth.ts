import { env } from 'cloudflare:workers';
import { betterAuth } from 'better-auth';
import { APIError } from 'better-auth/api';
import { drizzleAdapter } from 'better-auth/adapters/drizzle';
import { admin } from 'better-auth/plugins';
import { emailOTP } from 'better-auth/plugins/email-otp';
import { tanstackStartCookies } from 'better-auth/tanstack-start';
import { db } from '~/db';
import * as schema from '~/db/schema';
import { sendAuthEmail } from '~/lib/auth-email';
import { verifyImportedPassword } from '~/lib/imported-password';
import { config } from '~/quadrille.config';
import { Refusal } from '~/server/context';
import { leaveEverything } from '~/server/workspaces';

export const auth = betterAuth({
  baseURL: env.BETTER_AUTH_URL || undefined,
  secret: env.BETTER_AUTH_SECRET || undefined,
  advanced: {
    defaultCookieAttributes: {
      sameSite: 'none',
      secure: true,
      partitioned: true
    }
  },
  database: drizzleAdapter(db, { provider: 'sqlite', schema }),
  user: {
    deleteUser: {
      enabled: true,
      // Workspaces only this person uses go too, with all their files.
      beforeDelete: async ({ id }) => {
        try {
          await leaveEverything(
            {
              db,
              storage: env.STORAGE,
              email: env.EMAIL,
              now: Date.now,
              origin: ''
            },
            id
          );
        } catch (error) {
          if (error instanceof Refusal)
            throw new APIError('BAD_REQUEST', { message: error.message });
          throw error;
        }
      }
    }
  },
  emailAndPassword: {
    enabled: config.features.accounts,
    minPasswordLength: 8,
    password: { verify: verifyImportedPassword }
  },
  plugins: [
    emailOTP({
      otpLength: 6,
      expiresIn: 300,
      allowedAttempts: 3,
      sendVerificationOnSignUp: true,
      // Accounts are made on the sign-up page, with a name and a password.
      disableSignUp: true,
      async sendVerificationOTP({ email, otp, type }) {
        await sendAuthEmail({
          email,
          otp,
          type: type === 'change-email' ? 'email-verification' : type
        });
      }
    }),
    admin(),
    // Must be the last plugin so it can attach Set-Cookie to responses.
    tanstackStartCookies()
  ]
});
