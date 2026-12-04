import { z } from 'zod/v4';

// Use the same CSP-safe schema configuration in the page and the Worker.
z.config({ jitless: true });
export * from 'zod/v4';
