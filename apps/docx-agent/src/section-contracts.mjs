import { z } from 'zod';

const heading = z.string().trim().min(1);
const selector = { heading, level: z.int().min(1).max(9).optional() };
export const deleteArgs = z.strictObject(selector);
export const splitArgs = z.strictObject({
  ...selector, part: z.enum(['section', 'remainder']).default('section'),
  start: z.int().nonnegative().optional().describe('Restart page numbering in the first exported section.'),
});
export const copyArgs = z.strictObject({
  ...selector, source: z.strictObject({ data: z.string().min(1), sha256: z.string().regex(/^[a-f0-9]{64}$/) }),
  target: z.strictObject({ kind: z.literal('block'), nodeType: z.enum(['heading', 'paragraph', 'table']), nodeId: heading }),
  placement: z.enum(['before', 'after']).optional(),
});
