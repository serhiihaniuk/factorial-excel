export const ORIENTATION = { ROW: 'ROW', COLUMN: 'COLUMN' } as const;
export type Orientation = (typeof ORIENTATION)[keyof typeof ORIENTATION];

export function isOrientation(value: unknown): value is Orientation {
  return value === ORIENTATION.ROW || value === ORIENTATION.COLUMN;
}
