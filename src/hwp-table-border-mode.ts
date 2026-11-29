export type HwpCenteredBorderMode = boolean | 'inline' | 'contentRows' | 'continuation';

export function isHwpInlineBorderMode(mode: unknown): mode is 'inline' | 'contentRows' {
  return mode === 'inline' || mode === 'contentRows';
}
