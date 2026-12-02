export type HwpCenteredBorderMode = boolean | 'inline' | 'contentRows' | 'initialFormRows' | 'continuation';

export function isHwpInlineBorderMode(mode: unknown): mode is 'inline' | 'contentRows' | 'initialFormRows' {
  return mode === 'inline' || mode === 'contentRows' || mode === 'initialFormRows';
}
