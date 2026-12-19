import type { Selection } from '@opensheetjs/core';
import type { ValidationReviewOptions } from './validation-review.js';
export type GridTarget =
  | { kind: 'cell'; row: number; column: number }
  | { kind: 'row' | 'column'; index: number };

export type GridOptions = {
  readOnly?: boolean;
  initialZoom?: number;
  onContextMenu?: (target: GridTarget, point: { x: number; y: number }) => void;
  preserveContextFocus?: () => boolean;
  onSelection?: (selection: Selection) => void;
  onError?: (error: unknown) => void;
  onDraft?: (dirty: boolean) => void;
  onStatus?: (message: string) => void;
  reviewValidationWarning?: ValidationReviewOptions['reviewValidationWarning'];
  onKeyboardReference?: () => boolean;
  referencePicker?: {
    begin(): boolean;
    update(selection: Selection): void;
    end(): void;
  };
};
