import {
  OpenSheetError,
  type Command,
  type CommandEnvelope,
  type Commit,
  type ValidationWarningDetails,
  type Workbook,
} from '@opensheetjs/core';

export type ValidationReviewOptions = {
  signal?: AbortSignal;
  reviewValidationWarning?: (
    details: ValidationWarningDetails,
    signal?: AbortSignal,
  ) => Promise<boolean>;
};

export async function writeWithValidationReview(
  book: Workbook,
  write: () => Promise<unknown>,
  options?: ValidationReviewOptions,
): Promise<void> {
  await runWithValidationReview(book, write, options);
}

export function executeWithValidationReview(
  book: Workbook,
  command: Command | CommandEnvelope,
  options?: ValidationReviewOptions,
) {
  return runWithValidationReview(
    book,
    () => book.execute(command, { signal: options?.signal }),
    options,
  );
}

async function runWithValidationReview<T>(
  book: Workbook,
  write: () => Promise<T>,
  { signal, reviewValidationWarning }: ValidationReviewOptions = {},
): Promise<T | Commit | undefined> {
  let attempt: () => Promise<T | Commit | undefined> = write;
  for (;;) {
    try {
      return await attempt();
    } catch (error) {
      if (
        !reviewValidationWarning ||
        !(error instanceof OpenSheetError) ||
        error.code !== 'VALIDATION_WARNING'
      )
        throw error;
      const details = error.details as ValidationWarningDetails | undefined;
      const approval = details?.approval;
      if (!approval) throw error;
      if (signal?.aborted || !(await reviewValidationWarning(details, signal)) || signal?.aborted)
        throw new OpenSheetError('ABORTED', 'Validation review cancelled');
      // The Worker owns the exact pending command, including the original clipboard payload.
      attempt = () => book.confirmValidationWarning(approval, { signal });
    }
  }
}
