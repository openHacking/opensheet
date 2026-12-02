import { OpenSheetError, type ValidationWarningDetails, type Workbook } from '@opensheetjs/core';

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
  { signal, reviewValidationWarning }: ValidationReviewOptions = {},
): Promise<void> {
  let attempt = write;
  for (;;) {
    try {
      await attempt();
      return;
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
