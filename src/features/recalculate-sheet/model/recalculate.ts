/* global Excel */

/**
 * Triggers a full recalculation of the workbook.
 * Must use Full (not Recalculate) because the function signature (N)
 * doesn't change — Excel won't see dirty inputs otherwise.
 */
export async function recalculateWorkbook(): Promise<void> {
  try {
    await Excel.run(async (context) => {
      context.workbook.application.calculate(Excel.CalculationType.full);
      await context.sync();
    });
  } catch (err) {
    console.warn('Workbook recalculation failed:', err);
  }
}
