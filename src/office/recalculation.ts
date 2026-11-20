/**
 * Recalculates every formula in all open workbooks. It has to be a *full* calculation: a regular
 * one (F9) only re-evaluates dirty cells and skips non-volatile custom functions like FACTORIALROW.
 */
export async function recalculateWorkbook(): Promise<void> {
  await Excel.run(async (context) => {
    context.workbook.application.calculate(Excel.CalculationType.full);
    await context.sync();
  });
}
