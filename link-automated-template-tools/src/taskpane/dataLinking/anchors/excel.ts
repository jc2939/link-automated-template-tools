/* global Excel */

/** Names the selected range `anchorId` (replacing any existing name). Returns the range address. */
export async function createExcelAnchor(anchorId: string): Promise<string> {
  let address = "";
  await Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load("address");
    const names = context.workbook.names;
    names.load("items/name");
    await context.sync();
    address = range.address;

    names.items.find((item) => item.name === anchorId)?.delete();
    names.add(anchorId, range);
    await context.sync();
  });
  return address;
}
