interface BookDetails {
  title?: string;
  authors?: string[];
  description?: string;
}

interface BooksResponse {
  items?: { volumeInfo?: BookDetails }[];
}

async function main(workbook: ExcelScript.Workbook, apiKey: string = "") {
  const sheet = workbook.getActiveWorksheet();
  const used = sheet.getUsedRange(true);
  const lastRow = used ? used.getRowIndex() + used.getRowCount() : 0;
  if (lastRow < 2) {
    console.log("Enter ISBNs in column A, starting on row 2.");
    return;
  }

  const rows = sheet.getRangeByIndexes(1, 0, lastRow - 1, 2).getValues();
  let updated = 0;
  let unresolved = 0;

  for (let index = 0; index < rows.length; index++) {
    const [rawIsbn, title] = rows[index];
    if (rawIsbn === "" || title !== "") continue;

    const row = index + 2;
    const isbn = String(rawIsbn).replace(/[\s-]/g, "").toUpperCase();
    if (!/^(?:\d{9}[\dX]|\d{13})$/.test(isbn)) {
      console.log(`Row ${row}: Enter a 10- or 13-character ISBN. Format column A as Text before pasting ISBNs with leading zeros.`);
      unresolved++;
      continue;
    }

    let book: BookDetails | undefined;
    try {
      book = await findBook("isbn:" + isbn, apiKey);
      if (!book) book = await findBook(isbn, apiKey);
    } catch (error) {
      console.log(`Row ${row}: ${error instanceof Error ? error.message : "Lookup failed."}`);
    }

    if (!book) {
      unresolved++;
      continue;
    }

    // Recheck the inputs in case someone edited or moved the row during the lookup.
    const [currentIsbn, currentTitle] = sheet.getRange(`A${row}:B${row}`).getValues()[0];
    if (currentIsbn !== rawIsbn || currentTitle !== "") continue;

    const output = [
      book.title || "Unknown Title",
      book.authors?.join(", ") || "Unknown Author",
      book.description?.slice(0, 500) || "No description."
    ];
    // Keep any leading formula characters from the API as literal text.
    sheet.getRange(`B${row}:D${row}`).setValues([
      output.map(value => /^[=+\-@]/.test(value) ? "'" + value : value)
    ]);
    updated++;
  }

  console.log(`Updated ${updated} row(s). ${unresolved} ISBN(s) could not be filled.`);
}

async function findBook(query: string, apiKey: string): Promise<BookDetails | undefined> {
  const key = apiKey.trim();
  const url = "https://www.googleapis.com/books/v1/volumes?q=" + encodeURIComponent(query)
    + (key ? "&key=" + encodeURIComponent(key) : "");
  let response: Response;
  try {
    response = await fetch(url);
  } catch {
    throw new Error("Could not connect to Google Books.");
  }
  if (!response.ok) {
    throw new Error(`Google Books returned HTTP ${response.status}.`);
  }
  const result: BooksResponse = await response.json();
  return result.items?.[0]?.volumeInfo;
}
