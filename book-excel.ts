interface OpenLibraryBook {
    key: string;
    isbn?: string[];
    title?: string;
    author_name?: string[];
}

interface OpenLibrarySearch {
    docs: OpenLibraryBook[];
}

interface OpenLibraryWork {
    description?: string | { value?: string };
}

async function main(workbook: ExcelScript.Workbook) {
    const sheet = workbook.getActiveWorksheet();
    const used = sheet.getUsedRange(true);
    const lastRow = used ? used.getRowIndex() + used.getRowCount() : 0;
    if (lastRow < 2) {
        console.log("Enter ISBNs in column A, starting on row 2.");
        return;
    }

    const rows = sheet.getRangeByIndexes(1, 0, lastRow - 1, 2).getValues();
    const pending = new Map<string, number[]>();
    let unresolved = 0;
    for (let index = 0; index < rows.length; index++) {
        const [rawIsbn, title] = rows[index];
        if (rawIsbn === "" || title !== "") continue;

        const isbn = String(rawIsbn).replace(/[\s-]/g, "").toUpperCase();
        if (!/^(?:\d{9}[\dX]|\d{13})$/.test(isbn)) {
            console.log(`Row ${index + 2}: Enter a 10- or 13-character ISBN.`);
            unresolved++;
            continue;
        }

        const matchingRows = pending.get(isbn) ?? [];
        matchingRows.push(index);
        pending.set(isbn, matchingRows);
    }

    const isbns = Array.from(pending.keys());
    const descriptions = new Map<string, string>();
    let updated = 0;
    let descriptionsUnavailable = false;

    for (let offset = 0; offset < isbns.length; offset += 20) {
        const batch = isbns.slice(offset, offset + 20);
        const query = encodeURIComponent("isbn:(" + batch.join(" OR ") + ")");
        let search: OpenLibrarySearch;
        try {
            const response = await openLibraryRequest(
                "/search.json?q=" + query + "&fields=key,isbn,title,author_name&limit=40"
            );
            search = await response.json();
        } catch (error) {
            console.log(`Search stopped after updating ${updated} row(s). ${String(error)}`);
            return;
        }

        const matches = new Map<string, OpenLibraryBook>();
        for (const book of search.docs) {
            if (!book.title) continue;
            for (const isbn of book.isbn ?? []) {
                if (pending.has(isbn) && !matches.has(isbn)) matches.set(isbn, book);
            }
        }

        for (const isbn of batch) {
            const indexes = pending.get(isbn) ?? [];
            const book = matches.get(isbn);
            if (!book || !book.title) {
                unresolved += indexes.length;
                continue;
            }

            // Open Library may return a bare work ID or a /works/ path.
            const workId = book.key.replace(/^\/works\//, "");
            if (!descriptionsUnavailable && /^OL\d+W$/.test(workId) && !descriptions.has(workId)) {
                try {
                    const response = await openLibraryRequest("/works/" + workId + ".json");
                    const work: OpenLibraryWork = await response.json();
                    const description = typeof work.description === "string"
                        ? work.description
                        : work.description?.value ?? "";
                    descriptions.set(workId, description.slice(0, 500));
                } catch (error) {
                    console.log(`Description lookup failed for ISBN ${isbn}. ${String(error)}`);
                    descriptions.set(workId, "");
                    descriptionsUnavailable = true;
                }
            }

            const values = [book.title, book.author_name?.join(", ") ?? "", descriptions.get(workId) ?? ""];
            const text = values.map(value => /^[=+\-@]/.test(value) ? "'" + value : value);
            for (const index of indexes) {
                const row = index + 2;
                const [currentIsbn, currentTitle] = sheet.getRange(`A${row}:B${row}`).getValues()[0];
                if (currentIsbn !== rows[index][0] || currentTitle !== "") continue;
                sheet.getRange(`B${row}:D${row}`).setValues([text]);
                updated++;
            }
        }
    }

    console.log(`Updated ${updated} row(s). ${unresolved} row(s) had an invalid or unmatched ISBN.`);
}

let nextRequestTime = 0;

async function openLibraryRequest(path: string): Promise<Response> {
    const delay = nextRequestTime - Date.now();
    if (delay > 0) {
        await new Promise<void>(resolve => { setTimeout(() => resolve(), delay); });
    }
    nextRequestTime = Date.now() + 1100;
    const response = await fetch("https://openlibrary.org" + path);
    if (!response.ok) throw new Error(`Open Library returned HTTP ${response.status}.`);
    return response;
}
