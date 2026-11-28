# Look up ISBNs in Excel with Open Library

This Office Script fills in book metadata from the public Open Library API. It requires no API key or sign-in to Open Library. [Open Library Search API](https://openlibrary.org/dev/docs/api/search)

1. **Create a blank workbook.** Open Microsoft 365 Excel and select **Blank workbook**.

2. **Add the headings.** Enter **ISBN** in **A1**, **Title** in **B1**, **Authors** in **C1**, and **Description** in **D1**.

3. **Format column A as text.** Select the **A** column heading. On the **Home** tab, open **Number Format** and select **Text**. This preserves leading zeros when you paste ISBNs.

4. **Paste the ISBNs.** Copy all 100 lines from [sampleISBNdatalist.txt](sampleISBNdatalist.txt) and paste them into **A2**. The list fills **A2:A101**. Leave **B2:D101** blank.

5. **Add the Office Script.** Copy [book-excel.ts](book-excel.ts). In Excel, go to **Automate → New Script → Create in Code Editor**, replace the starter code, and save the script as **Open Book Search** in your OneDrive. Run it directly in Excel. External API calls are unavailable through Power Automate or from scripts stored on SharePoint. [Microsoft’s external call requirements](https://learn.microsoft.com/en-us/office/dev/scripts/develop/external-calls)

6. **Run the lookup.** Select the worksheet with the ISBNs and click **Run** in the script pane. The script searches Open Library in batches and spaces its requests out, so the full sample can take a couple of minutes. [Open Library API limits](https://openlibrary.org/developers/api)

7. **Check the results.** The script fills columns **B–D** for matched ISBNs. Authors and descriptions can be blank, and descriptions are limited to 500 characters. The **Output** pane reports updates and invalid or unmatched rows, or explains why the search stopped early. If a description request fails, the script continues filling titles and authors but stops requesting descriptions for that run.

Rerun the script to retry rows with blank titles. To retry a missing description on a row that already has a title, clear that title first. The script will refresh all three output cells if it finds the book.
