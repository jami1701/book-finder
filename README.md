# Set up Open Book Search in a blank Excel workbook

1. **Create a blank workbook.** Open Microsoft 365 Excel and select **Blank workbook**.

2. **Add the column headings in row 1.** Click cell **A1** and paste this tab-separated line. Excel will place each heading in its own cell, from **A1** to **D1**.

   ```text
   ISBN	Title	Authors	Description
   ```

3. **Format column A as text.** Click the **A** column heading. On the **Home** tab, open the **Number Format** dropdown and select **Text**. This preserves leading zeros in ISBNs.

4. **Paste the ISBNs.** Copy your list of ISBNs, click cell **A2**, and paste. With one ISBN per line, a list of 75 fills **A2:A76**. For sample data, copy **A2:A76** from the **ISBN Test** worksheet in [isbn-test-75.xlsx](isbn-test-75.xlsx). Leave columns **B–D** blank below the headings so the script can fill them.

5. **Add the Office Script.** Open [open-book-search.ts](open-book-search.ts) in a text editor and copy the entire file. In Excel, go to **Automate → New Script → Create in Code Editor**. Replace all the sample code with the copied script, name it **Open Book Search**, and save it.

6. **Run the lookup.** Keep the worksheet with your ISBNs selected and click **Run** in the script pane. No API key is needed.

7. **Check the results.** Titles appear in **B**, authors in **C**, and descriptions in **D** when available. The **Output** pane reports how many rows were updated. If you run the script again, it skips rows that already have a title.

