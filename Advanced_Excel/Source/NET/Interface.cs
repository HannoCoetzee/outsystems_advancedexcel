using System;
using System.Collections;
using System.Data;
using OutSystems.HubEdition.RuntimePlatform;

namespace OutSystems.NssAdvanced_Excel {

	public interface IssAdvanced_Excel {

		/// <summary>
		/// Opens an .xlsx from a local path, an http(s) URL or Binary_Data. FileName is used when both are given. Throws for a file over 100 MB, a damaged file, an old .xls file (only .xlsx is supported), or a missing or wrong Password.
		/// </summary>
		/// <param name="ssFileName">Local path or http(s) URL of the .xlsx file; empty uses Binary_Data. URLs on local or private networks and files on network shares are not allowed.</param>
		/// <param name="ssBinary_Data">Content of the .xlsx file. Only used when FileName is empty; pass NullBinary() when opening by FileName.</param>
		/// <param name="ssPassword">Password of an encrypted workbook, such as one from Workbook_SaveWithPassword. Leave empty for a normal file.</param>
		/// <param name="ssWorkbook">The opened workbook. Release it with Workbook_Close when done.</param>
		void MssWorkbook_Open(string ssFileName, byte[] ssBinary_Data, string ssPassword, out object ssWorkbook);

		/// <summary>
		/// Returns a worksheet found by 1-based WorksheetIndex or by WorksheetName. When WorksheetIndex is above 0 it is used and the name is ignored. Throws when both are empty.
		/// </summary>
		/// <param name="ssWorkbook">The workbook that holds the worksheet.</param>
		/// <param name="ssWorksheetIndex">1-based position of the worksheet. 0 finds it by WorksheetName instead.</param>
		/// <param name="ssWorksheetName">Name of the worksheet. Only used when WorksheetIndex is 0.</param>
		/// <param name="ssWorksheet">The worksheet found.</param>
		void MssWorksheet_Select(object ssWorkbook, int ssWorksheetIndex, string ssWorksheetName, out object ssWorksheet);

		/// <summary>
		/// Creates a new workbook in memory. Without SheetNames it has NumberOfSheets sheets (at least one), named from FirstSheetName; with SheetNames it has exactly those sheets, in Index order. Throws for a sheet name Excel doesn&apos;t allow.
		/// </summary>
		/// <param name="ssNumberOfSheets">Number of sheets when SheetNames is empty; 0 or 1 creates one. The extra sheets are numbered after the first: with Sheet1 they are Sheet2, Sheet3 and so on.</param>
		/// <param name="ssFirstSheetName">Name of the first sheet; empty means Sheet1. At most 31 characters, without : \ / ? * [ ], and not starting or ending with an apostrophe. Ignored when SheetNames is filled.</param>
		/// <param name="ssSheetNames">Sheets to create, each with a Name and an Index, added in ascending Index order. When filled, FirstSheetName and NumberOfSheets are ignored.</param>
		/// <param name="ssWorkbook">The new workbook. Release it with Workbook_Close when done.</param>
		void MssWorkbook_Create(int ssNumberOfSheets, string ssFirstSheetName, RLNewSheetRecordList ssSheetNames, out object ssWorkbook);

		/// <summary>
		/// Returns the workbook as .xlsx binary data. The workbook stays open, and worksheets taken from it earlier can still be used.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to save.</param>
		/// <param name="ssBinaryData">The .xlsx file content, not encrypted.</param>
		void MssWorkbook_GetBinaryData(object ssWorkbook, out byte[] ssBinaryData);

		/// <summary>
		/// Renames a worksheet and updates everything that refers to it: formulas, names, validation, conditional formatting, charts, sparklines, pivot table sources and links inside the workbook. Sheet names inside text, as in INDIRECT, are not changed. Throws, and keeps the old name, if the new one is longer than 31 characters, contains : \ / ? * [ ], or starts or ends with an apostrophe.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to rename.</param>
		/// <param name="ssName">The new name: at most 31 characters, without : \ / ? * [ ], and not starting or ending with an apostrophe.</param>
		void MssWorksheet_Rename(object ssWorksheet, string ssName);

		/// <summary>
		/// Releases the workbook and the memory it uses. Does nothing when Workbook is empty. Don&apos;t use the workbook or its worksheets afterwards.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to close. An empty value is ignored.</param>
		void MssWorkbook_Close(object ssWorkbook);

		/// <summary>
		/// Hides or shows one column. A column shown again keeps its width, or gets the default width if its width was 0. The values in a hidden column are kept.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssColumn">1-based column number (A = 1).</param>
		/// <param name="ssHidden">True hides the column, False shows it.</param>
		void MssColumn_Hide_Show(object ssWorksheet, int ssColumn, bool ssHidden);

		/// <summary>
		/// Returns the value of one cell, given by CellName or by CellRow and CellColumn (CellName wins when both are set), as text. An empty cell gives an empty text. Throws for an invalid address or a cell outside the sheet.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read from.</param>
		/// <param name="ssCellName">Cell address such as A4, or Sheet1!A4 when Sheet1 is this worksheet. When set, CellRow and CellColumn are ignored.</param>
		/// <param name="ssCellRow">1-based row number, from 1 to 1048576. Used with CellColumn when CellName is empty.</param>
		/// <param name="ssCellColumn">1-based column number, from 1 to 16384 (A = 1). Used with CellRow when CellName is empty.</param>
		/// <param name="ssCellValue">The cell value as text. Empty when the cell is empty.</param>
		/// <param name="ssReadText">True returns the cell as Excel shows it, with its number format (TRUE or FALSE for a boolean). False returns the stored value, with a full stop as decimal separator on any server.</param>
		void MssCell_Read(object ssWorksheet, string ssCellName, int ssCellRow, int ssCellColumn, out string ssCellValue, bool ssReadText);

		/// <summary>
		/// Applies the protection settings in ProtectionOptions to the worksheet and sets its password when one is given. The sheet is protected only when ProtectionOptions.IsProtected is True; a password alone does not protect it. A sheet that is already protected stays protected, with the new settings. IsProtected False removes the protection and the sheet password.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to protect or unprotect.</param>
		/// <param name="ssPassword">Password for the worksheet. When empty or blank, ProtectionOptions.Password is used; when both are empty the password is not changed. Ignored when IsProtected is False.</param>
		/// <param name="ssProtectionOptions">Whether the sheet is protected and what users may still do on it. When IsProtected is True, every Allow flag is written as given, so False turns off a flag that was on.</param>
		void MssWorksheet_Protect(object ssWorksheet, string ssPassword, RCProtectionRecord ssProtectionOptions);

		/// <summary>
		/// Writes one value to a cell, given by CellName or by CellRow and CellColumn (these win when both are set), converted by CellType. Replaces any formula in the cell. Applies CellFormat unless PreserveFormat is True. If CellValue cannot be converted to CellType, the action fails and the cell, including its formula and format, is left unchanged.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssCellName">Cell address such as A4. Used when CellRow and CellColumn are not both set.</param>
		/// <param name="ssCellRow">1-based row number, from 1 to 1048576. Used with CellColumn instead of CellName; 0 means not set.</param>
		/// <param name="ssCellColumn">1-based column number, from 1 to 16384 (A = 1). Used with CellRow instead of CellName; 0 means not set.</param>
		/// <param name="ssCellValue">The value to write, as text; CellType says how it is converted. For a formula, a leading = is removed.</param>
		/// <param name="ssCellType">text, integer, decimal, boolean, datetime or formula, in any case. Numbers and dates are read in invariant format (1.5, 2024-01-31). text also formats the cell as text. Empty or any other value writes the text as it is.</param>
		/// <param name="ssPreserveFormat">True writes only the value and keeps the cell&apos;s formatting; CellFormat is ignored. False applies CellFormat.</param>
		/// <param name="ssCellFormat">Formatting applied when PreserveFormat is False. Empty font, colour, fill and number format leave those unchanged, but flags such as Bold and Locked are always set from it.</param>
		void MssCell_Write(object ssWorksheet, string ssCellName, int ssCellRow, int ssCellColumn, string ssCellValue, string ssCellType, bool ssPreserveFormat, RCCellFormatRecord ssCellFormat);

		/// <summary>
		/// Writes a record list from RowStart and ColumnStart: one row per record, one column per attribute, with the attribute names as a first row when ExportHeaders is True. Replaces formulas and applies CellFormat. An empty list writes nothing.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssRowStart">1-based row of the first cell written. With ExportHeaders True this row holds the headers.</param>
		/// <param name="ssColumnStart">1-based column of the first cell written (A = 1).</param>
		/// <param name="ssDataSet">A list of a record or structure; anything else throws. Dates become Excel dates, and dates on or before 1901-01-01 (such as NullDate()) are left empty.</param>
		/// <param name="ssCellFormat">Formatting applied to the written cells. Empty font, colour, fill and number format leave those unchanged, but flags such as Bold and Locked are always set from it.</param>
		/// <param name="ssExportHeaders">True writes the attribute names as a first row. False writes the data only.</param>
		void MssCell_WriteRange(object ssWorksheet, int ssRowStart, int ssColumnStart, object ssDataSet, RCCellFormatRecord ssCellFormat, bool ssExportHeaders);

		/// <summary>
		/// Returns the name of a worksheet, as shown on its tab.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet whose name is read.</param>
		/// <param name="ssWorksheetName">The name of the worksheet.</param>
		void MssWorksheet_GetName(object ssWorksheet, out string ssWorksheetName);

		/// <summary>
		/// Returns the properties of every worksheet, in order: 1-based index, name, used range and tab colour. For document properties such as Title and Author, use Excel_GetProperties.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to read.</param>
		/// <param name="ssProperties">A list with one record per worksheet, the same as Worksheet_GetProperties returns. An empty sheet has an empty Dimension.</param>
		void MssWorkbook_GetProperties(object ssWorkbook, out RCWorkbookRecord ssProperties);

		/// <summary>
		/// Returns a worksheet&apos;s 1-based position, name, used range and tab colour. An empty sheet gives a used range of 0 rows and columns with empty addresses.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to describe.</param>
		/// <param name="ssProperties">The sheet&apos;s Index (1-based), Name, Dimension (its used range) and TabColor (A, R, G, B). A sheet without a tab colour has A = 0.</param>
		void MssWorksheet_GetProperties(object ssWorksheet, out RCWorksheetRecord ssProperties);

		/// <summary>
		/// Adds a worksheet to the workbook: an empty one when Worksheet is empty, or a copy of Worksheet, which can come from another workbook. When IndexWhereToAdd is above 0 the new sheet is moved there.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to add the worksheet to.</param>
		/// <param name="ssWorksheetName">Name of the new sheet: at most 31 characters, without : \ / ? * [ ]. When empty, an empty sheet is named Sheet1 and a copy is named Copy_ followed by the source sheet&apos;s name.</param>
		/// <param name="ssWorksheet">The worksheet to copy. Leave it empty to add an empty sheet.</param>
		/// <param name="ssIndexWhereToAdd">1-based position for the new sheet. 0 or less, or a value past the last position, leaves it at the end.</param>
		void MssWorkBook_AddSheet(object ssWorkbook, string ssWorksheetName, object ssWorksheet, int ssIndexWhereToAdd);

		/// <summary>
		/// Deletes a worksheet, found by its 1-based IndexToDelete or by NameToDelete. When IndexToDelete is above 0 it is used and the name is ignored. Throws if both are empty, the worksheet does not exist, or deleting it would leave the workbook with no visible worksheet.
		/// </summary>
		/// <param name="ssWorkbook">The workbook that holds the worksheet.</param>
		/// <param name="ssIndexToDelete">1-based position of the worksheet. 0 deletes by NameToDelete instead. A negative number, or one above the number of worksheets, throws.</param>
		/// <param name="ssNameToDelete">Name of the worksheet to delete. Only used when IndexToDelete is 0.</param>
		void MssWorksheet_Delete(object ssWorkbook, int ssIndexToDelete, string ssNameToDelete);

		/// <summary>
		/// Adds a chart at the 1-based RowPos and ColPos, Width by Height pixels, with one series per record of DataSeries_List. Throws for an unknown or unsupported ChartType, or a chart that would end beyond the sheet.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet that receives the chart.</param>
		/// <param name="ssChartType">Chart type name, case-sensitive, such as ColumnClustered, BarClustered, Line, Pie, Doughnut or XYScatter. Column3D, the Stock types and unknown names throw.</param>
		/// <param name="ssChartName">Name of the chart in the worksheet.</param>
		/// <param name="ssDataSeries_List">One record per series: ValueRange (the values), LabelRange (the labels) and Name (the series title), with 1-based rows and columns.</param>
		/// <param name="ssHeight">Height of the chart in pixels, 1 or more.</param>
		/// <param name="ssWidth">Width of the chart in pixels, 1 or more.</param>
		/// <param name="ssRowPos">1-based row of the chart&apos;s top-left corner.</param>
		/// <param name="ssColPos">1-based column of the chart&apos;s top-left corner (A = 1).</param>
		void MssChart_Create(object ssWorksheet, string ssChartType, string ssChartName, RLDataSeriesRecordList ssDataSeries_List, int ssHeight, int ssWidth, int ssRowPos, int ssColPos);

		/// <summary>
		/// Inserts NrRows empty rows at InsertAt and moves the rows from InsertAt down. Formulas that refer to the moved cells are updated. Can copy the style of another row to the new rows.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssInsertAt">1-based row number of the first new row. The row there and all rows below move down.</param>
		/// <param name="ssNrRows">Number of rows to insert.</param>
		/// <param name="ssCopyStyleFromRow">1-based row whose style is copied to the new rows. 0 copies no style.</param>
		void MssRow_Insert(object ssWorksheet, int ssInsertAt, int ssNrRows, int ssCopyStyleFromRow);

		/// <summary>
		/// Moves a worksheet from one 1-based position to another. A NewIndex at or past the last position moves it to the end. Throws if either index is below 1 or CurrentIndex does not exist.
		/// </summary>
		/// <param name="ssWorkbook">The workbook that holds the worksheet.</param>
		/// <param name="ssCurrentIndex">1-based position of the sheet to move. Throws if it is below 1 or above the number of sheets.</param>
		/// <param name="ssNewIndex">1-based position the sheet moves to. Must be 1 or more; a value at or above the number of sheets puts it last.</param>
		void MssWorkbook_ChangeSheetIndex(object ssWorkbook, int ssCurrentIndex, int ssNewIndex);

		/// <summary>
		/// Applies CellFormat to the cells of Range, the same way as Cell_FormatRange: empty fields leave the cells unchanged, while True/False flags such as Bold are always written.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to format.</param>
		/// <param name="ssCellFormat">Formatting to apply. Empty colours, font name and number format, a zero font size and a negative alignment are skipped. An invalid colour gives white; an invalid alignment or border style throws.</param>
		/// <param name="ssRange">Cells to format, from StartRow, StartCol to EndRow, EndCol, all 1-based (1, 1 is A1).</param>
		void MssCellFormat_ApplyToRange(object ssWorksheet, RCCellFormatRecord ssCellFormat, RCRangeRecord ssRange);

		/// <summary>
		/// Returns every cell whose value equals ValueToFind, compared as the text Cell_Read gives with ReadText False, case-sensitive. Throws if ValueToFind is empty.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to search.</param>
		/// <param name="ssValueToFind">The value to match exactly. Numbers are compared with a full stop as decimal separator.</param>
		/// <param name="ssListOfCells">One record per matching cell, with only StartRow and StartCol (1-based) set. Empty when nothing matches.</param>
		void MssCells_FindByValue(object ssWorksheet, string ssValueToFind, out RLRangeRecordList ssListOfCells);

		/// <summary>
		/// Searches Range for Value and returns the position of the first matching cell, compared as the text Cell_Read gives with ReadText False, case-sensitive. When nothing matches, Found is False and the positions are 0.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to search.</param>
		/// <param name="ssRange">The range to search, such as A1:D20.</param>
		/// <param name="ssValue">The value to find. Numbers are compared with a full stop as decimal separator.</param>
		/// <param name="ssParameter1">Not used.</param>
		/// <param name="ssFound">True when a matching cell was found.</param>
		/// <param name="ssRowIndex">1-based row of the first matching cell, or 0 when nothing was found.</param>
		/// <param name="ssColumnIndex">1-based column of the first matching cell, or 0 when nothing was found.</param>
		void MssContainInRange(object ssWorksheet, string ssRange, string ssValue, string ssParameter1, out bool ssFound, out int ssRowIndex, out int ssColumnIndex);

		/// <summary>
		/// Calculates the formulas on every worksheet of the workbook, so their results can be read.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to calculate.</param>
		void MssWorkbook_Calculate(object ssWorkbook);

		/// <summary>
		/// Recalculates the formulas on the worksheet. Use Workbook_Calculate to recalculate every worksheet.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to calculate.</param>
		void MssWorksheet_Calculate(object ssWorksheet);

		/// <summary>
		/// Hides or shows one row. The values in a hidden row are kept.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssRowIndex">1-based row number.</param>
		/// <param name="ssHidden">True hides the row, False shows it.</param>
		void MssRow_Hide_Show(object ssWorksheet, int ssRowIndex, bool ssHidden);

		/// <summary>
		/// Sets whether a worksheet is visible, hidden or very hidden. Throws if Hidden is not 0, 1 or 2, or if hiding the sheet would leave the workbook with no visible worksheet.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssHidden">0 = visible, 1 = hidden (the user can show it again in Excel), 2 = very hidden (it can&apos;t be shown from Excel). Any other value throws.</param>
		void MssWorksheet_Hide_Show(object ssWorksheet, int ssHidden);

		/// <summary>
		/// Adds a conditional formatting rule to the worksheet, keeping the existing ones. It applies to Address.Address, or to the cell at Address.Row and Address.Column when that is empty. RuleType NotContains is not supported (use NotContainsText); an unknown RuleType throws. A rule style with a BackgroundColor and no PatternType shows as a solid fill.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssConditionalFormatRecord">The rule. RuleType picks the kind; Formula holds the value or text, and Formula2 the upper bound for Between and NotBetween. Colour scale, icon set and data bar fields apply only to those rule types.</param>
		void MssConditionalFormatting_AddRule(object ssWorksheet, RCConditionalFormatItemRecord ssConditionalFormatRecord);

		/// <summary>
		/// Returns the worksheet&apos;s conditional formatting rules, in the order the sheet holds them; empty when there are none. A rule&apos;s 1-based position in the list is the index ConditionalFormatting_DeleteRule takes.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read.</param>
		/// <param name="ssListOfRule">The rules found. Style is filled only for rules that have one (not colour scales, icon sets or data bars). Colour scale colours that are not RGB are empty.</param>
		void MssConditionalFormatting_GetAllRules(object ssWorksheet, out RLConditionalFormatItemRecordList ssListOfRule);

		/// <summary>
		/// Merges the cells of RangeToMerge into one. Throws, and changes nothing, when the range overlaps cells that are already merged.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssRangeToMerge">Cells to merge, from StartRow, StartCol to EndRow, EndCol, all 1-based (1, 1 is A1).</param>
		void MssCell_Merge(object ssWorksheet, RCRangeRecord ssRangeToMerge);

		/// <summary>
		/// Unmerges the cells of RangeToUnmerge. A range that isn&apos;t merged is left as it is, without an error.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssRangeToUnmerge">Cells to unmerge, from StartRow, StartCol to EndRow, EndCol, all 1-based (1, 1 is A1).</param>
		void MssCell_UnMerge(object ssWorksheet, RCRangeRecord ssRangeToUnmerge);

		/// <summary>
		/// Deletes NumberOfRows rows from StartRowNumber and moves the rows below up. Comments in the deleted rows are deleted too.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssStartRowNumber">1-based number of the first row to delete.</param>
		/// <param name="ssNumberOfRows">Number of rows to delete.</param>
		void MssRow_Delete(object ssWorksheet, int ssStartRowNumber, int ssNumberOfRows);

		/// <summary>
		/// Deletes NumberOfColumns columns from StartColumnNumber and moves the columns to the right of them left. Comments in the deleted columns are deleted too.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssStartColumnNumber">1-based number of the first column to delete (A = 1).</param>
		/// <param name="ssNumberOfColumns">Number of columns to delete.</param>
		void MssColumn_Delete(object ssWorksheet, int ssStartColumnNumber, int ssNumberOfColumns);

		/// <summary>
		/// Deletes the comments of the cells inside Range. A Range left at all zeros deletes nothing.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssRange">The cells, from StartRow, StartCol to EndRow, EndCol, all 1-based and included. All zeros, or a start after the end, deletes nothing.</param>
		void MssComment_Delete(object ssWorksheet, RCRangeRecord ssRange);

		/// <summary>
		/// Adds a comment (note) with Text and Author to the cell at a 1-based RowNumber and ColumnNumber. If the cell already has a comment, the new comment replaces it.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet that holds the cell.</param>
		/// <param name="ssRowNumber">1-based row of the cell.</param>
		/// <param name="ssColumnNumber">1-based column of the cell (A = 1).</param>
		/// <param name="ssText">The text of the comment.</param>
		/// <param name="ssAuthor">The author shown with the comment.</param>
		/// <param name="ssAutofit">True sizes the comment box to its text. False keeps the default size.</param>
		void MssComment_Add(object ssWorksheet, int ssRowNumber, int ssColumnNumber, string ssText, string ssAuthor, bool ssAutofit);

		/// <summary>
		/// Inserts NumberOfColumns empty columns at InsertAt and moves the columns from InsertAt to the right. Formulas that refer to the moved cells are updated. Can copy the style of another column to the new columns.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssInsertAt">1-based column number of the first new column (A = 1). The column there and all columns to its right move right.</param>
		/// <param name="ssNumberOfColumns">Number of columns to insert.</param>
		/// <param name="ssCopyStylesFrom">1-based column whose style is copied to the new columns. 0 copies no style.</param>
		void MssColumn_Insert(object ssWorksheet, int ssInsertAt, int ssNumberOfColumns, int ssCopyStylesFrom);

		/// <summary>
		/// Deletes one conditional formatting rule, by its 1-based position in the list ConditionalFormatting_GetAllRules returns. An index below 1 or past the last rule throws and deletes nothing.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssRuleToDeleteIndex">1-based position of the rule in ConditionalFormatting_GetAllRules. The rules after it move up by one.</param>
		void MssConditionalFormatting_DeleteRule(object ssWorksheet, int ssRuleToDeleteIndex);

		/// <summary>
		/// Deletes every conditional formatting rule on the worksheet.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		void MssConditionalFormatting_DeleteAllRules(object ssWorksheet);

		/// <summary>
		/// Inserts an image at a cell, given by CellName or by RowNumber and ColumnNumber, stretched to ImageWidth by ImageHeight pixels. The format is detected from the content (PNG, JPEG, GIF or BMP, up to 40 megapixels). Throws if the image would end beyond the sheet.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet that receives the image.</param>
		/// <param name="ssImageFile">The image: PNG, JPEG, GIF or BMP, up to 40 megapixels. Empty or other content throws.</param>
		/// <param name="ssImageType">Not used: the format is detected from ImageFile.</param>
		/// <param name="ssImageName">Name of the picture in the worksheet.</param>
		/// <param name="ssRowNumber">1-based row of the cell for the image&apos;s top-left corner. Used with ColumnNumber when CellName is empty.</param>
		/// <param name="ssColumnNumber">1-based column of the cell for the image&apos;s top-left corner. Used with RowNumber when CellName is empty.</param>
		/// <param name="ssCellName">Cell for the image&apos;s top-left corner, such as B3. When set, RowNumber and ColumnNumber are ignored.</param>
		/// <param name="ssImageWidth">Width of the image in pixels, 1 or more. The image is stretched to it.</param>
		/// <param name="ssImageHeight">Height of the image in pixels, 1 or more. The image is stretched to it.</param>
		/// <param name="ssMarginTop">Distance in pixels from the top of the cell to the image, 0 or more.</param>
		/// <param name="ssMarginLeft">Distance in pixels from the left of the cell to the image, 0 or more.</param>
		void MssImage_Insert(object ssWorksheet, byte[] ssImageFile, string ssImageType, string ssImageName, int ssRowNumber, int ssColumnNumber, string ssCellName, int ssImageWidth, int ssImageHeight, int ssMarginTop, int ssMarginLeft);

		/// <summary>
		/// Resizes every column of the worksheet to fit its contents. An empty worksheet is left as it is.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		void MssWorksheet_AutofitColumns(object ssWorksheet);

		/// <summary>
		/// Turns on Excel&apos;s filter drop-downs for RangeToFilter, or for the used range when all its fields are 0. With all fields 0 on an empty worksheet, nothing is done.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssRangeToFilter">The range to filter, with 1-based start and end rows and columns, its first row holding the headers. All four 0 uses the used range.</param>
		void MssWorksheet_AddAutoFilter(object ssWorksheet, RCRangeRecord ssRangeToFilter);

		/// <summary>
		/// Sets the workbook&apos;s protection to exactly the locks given, replacing earlier ones. With all three locks False the protection is removed, password included. It does not encrypt the file.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to protect.</param>
		/// <param name="ssPassword">Password needed to remove the protection in Excel. Empty keeps the password already set, if any. To encrypt the file, use Workbook_SaveWithPassword.</param>
		/// <param name="ssLockStructure">True stops users adding, deleting or unhiding worksheets.</param>
		/// <param name="ssLockWindows">True locks the size and position of the workbook window.</param>
		/// <param name="ssLockRevision">True turns on the revision lock.</param>
		void MssWorkbook_Protect(object ssWorkbook, string ssPassword, bool ssLockStructure, bool ssLockWindows, bool ssLockRevision);

		/// <summary>
		/// Calculates the formula of the cell at a 1-based Row and Column and stores the result, so Cell_ReadByIndex returns it and it is saved with the workbook.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet that holds the formula.</param>
		/// <param name="ssRow">1-based row number of the formula cell.</param>
		/// <param name="ssColumn">1-based column number of the formula cell (A = 1).</param>
		void MssCell_CalculateByIndex(object ssWorksheet, int ssRow, int ssColumn);

		/// <summary>
		/// Calculates the formula of the cell with the given address, such as A4, and stores the result, so Cell_ReadByName returns it and it is saved with the workbook.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet that holds the formula.</param>
		/// <param name="ssCellName">Address of one cell, such as A4.</param>
		void MssCell_CalculateByName(object ssWorksheet, string ssCellName);

		/// <summary>
		/// Applies CellFormat to every cell from RowStart, ColumnStart to RowEnd, ColumnEnd. Empty text fields, a zero font size and negative alignments leave the cells unchanged; True/False flags such as Bold are always written, so False removes bold.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to format.</param>
		/// <param name="ssRowStart">1-based first row of the range.</param>
		/// <param name="ssColumnStart">1-based first column of the range (A = 1).</param>
		/// <param name="ssRowEnd">1-based last row of the range.</param>
		/// <param name="ssColumnEnd">1-based last column of the range.</param>
		/// <param name="ssCellFormat">Formatting to apply. Empty colours, font name and number format, a zero font size and a negative alignment are skipped. An invalid colour gives white; an invalid alignment or border style throws.</param>
		void MssCell_FormatRange(object ssWorksheet, int ssRowStart, int ssColumnStart, int ssRowEnd, int ssColumnEnd, RCCellFormatRecord ssCellFormat);

		/// <summary>
		/// Returns the value of the cell at a 1-based Row and Column as text; an empty cell gives an empty text. Throws if Row or Column is outside the sheet.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read from.</param>
		/// <param name="ssRow">1-based row number, from 1 to 1048576.</param>
		/// <param name="ssColumn">1-based column number, from 1 to 16384 (A = 1).</param>
		/// <param name="ssReadText">True returns the cell as Excel shows it, with its number format (TRUE or FALSE for a boolean). False returns the stored value, with a full stop as decimal separator on any server.</param>
		/// <param name="ssCellValue">The cell value as text. Empty when the cell is empty.</param>
		void MssCell_ReadByIndex(object ssWorksheet, int ssRow, int ssColumn, bool ssReadText, out string ssCellValue);

		/// <summary>
		/// Returns the value of one cell, such as A4, as text; an empty cell gives an empty text. Throws for an invalid address, a range, a cell outside the sheet, or a sheet prefix that names another worksheet.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read from.</param>
		/// <param name="ssCellName">Address of one cell, such as A4. A prefix like Sheet1!A4 is accepted only when it names this worksheet.</param>
		/// <param name="ssReadText">True returns the cell as Excel shows it, with its number format (TRUE or FALSE for a boolean). False returns the stored value, with a full stop as decimal separator on any server.</param>
		/// <param name="ssCellValue">The cell value as text. Empty when the cell is empty.</param>
		void MssCell_ReadByName(object ssWorksheet, string ssCellName, bool ssReadText, out string ssCellValue);

		/// <summary>
		/// Sets the formula of the cell at a 1-based Row and Column; a leading = is optional. The result isn&apos;t calculated here: use Cell_CalculateByIndex to read it, or Excel calculates it when the file is opened.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssRow">1-based row number.</param>
		/// <param name="ssColumn">1-based column number (A = 1).</param>
		/// <param name="ssFormula">Formula in Excel&apos;s English syntax, such as SUM(A1:A2). A leading = is removed.</param>
		void MssCell_SetFormulaByIndex(object ssWorksheet, int ssRow, int ssColumn, string ssFormula);

		/// <summary>
		/// Sets the formula of the cell with the given address, such as A4; a leading = is optional. The result isn&apos;t calculated here: use Cell_CalculateByName to read it, or Excel calculates it when the file is opened.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssCellName">Address of one cell, such as A4.</param>
		/// <param name="ssFormula">Formula in Excel&apos;s English syntax, such as SUM(A1:A2). A leading = is removed.</param>
		void MssCell_SetFormulaByName(object ssWorksheet, string ssCellName, string ssFormula);

		/// <summary>
		/// Adds a copy of WorksheetToCopy, which can come from another workbook, after the last sheet and returns it. Conditional formatting and hyperlinks are copied too. Throws for an invalid WorksheetName.
		/// </summary>
		/// <param name="ssWorkbook">The workbook that receives the copy.</param>
		/// <param name="ssWorksheetName">Name of the copy: at most 31 characters, without : \ / ? * [ ], and not starting or ending with an apostrophe.</param>
		/// <param name="ssWorksheetToCopy">The worksheet to copy. It is not changed and can come from this workbook or another one.</param>
		/// <param name="ssWorksheet">The new worksheet.</param>
		void MssWorkbook_AddCopyWorksheet(object ssWorkbook, string ssWorksheetName, object ssWorksheetToCopy, out object ssWorksheet);

		/// <summary>
		/// Returns the pictures in the worksheet (not charts or shapes), each with its name, content and the cell of its top-left corner. Unlike the rest of the extension, Row and Column here count from 0.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read.</param>
		/// <param name="ssImageList">One record per picture: Name, Content, and the Row and Column of its top-left corner, counted from 0 (A1 is 0, 0). Empty when there are none.</param>
		void MssWorksheet_GetImages(object ssWorksheet, out RLImageRecordList ssImageList);

		/// <summary>
		/// Returns the worksheet at the given 1-based position.
		/// </summary>
		/// <param name="ssWorkbook">The workbook that holds the worksheet.</param>
		/// <param name="ssWorksheetNumber">1-based position of the worksheet; 1 is the first sheet.</param>
		/// <param name="ssWorksheet">The worksheet at that position.</param>
		void MssWorksheet_SelectByIndex(object ssWorkbook, int ssWorksheetNumber, out object ssWorksheet);

		/// <summary>
		/// Returns the worksheet with the given name.
		/// </summary>
		/// <param name="ssWorkbook">The workbook that holds the worksheet.</param>
		/// <param name="ssWorksheetName">Name of the worksheet, as shown on its tab.</param>
		/// <param name="ssWorksheet">The worksheet with that name.</param>
		void MssWorksheet_SelectByName(object ssWorkbook, string ssWorksheetName, out object ssWorksheet);

		/// <summary>
		/// Deletes the worksheet with the given name. Use Worksheet_DeleteByIndex to delete by position. Throws if no worksheet has that name, or if deleting it would leave the workbook with no visible worksheet.
		/// </summary>
		/// <param name="ssWorkbook">The workbook that holds the worksheet.</param>
		/// <param name="ssNameToDelete">Name of the worksheet to delete.</param>
		void MssWorksheet_DeleteByName(object ssWorkbook, string ssNameToDelete);

		/// <summary>
		/// Deletes the worksheet at the given 1-based position. Throws if IndexToDelete is below 1 or above the number of worksheets, or if deleting the sheet would leave the workbook with no visible worksheet.
		/// </summary>
		/// <param name="ssWorkbook">The workbook that holds the worksheet.</param>
		/// <param name="ssIndexToDelete">1-based position of the worksheet to delete. 0, a negative number or a number above the number of worksheets throws.</param>
		void MssWorksheet_DeleteByIndex(object ssWorkbook, int ssIndexToDelete);

		/// <summary>
		/// Adds a chart. The same as Chart_Create.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet that receives the chart.</param>
		/// <param name="ssChartType">Chart type name, case-sensitive, such as ColumnClustered, BarClustered, Line, Pie, Doughnut or XYScatter. Column3D, the Stock types and unknown names throw.</param>
		/// <param name="ssChartName">Name of the chart in the worksheet.</param>
		/// <param name="ssDataSeries_List">One record per series: ValueRange (the values), LabelRange (the labels) and Name (the series title), with 1-based rows and columns.</param>
		/// <param name="ssHeight">Height of the chart in pixels, 1 or more.</param>
		/// <param name="ssWidth">Width of the chart in pixels, 1 or more.</param>
		/// <param name="ssRowPos">1-based row of the chart&apos;s top-left corner.</param>
		/// <param name="ssColPos">1-based column of the chart&apos;s top-left corner (A = 1).</param>
		void MssWorksheet_Chart_Create(object ssWorksheet, string ssChartType, string ssChartName, RLDataSeriesRecordList ssDataSeries_List, int ssHeight, int ssWidth, int ssRowPos, int ssColPos);

		/// <summary>
		/// Writes DataSet from RowStart and ColumnStart, without headers and keeping the cells&apos; formatting, and defines a workbook name for the first column of the written rows. Does nothing if the name already exists.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssName">The name to define, for example for a drop-down list. If it already exists, nothing is written or defined.</param>
		/// <param name="ssDataSet">A list of a record or structure; anything else throws. Each record becomes one row.</param>
		/// <param name="ssRowStart">1-based row of the first cell written, where the name starts.</param>
		/// <param name="ssColumnStart">1-based column of the first cell written (A = 1); the name covers this column.</param>
		void MssWorksheet_AddName(object ssWorksheet, string ssName, object ssDataSet, int ssRowStart, int ssColumnStart);

		/// <summary>
		/// Opens an .xlsx from binary data, with the same checks and limits as Workbook_Open. Throws for empty or damaged data, an old .xls file (only .xlsx is supported), or a missing or wrong Password.
		/// </summary>
		/// <param name="ssBinaryData">Content of the .xlsx file. Empty data throws.</param>
		/// <param name="ssPassword">Password of an encrypted workbook, such as one from Workbook_SaveWithPassword. Leave empty for a normal file.</param>
		/// <param name="ssWorkbook">The opened workbook. Release it with Workbook_Close when done.</param>
		void MssWorkbook_Open_BinaryData(byte[] ssBinaryData, string ssPassword, out object ssWorkbook);

		/// <summary>
		/// Sets the width of one column, in Excel character widths.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssColumnNumber">1-based column number, from 1 to 16384 (A = 1).</param>
		/// <param name="ssDesiredWidth">The width in Excel character widths, as in Excel&apos;s Column Width (the default width is about 9.14). Not pixels.</param>
		void MssColumn_SetWidth(object ssWorksheet, int ssColumnNumber, decimal ssDesiredWidth);

		/// <summary>
		/// Sets the height of one row, in points.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssRowNumber">1-based row number.</param>
		/// <param name="ssDesiredHeight">The height in points, as in Excel&apos;s Row Height (the default height is 15). Not pixels.</param>
		void MssRow_SetHeight(object ssWorksheet, int ssRowNumber, decimal ssDesiredHeight);

		/// <summary>
		/// Writes one value to the cell at a 1-based Row and Column, converted by CellType. Replaces any formula and keeps the cell&apos;s formatting, except that CellType text formats the cell as text. If CellValue cannot be converted to CellType, the action fails and the cell is left unchanged.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssRow">1-based row number, from 1 to 1048576.</param>
		/// <param name="ssColumn">1-based column number, from 1 to 16384 (A = 1).</param>
		/// <param name="ssCellValue">The value to write, as text; CellType says how it is converted. For a formula, a leading = is removed.</param>
		/// <param name="ssCellType">text, integer, decimal, boolean, datetime or formula, in any case. Numbers and dates are read in invariant format (1.5, 2024-01-31). text also formats the cell as text. Empty or any other value writes the text as it is.</param>
		void MssCell_WriteByIndex(object ssWorksheet, int ssRow, int ssColumn, string ssCellValue, string ssCellType);

		/// <summary>
		/// Writes one value to the cell at a 1-based Row and Column, converted by CellType, and applies CellFormat. Replaces any formula. An invalid alignment or border style in CellFormat throws before anything changes. If CellValue cannot be converted to CellType, the action fails and the cell, including its formula and format, is left unchanged.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssRow">1-based row number, from 1 to 1048576.</param>
		/// <param name="ssColumn">1-based column number, from 1 to 16384 (A = 1).</param>
		/// <param name="ssCellValue">The value to write, as text; CellType says how it is converted. For a formula, a leading = is removed.</param>
		/// <param name="ssCellType">text, integer, decimal, boolean, datetime or formula, in any case. Numbers and dates are read in invariant format (1.5, 2024-01-31). text also formats the cell as text. Empty or any other value writes the text as it is.</param>
		/// <param name="ssCellFormat">Formatting applied to the cell. Empty font, colour, fill and number format leave those unchanged, but flags such as Bold and Locked are always set from it.</param>
		void MssCell_WriteByIndexWithFormat(object ssWorksheet, int ssRow, int ssColumn, string ssCellValue, string ssCellType, RCCellFormatRecord ssCellFormat);

		/// <summary>
		/// Writes one value to the cell with the given address, such as A4, converted by CellType. Replaces any formula and keeps the cell&apos;s formatting, except that CellType text formats the cell as text. If CellValue cannot be converted to CellType, the action fails and the cell is left unchanged.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssCellName">Cell address such as A4. An address beyond XFD1048576 throws.</param>
		/// <param name="ssCellValue">The value to write, as text; CellType says how it is converted. For a formula, a leading = is removed.</param>
		/// <param name="ssCellType">text, integer, decimal, boolean, datetime or formula, in any case. Numbers and dates are read in invariant format (1.5, 2024-01-31). text also formats the cell as text. Empty or any other value writes the text as it is.</param>
		void MssCell_WriteByName(object ssWorksheet, string ssCellName, string ssCellValue, string ssCellType);

		/// <summary>
		/// Writes one value to the cell with the given address, such as A4, converted by CellType, and applies CellFormat. Replaces any formula. An invalid alignment or border style in CellFormat throws before anything changes. If CellValue cannot be converted to CellType, the action fails and the cell, including its formula and format, is left unchanged.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssCellName">Cell address such as A4. An address beyond XFD1048576 throws.</param>
		/// <param name="ssCellValue">The value to write, as text; CellType says how it is converted. For a formula, a leading = is removed.</param>
		/// <param name="ssCellType">text, integer, decimal, boolean, datetime or formula, in any case. Numbers and dates are read in invariant format (1.5, 2024-01-31). text also formats the cell as text. Empty or any other value writes the text as it is.</param>
		/// <param name="ssCellFormat">Formatting applied to the cell. Empty font, colour, fill and number format leave those unchanged, but flags such as Bold and Locked are always set from it.</param>
		void MssCell_WriteByNameWithFormat(object ssWorksheet, string ssCellName, string ssCellValue, string ssCellType, RCCellFormatRecord ssCellFormat);

		/// <summary>
		/// Writes a list of values across one row, from Row and ColumnStart to the right, one cell per item, converted by CellType. Replaces formulas and keeps the cells&apos; formatting. An empty list writes nothing.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssRow">1-based row that receives the values.</param>
		/// <param name="ssColumnStart">1-based column of the first value; the others go to its right.</param>
		/// <param name="ssValueList">The values to write, one cell per item.</param>
		/// <param name="ssCellType">integer, decimal, boolean or datetime converts every value, read in invariant format; text that doesn&apos;t convert throws. Anything else, including text and formula, writes the text as it is.</param>
		void MssCell_WriteColumnRange(object ssWorksheet, int ssRow, int ssColumnStart, RLValueRecordList ssValueList, string ssCellType);

		/// <summary>
		/// Writes a list of values across one row, from Row and ColumnStart to the right, one cell per item, converted by CellType. Replaces formulas and applies CellFormat. An empty list writes nothing.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssRow">1-based row that receives the values.</param>
		/// <param name="ssColumnStart">1-based column of the first value; the others go to its right.</param>
		/// <param name="ssValueList">The values to write, one cell per item.</param>
		/// <param name="ssCellType">integer, decimal, boolean or datetime converts every value, read in invariant format; text that doesn&apos;t convert throws. Anything else, including text and formula, writes the text as it is.</param>
		/// <param name="ssCellFormat">Formatting applied to the written cells. Empty font, colour, fill and number format leave those unchanged, but flags such as Bold and Locked are always set from it.</param>
		void MssCell_WriteColumnRangeWithFormat(object ssWorksheet, int ssRow, int ssColumnStart, RLValueRecordList ssValueList, string ssCellType, RCCellFormatRecord ssCellFormat);

		/// <summary>
		/// Places an image with its top-left corner at the cell at a 1-based Row and Column, at the image&apos;s own size. Throws for an empty or invalid image, or one that would end beyond the sheet.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet that receives the image.</param>
		/// <param name="ssRow">1-based row of the cell for the image&apos;s top-left corner.</param>
		/// <param name="ssColumn">1-based column of the cell for the image&apos;s top-left corner (A = 1).</param>
		/// <param name="ssImageName">Name of the picture in the worksheet.</param>
		/// <param name="ssImage">The image: PNG, JPEG, GIF or BMP, up to 40 megapixels. Empty or other content throws.</param>
		void MssCell_WriteImageByIndex(object ssWorksheet, int ssRow, int ssColumn, string ssImageName, byte[] ssImage);

		/// <summary>
		/// Places an image with its top-left corner at the cell with the given address, such as A4, at the image&apos;s own size. Throws for an empty or invalid image, or one that would end beyond the sheet.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet that receives the image.</param>
		/// <param name="ssCellName">Cell for the image&apos;s top-left corner, such as A4.</param>
		/// <param name="ssImageName">Name of the picture in the worksheet.</param>
		/// <param name="ssImage">The image: PNG, JPEG, GIF or BMP, up to 40 megapixels. Empty or other content throws.</param>
		void MssCell_WriteImageByName(object ssWorksheet, string ssCellName, string ssImageName, byte[] ssImage);

		/// <summary>
		/// Writes a record list from RowStart and ColumnStart, without headers: one row per record, one column per attribute. Replaces formulas and applies CellFormat. An empty list writes nothing.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssRowStart">1-based row of the first cell written.</param>
		/// <param name="ssColumnStart">1-based column of the first cell written (A = 1).</param>
		/// <param name="ssDataSet">A list of a record or structure; anything else throws. Dates become Excel dates, and dates on or before 1901-01-01 (such as NullDate()) are left empty.</param>
		/// <param name="ssCellFormat">Formatting applied to the written cells. Empty font, colour, fill and number format leave those unchanged, but flags such as Bold and Locked are always set from it.</param>
		void MssCell_WriteRangeWithFormat(object ssWorksheet, int ssRowStart, int ssColumnStart, object ssDataSet, RCCellFormatRecord ssCellFormat);

		/// <summary>
		/// Adds an empty worksheet with the given name after the last sheet and returns it. Throws if the name is longer than 31 characters, contains : \ / ? * [ ], or starts or ends with an apostrophe.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to add the worksheet to.</param>
		/// <param name="ssWorksheetName">Name of the new worksheet: at most 31 characters, without : \ / ? * [ ], and not starting or ending with an apostrophe.</param>
		/// <param name="ssWorksheet">The new worksheet.</param>
		void MssWorkbook_AddName(object ssWorkbook, string ssWorksheetName, out object ssWorksheet);

		/// <summary>
		/// Makes a worksheet the active, selected tab when the file is opened. WorksheetIndex above 0 is used before WorksheetName; when both are empty nothing changes. Throws for an index or name that does not exist.
		/// </summary>
		/// <param name="ssWorkbook">The workbook that holds the worksheet.</param>
		/// <param name="ssWorksheetName">Name of the worksheet to activate. Ignored when WorksheetIndex is above 0.</param>
		/// <param name="ssWorksheetIndex">1-based position of the worksheet to activate. 0 uses WorksheetName instead.</param>
		void MssWorksheet_SetActive(object ssWorkbook, string ssWorksheetName, int ssWorksheetIndex);

		/// <summary>
		/// Adds a drop-down list to CellRange, with the items of ItemsList or, when ItemsAddress is set, the values in those cells. Throws when there are no items, or the ItemsList items joined with commas are over 253 characters.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssItemsList">The items to offer, from each record&apos;s ItemText; at most 253 characters in total when joined with commas. Ignored when ItemsAddress is set.</param>
		/// <param name="ssItemsAddress">Cells that hold the items, such as =B10:B20 or =Sheet2!$C$1:$C$1000. When set, ItemsList is ignored. The address is not checked.</param>
		/// <param name="ssCellRange">Cells that get the drop-down, such as B2:B100 or B:B. An empty or invalid address throws.</param>
		/// <param name="ssTitleMessage">Title of the message shown when one of the cells is selected.</param>
		/// <param name="ssPromptMessage">Text of the message shown when one of the cells is selected.</param>
		/// <param name="ssShowError">True shows the error message when a value not in the list is entered. False accepts any value.</param>
		/// <param name="ssCustomErrorMessage">Text of the error message. Used only when ShowError is True.</param>
		/// <param name="ssCustomErrorTitle">Title of the error message. Used only when ShowError is True.</param>
		void MssWorksheet_AddDropdown(object ssWorksheet, RLItemsRecordList ssItemsList, string ssItemsAddress, string ssCellRange, string ssTitleMessage, string ssPromptMessage, bool ssShowError, string ssCustomErrorMessage, string ssCustomErrorTitle);

		/// <summary>
		/// Sets the left, centre and right sections of the page footer, on odd and even pages. All three are replaced, images included. Codes: &amp;F file name, &amp;A sheet name, &amp;D date, &amp;T time, &amp;P page number, &amp;N page count, &amp;KFF0000 colour.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to set up for printing.</param>
		/// <param name="ssLeftSection">Text of the left section, with codes such as &amp;P. Empty leaves the section blank.</param>
		/// <param name="ssCenterSection">Text of the centre section, with codes such as &amp;P. Empty leaves the section blank.</param>
		/// <param name="ssRightSection">Text of the right section, with codes such as &amp;P. Empty leaves the section blank.</param>
		void MssWorksheet_SetFooter(object ssWorksheet, string ssLeftSection, string ssCenterSection, string ssRightSection);

		/// <summary>
		/// Sets the left, centre and right sections of the page header, on odd and even pages. All three are replaced, images included. Codes: &amp;F file name, &amp;A sheet name, &amp;D date, &amp;T time, &amp;P page number, &amp;N page count, &amp;KFF0000 colour.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to set up for printing.</param>
		/// <param name="ssLeftSection">Text of the left section, with codes such as &amp;P. Empty leaves the section blank.</param>
		/// <param name="ssCenterSection">Text of the centre section, with codes such as &amp;P. Empty leaves the section blank.</param>
		/// <param name="ssRightSection">Text of the right section, with codes such as &amp;P. Empty leaves the section blank.</param>
		void MssWorksheet_SetHeader(object ssWorksheet, string ssLeftSection, string ssCenterSection, string ssRightSection);

		/// <summary>
		/// Returns the left, centre and right sections of the odd-page or even-page header as stored, with codes such as &amp;P left as text. A section that isn&apos;t set is empty.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read.</param>
		/// <param name="ssIsEven">True reads the even-page header, False the odd-page header.</param>
		/// <param name="ssLeftSection">Text of the left section, with any codes. Empty when the section has no text.</param>
		/// <param name="ssCenterSection">Text of the centre section, with any codes. Empty when the section has no text.</param>
		/// <param name="ssRightSection">Text of the right section, with any codes. Empty when the section has no text.</param>
		void MssWorksheet_GetHeader(object ssWorksheet, bool ssIsEven, out string ssLeftSection, out string ssCenterSection, out string ssRightSection);

		/// <summary>
		/// Returns the left, centre and right sections of the odd-page or even-page footer as stored, with codes such as &amp;P left as text. A section that isn&apos;t set is empty.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read.</param>
		/// <param name="ssIsEven">True reads the even-page footer, False the odd-page footer.</param>
		/// <param name="ssLeftSection">Text of the left section, with any codes. Empty when the section has no text.</param>
		/// <param name="ssCenterSection">Text of the centre section, with any codes. Empty when the section has no text.</param>
		/// <param name="ssRightSection">Text of the right section, with any codes. Empty when the section has no text.</param>
		void MssWorksheet_GetFooter(object ssWorksheet, bool ssIsEven, out string ssLeftSection, out string ssCenterSection, out string ssRightSection);

		/// <summary>
		/// Empties the cell at Row and StartColumn (an empty cell is not the same as 0 or an empty text). With IsMerged True it empties the cells from StartColumn to EndColumn in that row and merges them.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssRow">1-based row number.</param>
		/// <param name="ssStartColumn">1-based column of the cell to empty, or of the first cell of the merged range.</param>
		/// <param name="ssEndColumn">1-based column of the last cell of the merged range. Must be above 0 when IsMerged is True; ignored otherwise.</param>
		/// <param name="ssIsMerged">True empties the cells from StartColumn to EndColumn and leaves them merged. False empties only the StartColumn cell.</param>
		void MssCell_ClearValueByIndex(object ssWorksheet, int ssRow, int ssStartColumn, int ssEndColumn, bool ssIsMerged);

		/// <summary>
		/// Empties the cell with the given address (an empty cell is not the same as 0 or an empty text). With IsMerged True, CellName is a range such as A1:B1, which is emptied and left merged.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssCellName">Address of the cell to empty, such as A1. With IsMerged True, the merged range, such as A1:B1.</param>
		/// <param name="ssIsMerged">True empties the range in CellName and leaves it merged. False empties the cell at CellName.</param>
		void MssCell_ClearValueByName(object ssWorksheet, string ssCellName, bool ssIsMerged);

		/// <summary>
		/// Returns the formula of the cell at a 1-based Row and Column, without the leading =. Returns an empty text when the cell has no formula.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read from.</param>
		/// <param name="ssRow">1-based row number.</param>
		/// <param name="ssColumn">1-based column number (A = 1).</param>
		/// <param name="ssFormula">The formula, such as SUM(A1:A2). Empty when the cell has no formula.</param>
		void MssCell_ReadFormulaByIndex(object ssWorksheet, int ssRow, int ssColumn, out string ssFormula);

		/// <summary>
		/// Splits a cell or range address, such as AB47 or A11:AB47, into 1-based row and column numbers; for a single cell the end equals the start. Throws for an empty or invalid address, or one beyond XFD1048576.
		/// </summary>
		/// <param name="ssAddress">Cell or range address such as AB47 or A11:AB47, in any case. A whole column such as A:A is accepted.</param>
		/// <param name="ssRowStart">1-based row of the cell, or the first row of the range.</param>
		/// <param name="ssColStart">1-based column of the cell, or the first column of the range (A = 1).</param>
		/// <param name="ssRowEnd">1-based last row of the range; RowStart for a single cell, 1048576 for a whole column.</param>
		/// <param name="ssColEnd">1-based last column of the range; ColStart for a single cell.</param>
		void MssAddress_From_Text(string ssAddress, out int ssRowStart, out int ssColStart, out int ssRowEnd, out int ssColEnd);

		/// <summary>
		/// Builds an address from 1-based row and column numbers: a cell such as AB47, or a range such as C11:AB47 when RowEnd and ColEnd are set. Throws when RowStart or ColStart is below 1, or a value is beyond XFD1048576.
		/// </summary>
		/// <param name="ssRowStart">1-based row of the cell, or the first row of the range.</param>
		/// <param name="ssColStart">1-based column of the cell, or the first column of the range (A = 1).</param>
		/// <param name="ssRowEnd">1-based last row of the range. When RowEnd or ColEnd is 0, the address is the single cell.</param>
		/// <param name="ssColEnd">1-based last column of the range. When RowEnd or ColEnd is 0, the address is the single cell.</param>
		/// <param name="ssAddress">The address, such as AB47, or C11:AB47 for a range.</param>
		void MssAddress_From_RowCol(int ssRowStart, int ssColStart, int ssRowEnd, int ssColEnd, out string ssAddress);

		/// <summary>
		/// Returns the workbook&apos;s document properties: Author, Category, Comments, Company, Keywords, LastModifiedBy, Manager, Status, Subject and Title. A property that isn&apos;t set is empty.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to read.</param>
		/// <param name="ssProperties">The ten document properties. A property that isn&apos;t set is empty.</param>
		void MssExcel_GetProperties(object ssWorkbook, out RCOfficePropertiesRecord ssProperties);

		/// <summary>
		/// Sets the workbook&apos;s document properties from Properties. With IgnoreBlank True, empty fields keep their current values; with False, empty fields clear the property.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to change.</param>
		/// <param name="ssProperties">The properties to set: Author, Category, Comments, Company, Keywords, LastModifiedBy, Manager, Status, Subject and Title.</param>
		/// <param name="ssIgnoreBlank">True leaves a property unchanged when its field in Properties is empty. False clears it.</param>
		void MssExcel_SetProperties(object ssWorkbook, RCOfficePropertiesRecord ssProperties, bool ssIgnoreBlank);

		/// <summary>
		/// Clears the workbook&apos;s document properties. Each Clear input selects one property and defaults to True, so by default all of them are cleared; set the ones to keep to False.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to change.</param>
		/// <param name="ssClearTitle">True clears the Title property.</param>
		/// <param name="ssClearSubject">True clears the Subject property.</param>
		/// <param name="ssClearAuthor">True clears the Author property.</param>
		/// <param name="ssClearComments">True clears the Comments property.</param>
		/// <param name="ssClearKeywords">True clears the Keywords property.</param>
		/// <param name="ssClearLastModifiedBy">True clears the LastModifiedBy property.</param>
		/// <param name="ssClearCategory">True clears the Category property.</param>
		/// <param name="ssClearStatus">True clears the Status property.</param>
		/// <param name="ssClearCompany">True clears the Company property.</param>
		/// <param name="ssClearManager">True clears the Manager property.</param>
		void MssExcel_ClearProperties(object ssWorkbook, bool ssClearTitle, bool ssClearSubject, bool ssClearAuthor, bool ssClearComments, bool ssClearKeywords, bool ssClearLastModifiedBy, bool ssClearCategory, bool ssClearStatus, bool ssClearCompany, bool ssClearManager);

		/// <summary>
		/// Copies the cells of RangeStart, values and formatting, to RangeEnd on the same worksheet. Cells already at the destination are overwritten; the source is not changed. Throws for an empty or invalid address.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet that holds both ranges.</param>
		/// <param name="ssRangeStart">The source: a cell or range such as A1:B5.</param>
		/// <param name="ssRangeEnd">The destination: a cell or range such as G1:H5. Cells there are overwritten.</param>
		void MssWorksheet_CopyRange(object ssWorksheet, string ssRangeStart, string ssRangeEnd);

		/// <summary>
		/// Converts a hex colour such as #FF0000 to the text RGB(255, 0, 0). An empty code, or &quot;No Fill Color&quot; from Cell_GetFillColorByIndex, returns &quot;No Fill Color&quot;.
		/// </summary>
		/// <param name="ssHexCode">Hex colour such as #FFFFFF, in any case.</param>
		/// <param name="ssRGB">Text such as RGB(255, 255, 255), or &quot;No Fill Color&quot; when HexCode was empty or &quot;No Fill Color&quot;.</param>
		void MssUtil_ConvertHexCodeToRGB(string ssHexCode, out string ssRGB);

		/// <summary>
		/// Returns the fill colour of the cell at a 1-based Row and Column as #RRGGBB, or the text &quot;No Fill Color&quot; when the cell has no RGB fill colour.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read.</param>
		/// <param name="ssRow">1-based row number.</param>
		/// <param name="ssColumn">1-based column number (A = 1).</param>
		/// <param name="ssFillColor">Hex colour such as #FF0000, or &quot;No Fill Color&quot; when the cell has no RGB fill colour.</param>
		void MssCell_GetFillColorByIndex(object ssWorksheet, int ssRow, int ssColumn, out string ssFillColor);

		/// <summary>
		/// Returns the fill colour of the cell with the given address, such as A1, as #RRGGBB, or the text &quot;No Fill Color&quot; when the cell has no RGB fill colour.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read.</param>
		/// <param name="ssCellName">Address of the cell, such as A1.</param>
		/// <param name="ssFillColor">Hex colour such as #FF0000, or &quot;No Fill Color&quot; when the cell has no RGB fill colour.</param>
		void MssCell_GetFillColorByName(object ssWorksheet, string ssCellName, out string ssFillColor);

		/// <summary>
		/// Freezes the rows above Row and the columns left of Column, replacing any earlier freeze. Row 2, Column 1 freezes the first row; Row 1, Column 2 the first column; Row 1, Column 1 removes the freeze. Row must be 1 to 1048576 and Column 1 to 16384; other values throw and the sheet is not changed.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssRow">1-based first row that scrolls; the rows above it are frozen. 1 freezes no rows.</param>
		/// <param name="ssColumn">1-based first column that scrolls; the columns left of it are frozen. 1 freezes no columns.</param>
		void MssCell_Freeze(object ssWorksheet, int ssRow, int ssColumn);

		/// <summary>
		/// Returns the merged cell ranges of every worksheet as one text: a line &quot;Worksheet: &lt;name&gt;&quot; and then its ranges separated by &quot;; &quot;. Returns &quot;No merged cells found in any worksheet.&quot; when there are none.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to read.</param>
		/// <param name="ssMergedRange">The merged ranges per worksheet, such as &quot;Worksheet: Sheet1&quot; followed by &quot;A1:B2; D4:E4&quot; on the next line. Sheets without merged cells are left out.</param>
		void MssWorkbook_GetMergedCellRanges(object ssWorkbook, out string ssMergedRange);

		/// <summary>
		/// Sets every worksheet to right-to-left view and returns the workbook as .xlsx binary data. The setting stays on the open workbook, so later saves are right-to-left too.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to save.</param>
		/// <param name="ssBinaryData">The .xlsx file content, with every worksheet in right-to-left view.</param>
		void MssWorkbook_SaveRightToLeft(object ssWorkbook, out byte[] ssBinaryData);

		/// <summary>
		/// Returns the merged cell ranges of the worksheet as one text separated by &quot;; &quot;, such as A1:A3; B1:C2. When there are none, it returns the text &quot;No merged cells found.&quot; instead of an empty value.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet whose merged ranges are read.</param>
		/// <param name="ssMergedRange">A1-style ranges separated by &quot;; &quot;, such as A1:A3; B1:C2. &quot;No merged cells found.&quot; when the worksheet has no merged cells.</param>
		void MssWorksheet_GetMergedCellRanges(object ssWorksheet, out string ssMergedRange);

		/// <summary>
		/// Groups columns StartColumn to EndColumn into an outline at OutlineLevel. With Collapsed True the columns are hidden, with False they are shown. Does nothing if StartColumn is after EndColumn.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssStartColumn">1-based first column of the group (A = 1).</param>
		/// <param name="ssEndColumn">1-based last column of the group, included.</param>
		/// <param name="ssOutlineLevel">Outline (nesting) level: 1 for a top-level group, higher for nested groups. 0 or less is treated as 1.</param>
		/// <param name="ssCollapsed">True collapses the group and hides its columns. False leaves it expanded with its columns shown.</param>
		void MssColumn_Group(object ssWorksheet, int ssStartColumn, int ssEndColumn, int ssOutlineLevel, bool ssCollapsed);

		/// <summary>
		/// Removes the outline from rows StartRow to EndRow and shows them, including rows that were hidden on their own.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssStartRow">1-based first row to ungroup.</param>
		/// <param name="ssEndRow">1-based last row to ungroup, included.</param>
		void MssRow_Ungroup(object ssWorksheet, int ssStartRow, int ssEndRow);

		/// <summary>
		/// Groups rows StartRow to EndRow into an outline at OutlineLevel. With Collapsed True the rows are hidden, with False they are shown. Does nothing if StartRow is after EndRow.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssStartRow">1-based first row of the group.</param>
		/// <param name="ssEndRow">1-based last row of the group, included.</param>
		/// <param name="ssOutlineLevel">Outline (nesting) level: 1 for a top-level group, higher for nested groups. 0 or less is treated as 1.</param>
		/// <param name="ssCollapsed">True collapses the group and hides its rows. False leaves it expanded with its rows shown.</param>
		void MssRow_Group(object ssWorksheet, int ssStartRow, int ssEndRow, int ssOutlineLevel, bool ssCollapsed);

		/// <summary>
		/// Removes the outline from columns StartColumn to EndColumn and shows them, including columns that were hidden on their own.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssStartColumn">1-based first column to ungroup (A = 1).</param>
		/// <param name="ssEndColumn">1-based last column to ungroup, included.</param>
		void MssColumn_Ungroup(object ssWorksheet, int ssStartColumn, int ssEndColumn);

		/// <summary>
		/// Sets the range Excel prints for the worksheet. An empty Range clears the print area, so the whole sheet prints. Throws for an invalid address or one on another worksheet.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to set up for printing.</param>
		/// <param name="ssRange">Print area such as A1:H50; several areas are separated by commas. A sheet prefix must name this worksheet. Empty clears the print area.</param>
		void MssWorksheet_SetPrintArea(object ssWorksheet, string ssRange);

		/// <summary>
		/// Sets the print orientation, paper size and fit-to-page scaling of the worksheet. Orientation is set on every call: Portrait unless Landscape is given. PaperSize 0 keeps the current paper size.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to set up for printing.</param>
		/// <param name="ssOrientation">Landscape or Portrait, in any case. Empty or any other text means Portrait.</param>
		/// <param name="ssPaperSize">Excel paper size code, such as 9 = A4, 1 = Letter, 8 = A3, 5 = Legal. 0 keeps the current paper size.</param>
		/// <param name="ssFitToPage">True scales the sheet to FitToWidth by FitToHeight pages. False turns fit-to-page off and ignores both.</param>
		/// <param name="ssFitToWidth">Number of pages wide when FitToPage is True. 0 keeps the current value.</param>
		/// <param name="ssFitToHeight">Number of pages tall when FitToPage is True; 0 means as many as needed.</param>
		void MssWorksheet_SetPageLayout(object ssWorksheet, string ssOrientation, int ssPaperSize, bool ssFitToPage, int ssFitToWidth, int ssFitToHeight);

		/// <summary>
		/// Sets the rows and columns repeated on every printed page. Each call replaces the previous setting; an empty part means none, so both empty removes the print titles.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to set up for printing.</param>
		/// <param name="ssRepeatRows">Rows repeated at the top of each page, such as 1:1 or 1:2. Empty means none.</param>
		/// <param name="ssRepeatColumns">Columns repeated at the left of each page, such as A:A or A:B. Empty means none.</param>
		void MssWorksheet_SetPrintTitles(object ssWorksheet, string ssRepeatRows, string ssRepeatColumns);

		/// <summary>
		/// Sets the six page margins of the worksheet, in inches. All six are written on every call, so pass the current value for any margin you don&apos;t want to change.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to set up for printing.</param>
		/// <param name="ssTop">Top margin in inches, such as 0.75.</param>
		/// <param name="ssBottom">Bottom margin in inches, such as 0.75.</param>
		/// <param name="ssLeft">Left margin in inches, such as 0.7.</param>
		/// <param name="ssRight">Right margin in inches, such as 0.7.</param>
		/// <param name="ssHeader">Distance from the top edge of the page to the header, in inches. Keep it smaller than Top so the header doesn&apos;t overlap the cells.</param>
		/// <param name="ssFooter">Distance from the bottom edge of the page to the footer, in inches. Keep it smaller than Bottom so the footer doesn&apos;t overlap the cells.</param>
		void MssWorksheet_SetMargins(object ssWorksheet, decimal ssTop, decimal ssBottom, decimal ssLeft, decimal ssRight, decimal ssHeader, decimal ssFooter);

		/// <summary>
		/// Turns Range into an Excel table with a built-in style. With ShowTotal a totals row is added below Range. Throws if Range has several areas or overlaps another table, a header repeats another one, or TableName is invalid or already used.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet that holds the range.</param>
		/// <param name="ssRange">One rectangular range including the header row, such as A1:D20, without the totals row. With ShowHeader True, the header texts must differ (ignoring case); empty header cells are named Column1, Column2 and so on.</param>
		/// <param name="ssTableName">Name of the table, unique in the workbook.</param>
		/// <param name="ssTableStyle">Built-in style name, in any case, such as None, Light1, Medium9 or Dark1. Empty or unknown means Medium2.</param>
		/// <param name="ssShowHeader">True shows the header row. False hides it, and the filter buttons with it.</param>
		/// <param name="ssShowFilter">True shows filter buttons in the header row. Ignored when ShowHeader is False.</param>
		/// <param name="ssShowTotal">True adds a totals row below Range. Throws if Range already ends at the last row.</param>
		void MssWorksheet_AddTable(object ssWorksheet, string ssRange, string ssTableName, string ssTableStyle, bool ssShowHeader, bool ssShowFilter, bool ssShowTotal);

		/// <summary>
		/// Turns a cell into a hyperlink. The cell shows DisplayText, or the Url when DisplayText is empty, in blue underlined text. An existing link is replaced. Throws for an empty or invalid CellName.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssCellName">Address of the cell, such as A1.</param>
		/// <param name="ssUrl">Link target including the scheme, such as https://example.com or mailto:someone@example.com.</param>
		/// <param name="ssDisplayText">Text shown in the cell. When empty, the Url is shown.</param>
		void MssCell_AddHyperlink(object ssWorksheet, string ssCellName, string ssUrl, string ssDisplayText);

		/// <summary>
		/// Sets the colour of the worksheet&apos;s tab. A value that is not a valid hex colour does not throw: the tab becomes white.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssHexColor">Hex colour: #RGB (such as #F00), #RRGGBB or #AARRGGBB. The # is optional and the case does not matter. Any other text gives white.</param>
		void MssWorksheet_SetTabColor(object ssWorksheet, string ssHexColor);

		/// <summary>
		/// Adds a data validation rule to CellRange. ValidationType is Integer, Decimal, DateTime, TextLength or Custom (a formula); for a list use Worksheet_AddDropdown. Throws, before anything changes, for an invalid type, an unknown Operator, or a missing or unconvertible bound (Formula2 is needed for between and notBetween).
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssCellRange">Cells the rule applies to, such as B2:B100. An empty or invalid address throws.</param>
		/// <param name="ssValidation">The rule: ValidationType, Operator (empty means between; ignored for Custom), Formula1 and Formula2 (the bounds, in invariant format; Formula2 is required for between and notBetween), AllowBlank, ErrorStyle and the error and prompt texts. Empty texts are left unset.</param>
		void MssWorksheet_AddDataValidation(object ssWorksheet, string ssCellRange, RCDataValidationRecord ssValidation);

		/// <summary>
		/// Returns the cells of a range that have a value, as a list of Row, Column and Value. Empty cells are left out. An empty CellRange returns an empty list.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read from.</param>
		/// <param name="ssCellRange">Range such as A1:E100, or a single cell such as B2. Empty returns an empty list.</param>
		/// <param name="ssCells">One record per cell with a value: 1-based Row and Column, and Value as the stored value in text, with a full stop as decimal separator (no number format applied).</param>
		void MssWorksheet_ReadRange(object ssWorksheet, string ssCellRange, out RLCellDataRecordList ssCells);

		/// <summary>
		/// Adds sparklines (small in-cell charts): one in each cell of LocationRange, each drawn from the matching row of DataRange.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet that receives the sparklines.</param>
		/// <param name="ssLocationRange">Cells that hold the sparklines, one each, such as F2:F10.</param>
		/// <param name="ssDataRange">Source data, such as A2:E10. Each row feeds one sparkline of LocationRange, in order.</param>
		/// <param name="ssSparklineType">Line, Column or Stacked, in any case. Empty or unknown means Line.</param>
		/// <param name="ssColor">Hex colour such as #638EC6. Empty keeps the default colour; text that is not valid hex gives white.</param>
		void MssWorksheet_AddSparkline(object ssWorksheet, string ssLocationRange, string ssDataRange, string ssSparklineType, string ssColor);

		/// <summary>
		/// Returns the first and last row and column of the used area of a worksheet, and its A1-style address. Positions are 1-based; an empty worksheet gives HasData False, zeros and an empty Address.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read.</param>
		/// <param name="ssHasData">True when the worksheet has a used area, False when it has no cells.</param>
		/// <param name="ssStartRow">1-based number of the first used row. 0 when the worksheet is empty.</param>
		/// <param name="ssStartColumn">1-based number of the first used column (A = 1). 0 when the worksheet is empty.</param>
		/// <param name="ssEndRow">1-based number of the last used row. 0 when the worksheet is empty.</param>
		/// <param name="ssEndColumn">1-based number of the last used column (A = 1). 0 when the worksheet is empty.</param>
		/// <param name="ssAddress">A1-style range of the used area, such as A1:F20. Empty when the worksheet is empty.</param>
		void MssWorksheet_GetUsedRange(object ssWorksheet, out bool ssHasData, out int ssStartRow, out int ssStartColumn, out int ssEndRow, out int ssEndColumn, out string ssAddress);

		/// <summary>
		/// Writes each record of Cells to its cell and returns how many were written. Records with a Row or Column below 1 are skipped. The cells&apos; formatting is not changed.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to write to.</param>
		/// <param name="ssCells">The cells to write, each with a 1-based Row and Column and a Value as text. An empty list writes nothing.</param>
		/// <param name="ssParseValues">True writes a value that reads as a number, boolean or date (invariant format) as that type, so 007 becomes 7. False writes every value as text.</param>
		/// <param name="ssCellsWritten">Number of cells written, not counting skipped records.</param>
		void MssWorksheet_WriteCells(object ssWorksheet, RLCellDataRecordList ssCells, bool ssParseValues, out int ssCellsWritten);

		/// <summary>
		/// Replaces FindText with ReplaceText in the text cells of Range, or of the whole used range when all Range fields are 0. Numbers, dates, other non-text cells and cells with a formula are skipped, even a formula that shows text. Returns how many cells changed.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssRange">The range to search, with 1-based start and end rows and columns. All four 0 searches the whole used range.</param>
		/// <param name="ssFindText">The text to find. Empty throws.</param>
		/// <param name="ssReplaceText">The replacement text. Empty removes the text found.</param>
		/// <param name="ssMatchCase">True matches case exactly. False ignores case.</param>
		/// <param name="ssMatchEntireCell">True replaces only cells whose whole text equals FindText. False replaces every occurrence inside the text.</param>
		/// <param name="ssReplacedCount">Number of cells changed, not of occurrences. 0 when nothing matched.</param>
		void MssCells_Replace(object ssWorksheet, RCRangeRecord ssRange, string ssFindText, string ssReplaceText, bool ssMatchCase, bool ssMatchEntireCell, out int ssReplacedCount);

		/// <summary>
		/// Creates a pivot table at Location from SourceRange of SourceWorksheet, putting each field of Fields on its axis. Throws if SourceWorksheet is in another workbook or a field name is not in the header row.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet that receives the pivot table.</param>
		/// <param name="ssLocation">Cell for the pivot table&apos;s top-left corner, such as A1. Required.</param>
		/// <param name="ssSourceWorksheet">The worksheet with the source data, in the same workbook as Worksheet.</param>
		/// <param name="ssSourceRange">Source data including the header row, such as A1:D100. Required.</param>
		/// <param name="ssPivotTableName">Name of the pivot table.</param>
		/// <param name="ssFields">One record per field: FieldName (a header of SourceRange), Axis (Row, Column, Data or Filter) and, for Data, Function such as Sum or Count (empty or unknown means Sum). An empty FieldName is skipped.</param>
		/// <param name="ssRowGrandTotals">True shows grand totals for rows.</param>
		/// <param name="ssColumnGrandTotals">True shows grand totals for columns.</param>
		void MssWorksheet_AddPivotTable(object ssWorksheet, string ssLocation, object ssSourceWorksheet, string ssSourceRange, string ssPivotTableName, RLPivotFieldRecordList ssFields, bool ssRowGrandTotals, bool ssColumnGrandTotals);

		/// <summary>
		/// Returns the workbook as an encrypted .xlsx that needs Password to open. Throws if Password is empty. The open workbook is not encrypted, so later saves are plain.
		/// </summary>
		/// <param name="ssWorkbook">The workbook to save.</param>
		/// <param name="ssPassword">Password needed to open the file in Excel or with Workbook_Open. Must not be empty.</param>
		/// <param name="ssBinaryData">The encrypted .xlsx file content.</param>
		void MssWorkbook_SaveWithPassword(object ssWorkbook, string ssPassword, out byte[] ssBinaryData);

		/// <summary>
		/// Sorts the rows of Range by SortFields, moving values and formatting together. Throws if the rows to sort contain merged cells or formulas, or a sort column is outside Range.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssRange">The range to sort, such as A1:D100. Required.</param>
		/// <param name="ssHasHeader">True keeps the first row of Range in place as a header and sorts the rows below it. False sorts every row.</param>
		/// <param name="ssSortFields">The columns to sort by, most important first. Each has a Column, 1-based and counted from the left of Range, and Descending. At least one is required.</param>
		void MssWorksheet_SortRange(object ssWorksheet, string ssRange, bool ssHasHeader, RLSortFieldRecordList ssSortFields);

		/// <summary>
		/// Sets how the worksheet looks on screen: gridlines, row and column headers, and zoom. All three are always written, so inputs left at their defaults reset that setting. Throws if ZoomScale is not from 10 to 400.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to change.</param>
		/// <param name="ssShowGridLines">True shows the cell gridlines, False hides them.</param>
		/// <param name="ssShowHeaders">True shows the row numbers and column letters, False hides them.</param>
		/// <param name="ssZoomScale">Zoom percentage, from 10 to 400. A value outside this range throws.</param>
		void MssWorksheet_SetView(object ssWorksheet, bool ssShowGridLines, bool ssShowHeaders, int ssZoomScale);

		/// <summary>
		/// Places an image, such as a logo, in the left, centre or right section of the page header or footer. When odd and even pages have their own header and footer, as after Worksheet_SetHeader or Worksheet_SetFooter, the image goes on both. Those two actions replace images, so call them first; an image added before them stays on odd pages only.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to set up for printing.</param>
		/// <param name="ssImage">The image: PNG, JPEG, GIF or BMP, up to 40 megapixels. Empty or other content throws.</param>
		/// <param name="ssInFooter">True places the image in the footer, False in the header.</param>
		/// <param name="ssAlignment">Section for the image: Left, Center or Right, in any case. Empty means Left; any other value throws.</param>
		void MssWorksheet_AddHeaderFooterImage(object ssWorksheet, byte[] ssImage, bool ssInFooter, string ssAlignment);

		/// <summary>
		/// Returns whether a worksheet is visible, hidden or very hidden, with the same values as the Hidden input of Worksheet_Hide_Show.
		/// </summary>
		/// <param name="ssWorksheet">The worksheet to read.</param>
		/// <param name="ssHidden">0 = visible, 1 = hidden (the user can show it again in Excel), 2 = very hidden (it can&apos;t be shown from Excel).</param>
		void MssWorksheet_GetVisibility(object ssWorksheet, out int ssHidden);

	} // IssAdvanced_Excel

} // OutSystems.NssAdvanced_Excel
