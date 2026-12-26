package com.bornfire.xbrl.services;

import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Date;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.ss.util.WorkbookUtil;

/** Fills the Sign_Off_v1.xlsx template for one quarter or year. */
public final class DeptSignOffExcel {

	// Row and column numbers are zero-based: row 9 is Excel row 10, column 1 is column B.
	private static final int FIRST_DEPT_ROW = 9;
	private static final int TEMPLATE_DEPT_ROWS = 14;
	private static final int EXEC_ROW = 24; // Excel row 25: CCO in B25, CRO in F25

	private DeptSignOffExcel() {
	}

	/**
	 * @param departments all departments, each as {name, tables, dataPoints}
	 * @param signed      rows from DeptSignOffHelper.prepareDepartmentRows
	 * @param cco         name, date and time of the last CCO verification, empty when there is none
	 * @param cro         the same for the CRO
	 */
	public static byte[] build(Path template, Date reportDate, String timeperiod, String generatedBy,
			List<String[]> departments, List<Map<String, Object>> signed, String cco, String cro) throws Exception {

		String period = "Quarter ended " + new SimpleDateFormat("dd.MM.yyyy").format(reportDate)
				+ ("YEARLY".equalsIgnoreCase(timeperiod) ? " (Annual)" : " (Quarterly)");
		String generated = new SimpleDateFormat("dd.MM.yyyy HH:mm").format(new Date()) + " by " + generatedBy;

		Map<String, Map<String, Object>> signedByDept = new LinkedHashMap<String, Map<String, Object>>();
		for (Map<String, Object> r : signed) {
			signedByDept.put(key(r.get("department")), r);
		}

		try (InputStream in = Files.newInputStream(template);
				Workbook wb = WorkbookFactory.create(in);
				ByteArrayOutputStream out = new ByteArrayOutputStream()) {

			Sheet summary = wb.getSheet("CCO CRO");
			fillSummary(summary, period, generated, departments, signedByDept);
			set(summary, EXEC_ROW, 1, cco); // B25
			set(summary, EXEC_ROW, 5, cro); // F25
			fillDepartmentSheets(wb, period, generated, signed);

			wb.setActiveSheet(0);
			wb.setSelectedTab(0);
			wb.write(out);
			return out.toByteArray();
		}
	}

	/** Fills only the departments already listed in the template. No rows are added, removed or restyled. */
	private static void fillSummary(Sheet sheet, String period, String generated, List<String[]> departments,
			Map<String, Map<String, Object>> signedByDept) {
		set(sheet, 4, 2, period);    // C5
		set(sheet, 6, 2, generated); // C7

		Map<String, String[]> details = new LinkedHashMap<String, String[]>();
		for (String[] d : departments) {
			details.put(match(d[0]), d);
		}
		Map<String, Map<String, Object>> signed = new LinkedHashMap<String, Map<String, Object>>();
		for (Map.Entry<String, Map<String, Object>> e : signedByDept.entrySet()) {
			signed.put(match(e.getKey()), e.getValue());
		}

		for (int row = FIRST_DEPT_ROW; row < FIRST_DEPT_ROW + TEMPLATE_DEPT_ROWS; row++) {
			String name = match(sheet.getRow(row).getCell(2).getStringCellValue()); // column C
			String[] d = details.get(name);
			Map<String, Object> r = signed.get(name); // null = not signed off

			set(sheet, row, 3, d == null ? "" : d[1]);
			if (d == null || d[2] == null || d[2].isEmpty()) {
				set(sheet, row, 4, "");
			} else {
				sheet.getRow(row).getCell(4).setCellValue(Integer.parseInt(d[2]));
			}
			set(sheet, row, 5, value(r, "makerDisplay"));
			set(sheet, row, 6, value(r, "checkerDisplay"));
			set(sheet, row, 7, value(r, "deptHeadDisplay"));
			set(sheet, row, 8, value(r, "evidence"));
		}
	}

	/** Compares names ignoring case, spaces and punctuation, so "Retail-CASA" matches "Retail CASA". */
	private static String match(String name) {
		return name == null ? "" : name.replaceAll("[^A-Za-z0-9]", "").toUpperCase();
	}

	/** One "Department" sheet for every department that has signed off. */
	private static void fillDepartmentSheets(Workbook wb, String period, String generated,
			List<Map<String, Object>> signed) {
		int template = wb.getSheetIndex("Department");

		// copy the blank template first, then fill each copy
		List<Sheet> sheets = new ArrayList<Sheet>();
		sheets.add(wb.getSheetAt(template));
		for (int i = 1; i < signed.size(); i++) {
			sheets.add(wb.cloneSheet(template));
		}

		for (int i = 0; i < signed.size(); i++) {
			Map<String, Object> r = signed.get(i);
			Sheet sheet = sheets.get(i);
			String dept = text(r.get("department"));
			int index = wb.getSheetIndex(sheet);
			wb.setSheetName(index, sheetName(wb, dept, index));

			set(sheet, 5, 2, period);    // C6
			set(sheet, 7, 2, generated); // C8
			Cell confirmation = sheet.getRow(8).getCell(1); // B9
			confirmation.setCellValue(confirmation.getStringCellValue().replaceFirst("_{3,}",
					java.util.regex.Matcher.quoteReplacement(dept)));

			set(sheet, 9, 2, dept);                              // C10
			set(sheet, 10, 2, text(r.get("tables")));            // C11
			set(sheet, 11, 2, text(r.get("dataPoints")));        // C12
			set(sheet, 12, 2, text(r.get("evidence")));          // C13
			set(sheet, 13, 2, text(r.get("makerDisplay")));      // C14
			set(sheet, 14, 2, text(r.get("checkerDisplay")));    // C15
			set(sheet, 15, 2, text(r.get("deptHeadDisplay")));   // C16, blank when no head
		}

		// CCO CRO goes last
		wb.setSheetOrder("CCO CRO", wb.getNumberOfSheets() - 1);
	}

	/** Excel sheet names: no / \ ? * [ ] :, at most 31 characters, and unique. */
	private static String sheetName(Workbook wb, String dept, int ownIndex) {
		String base = WorkbookUtil.createSafeSheetName(dept);
		String name = base;
		int n = 2;
		while (wb.getSheetIndex(name) >= 0 && wb.getSheetIndex(name) != ownIndex) {
			String suffix = " " + n++;
			name = base.substring(0, Math.min(base.length(), 31 - suffix.length())) + suffix;
		}
		return name;
	}

	private static void set(Sheet sheet, int row, int col, String value) {
		sheet.getRow(row).getCell(col, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(value);
	}

	private static String value(Map<String, Object> row, String name) {
		return row == null ? "" : text(row.get(name));
	}

	private static String text(Object o) {
		return o == null ? "" : String.valueOf(o);
	}

	private static String key(Object o) {
		return text(o).trim().toUpperCase();
	}
}
