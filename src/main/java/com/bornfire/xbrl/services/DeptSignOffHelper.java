package com.bornfire.xbrl.services;

import java.io.ByteArrayOutputStream;
import java.text.ParseException;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Calendar;
import java.util.Collections;
import java.util.Comparator;
import java.util.Date;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import com.bornfire.xbrl.entities.RT_MC_DEPARTMENT_SIGNOFF_ENTITY;

/**
 * Helper for Department Sign Off Status filtering, sorting, pagination, and quarter-wise Excel download.
 */
public final class DeptSignOffHelper {

	public static final String[] EXPORT_HEADERS = {
			"S.No.",
			"Department",
			"Tables",
			"Data points",
			"Maker \u2013 data entry (name, date and time)",
			"Checker \u2013 verification (name, date and time)",
			"Department Head \u2013 approval (name, date and time)",
			"Evidence uploaded"
	};

	private DeptSignOffHelper() {
	}

	/**
	 * Parses a date strictly so invalid calendar dates like 31-02-2026 are rejected.
	 */
	public static Date parseStrictDate(String dateStr, String pattern, String fieldLabel) throws ParseException {
		if (dateStr == null || dateStr.trim().isEmpty()) {
			throw new ParseException(fieldLabel + " is required.", 0);
		}
		SimpleDateFormat sdf = new SimpleDateFormat(pattern);
		sdf.setLenient(false);
		return sdf.parse(dateStr.trim());
	}

	public static String formatDateTime(Date date) {
		if (date == null) {
			return "";
		}
		return new SimpleDateFormat("dd.MM.yyyy HH:mm").format(date);
	}

	public static String buildNameAndId(String name, String id) {
		String cleanId = id == null ? "" : id.trim();
		String cleanName = name == null ? "" : name.trim();
		if (cleanId.isEmpty()) {
			return cleanName;
		}
		if (cleanName.isEmpty()) {
			return cleanId;
		}
		return cleanName + " (" + cleanId + ")";
	}

	/**
	 * Formats name and timestamp as "{name} {dd.mm.yyyy hh:mm}" for table cells and Excel download.
	 */
	public static String joinNameAndDateTime(String name, Date dt) {
		String cleanName = name == null ? "" : name.trim();
		String dtStr = formatDateTime(dt);
		if (!cleanName.isEmpty() && !dtStr.isEmpty()) {
			return cleanName + " " + dtStr;
		}
		if (!cleanName.isEmpty()) {
			return cleanName;
		}
		return dtStr;
	}

	/**
	 * Resolves the department's assigned table numbers (e.g. "2, 4, 7").
	 * Why: Old sign-off rows saved "ALL TABLES" in the DB, so live table numbers are looked up first.
	 */
	public static String resolveTablesForDepartment(String dept, String savedTablesName,
			Map<String, String> deptTableMap) {
		if (dept != null && deptTableMap != null) {
			String key = dept.trim().toUpperCase();
			String liveTables = deptTableMap.get(key);
			if (liveTables != null && !liveTables.trim().isEmpty()) {
				return liveTables.trim();
			}
		}
		if (savedTablesName != null && !savedTablesName.trim().isEmpty()
				&& !"ALL TABLES".equalsIgnoreCase(savedTablesName.trim())) {
			return savedTablesName.trim();
		}
		return "-";
	}

	public static String buildQuarterLabel(Date reportDate, String timeperiod) {
		if (reportDate == null) {
			return "";
		}
		Calendar cal = Calendar.getInstance();
		cal.setTime(reportDate);
		int year = cal.get(Calendar.YEAR);
		String formattedDate = new SimpleDateFormat("dd-MM-yyyy").format(reportDate);
		if ("YEARLY".equalsIgnoreCase(timeperiod)) {
			return "Yearly - " + year + " (" + formattedDate + ")";
		}
		int quarter = cal.get(Calendar.MONTH) / 3 + 1;
		return "Quarter " + quarter + " - " + year + " (" + formattedDate + ")";
	}

	public static String buildQuarterFileTag(Date reportDate, String timeperiod) {
		if (reportDate == null) {
			return "Quarter";
		}
		Calendar cal = Calendar.getInstance();
		cal.setTime(reportDate);
		int quarter = cal.get(Calendar.MONTH) / 3 + 1;
		String datePart = new SimpleDateFormat("dd-MM-yyyy").format(reportDate);
		if ("YEARLY".equalsIgnoreCase(timeperiod)) {
			return "Yearly_" + datePart;
		}
		return "Q" + quarter + "_" + datePart;
	}

	/**
	 * Keeps only the newest sign-off row per department and converts entities to flat display maps.
	 */
	public static List<Map<String, Object>> prepareDepartmentRows(List<RT_MC_DEPARTMENT_SIGNOFF_ENTITY> entities,
			Map<String, String> deptTableMap) {
		List<RT_MC_DEPARTMENT_SIGNOFF_ENTITY> sorted = new ArrayList<RT_MC_DEPARTMENT_SIGNOFF_ENTITY>();
		if (entities != null) {
			for (int i = 0; i < entities.size(); i++) {
				if (entities.get(i) != null) {
					sorted.add(entities.get(i));
				}
			}
		}

		// Sort by department A-Z, then newest checker time, then newest ID so first seen per department is latest.
		Collections.sort(sorted, new Comparator<RT_MC_DEPARTMENT_SIGNOFF_ENTITY>() {
			@Override
			public int compare(RT_MC_DEPARTMENT_SIGNOFF_ENTITY a, RT_MC_DEPARTMENT_SIGNOFF_ENTITY b) {
				String depA = a.getDepartment() == null ? "" : a.getDepartment().trim().toUpperCase();
				String depB = b.getDepartment() == null ? "" : b.getDepartment().trim().toUpperCase();
				int depCmp = depA.compareTo(depB);
				if (depCmp != 0) {
					return depCmp;
				}
				long timeA = a.getCheckerDatetime() == null ? 0L : a.getCheckerDatetime().getTime();
				long timeB = b.getCheckerDatetime() == null ? 0L : b.getCheckerDatetime().getTime();
				if (timeA != timeB) {
					return timeB > timeA ? 1 : -1;
				}
				long idA = a.getId() == null ? 0L : a.getId().longValue();
				long idB = b.getId() == null ? 0L : b.getId().longValue();
				if (idA != idB) {
					return idB > idA ? 1 : -1;
				}
				return 0;
			}
		});

		List<Map<String, Object>> rows = new ArrayList<Map<String, Object>>();
		Set<String> seenDepts = new HashSet<String>();

		for (int i = 0; i < sorted.size(); i++) {
			RT_MC_DEPARTMENT_SIGNOFF_ENTITY e = sorted.get(i);
			String deptName = e.getDepartment() == null ? "" : e.getDepartment().trim();
			String deptKey = deptName.toUpperCase();
			if (!seenDepts.add(deptKey)) {
				continue;
			}

			String tables = resolveTablesForDepartment(deptName, e.getTablesName(), deptTableMap);
			int dataPoints = e.getDataPoints() == null ? 0 : e.getDataPoints().intValue();

			String makerName    = (e.getMakerName() == null || e.getMakerName().trim().isEmpty())
			        ? "" : buildNameAndId(e.getMakerName(), e.getEntryUser());  
			String makerDisplay = joinNameAndDateTime(makerName, e.getMakerDatetime());

			String checkerName = e.getCheckerName() == null ? "" : e.getCheckerName().trim();
			String checkerDisplay = joinNameAndDateTime(checkerName, e.getCheckerDatetime());

			String deptHeadName = e.getDeptHeadName() == null ? "" : e.getDeptHeadName().trim();
			String deptHeadDisplay = joinNameAndDateTime(deptHeadName, e.getDeptHeadDatetime());

			String evidence = "Y".equalsIgnoreCase(e.getEvidenceUploaded()) ? "Yes" : "No";

			Map<String, Object> row = new LinkedHashMap<String, Object>();
			row.put("sno", rows.size() + 1);
			row.put("department", deptName);
			row.put("tables", tables);
			row.put("dataPoints", dataPoints);
			row.put("makerDisplay", makerDisplay);
			row.put("checkerDisplay", checkerDisplay);
			row.put("deptHeadDisplay", deptHeadDisplay);
			row.put("evidence", evidence);
			rows.add(row);
		}
		return rows;
	}

	/**
	 * Applies global keyword search and column-header multi-value filters (values joined by "||").
	 * Why "||" separator: The Tables column itself contains commas like "2, 4, 7".
	 */
	public static List<Map<String, Object>> filterRows(
			List<Map<String, Object>> allRows,
			String search,
			String department,
			String tables,
			String dataPoints,
			String maker,
			String checker,
			String deptHead,
			String evidence) {

		List<String> deptTokens = splitFilterTokens(department);
		List<String> tableTokens = splitFilterTokens(tables);
		List<String> dpTokens = splitFilterTokens(dataPoints);
		List<String> makerTokens = splitFilterTokens(maker);
		List<String> checkerTokens = splitFilterTokens(checker);
		List<String> deptHeadTokens = splitFilterTokens(deptHead);
		List<String> evidenceTokens = splitFilterTokens(evidence);

		// Validate numeric Data Points filter tokens early so bad custom input shows a clear message.
		for (int i = 0; i < dpTokens.size(); i++) {
			String token = dpTokens.get(i);
			if ("(Blank)".equalsIgnoreCase(token)) {
				continue;
			}
			try {
				int val = Integer.parseInt(token);
				if (val < 0) {
					throw new IllegalArgumentException("Data points filter cannot be negative.");
				}
			} catch (NumberFormatException ex) {
				throw new IllegalArgumentException("Data points filter must be a valid whole number.");
			}
		}

		String searchLow = search == null ? "" : search.trim().toLowerCase();
		List<Map<String, Object>> out = new ArrayList<Map<String, Object>>();
		if (allRows == null) {
			return out;
		}

		for (int i = 0; i < allRows.size(); i++) {
			Map<String, Object> row = allRows.get(i);

			String rowDept = stringVal(row.get("department"));
			String rowTables = stringVal(row.get("tables"));
			int rowDp = intVal(row.get("dataPoints"));
			String rowMaker = stringVal(row.get("makerDisplay"));
			String rowChecker = stringVal(row.get("checkerDisplay"));
			String rowDeptHead = stringVal(row.get("deptHeadDisplay"));
			String rowEvidence = stringVal(row.get("evidence"));

			if (!searchLow.isEmpty()
					&& !matchesGlobalSearch(rowDept, rowTables, rowDp, rowMaker, rowChecker, rowDeptHead, rowEvidence, searchLow)) {
				continue;
			}
			if (!matchesTextTokens(rowDept, deptTokens)) {
				continue;
			}
			if (!matchesTableTokens(rowTables, tableTokens)) {
				continue;
			}
			if (!matchesDataPointTokens(rowDp, dpTokens)) {
				continue;
			}
			if (!matchesTextTokens(rowMaker, makerTokens)) {
				continue;
			}
			if (!matchesTextTokens(rowChecker, checkerTokens)) {
				continue;
			}
			if (!matchesTextTokens(rowDeptHead, deptHeadTokens)) {
				continue;
			}
			if (!matchesTextTokens(rowEvidence, evidenceTokens)) {
				continue;
			}

			out.add(row);
		}
		return out;
	}

	/**
	 * Returns sorted distinct values for a single column (after applying other active column filters).
	 */
	public static List<String> getDistinctColumnValues(List<Map<String, Object>> filteredRows, String columnId) {
		List<String> values = new ArrayList<String>();
		Set<String> seen = new HashSet<String>();
		if (filteredRows == null || columnId == null) {
			return values;
		}

		for (int i = 0; i < filteredRows.size(); i++) {
			Map<String, Object> row = filteredRows.get(i);
			String val = stringVal(row.get(columnId)).trim();
			if (val.isEmpty()) {
				val = "(Blank)";
			}
			if (seen.add(val)) {
				values.add(val);
			}
		}

		if ("dataPoints".equals(columnId)) {
			Collections.sort(values, new Comparator<String>() {
				@Override
				public int compare(String a, String b) {
					if ("(Blank)".equals(a)) return 1;
					if ("(Blank)".equals(b)) return -1;
					int na = Integer.parseInt(a);
					int nb = Integer.parseInt(b);
					return na < nb ? -1 : (na > nb ? 1 : 0);
				}
			});
		} else {
			Collections.sort(values, String.CASE_INSENSITIVE_ORDER);
		}
		return values;
	}

	/**
	 * Sorts rows by the clicked column and direction.
	 */
	public static void sortRows(List<Map<String, Object>> rows, String sortCol, String sortDir) {
		if (rows == null || rows.size() <= 1 || sortCol == null || sortCol.trim().isEmpty()) {
			return;
		}
		final String col = sortCol.trim();
		final boolean desc = "desc".equalsIgnoreCase(sortDir);

		Collections.sort(rows, new Comparator<Map<String, Object>>() {
			@Override
			public int compare(Map<String, Object> a, Map<String, Object> b) {
				int cmp;
				if ("dataPoints".equalsIgnoreCase(col)) {
					int va = intVal(a.get("dataPoints"));
					int vb = intVal(b.get("dataPoints"));
					cmp = va < vb ? -1 : (va > vb ? 1 : 0);
				} else {
					String sa = stringVal(a.get(col));
					String sb = stringVal(b.get(col));
					cmp = sa.compareToIgnoreCase(sb);
				}
				return desc ? -cmp : cmp;
			}
		});
	}

	/**
	 * Slices one page from filtered rows and recalculates serial numbers across pages.
	 */
	public static Map<String, Object> paginateRows(List<Map<String, Object>> filteredRows, int page, int size) {
		int totalFiltered = filteredRows == null ? 0 : filteredRows.size();
		int safeSize = size;
		if (safeSize < 1) {
			safeSize = 10;
		} else if (safeSize > 500) {
			safeSize = 500;
		}

		int totalPages = totalFiltered == 0 ? 1 : (int) Math.ceil((double) totalFiltered / safeSize);
		int safePage = page;
		if (safePage < 1) {
			safePage = 1;
		} else if (safePage > totalPages) {
			safePage = totalPages;
		}

		int startIndex = (safePage - 1) * safeSize;
		int endIndex = startIndex + safeSize;
		if (endIndex > totalFiltered) {
			endIndex = totalFiltered;
		}

		List<Map<String, Object>> pageRows = new ArrayList<Map<String, Object>>();
		for (int i = startIndex; i < endIndex; i++) {
			Map<String, Object> row = new LinkedHashMap<String, Object>(filteredRows.get(i));
			row.put("sno", i + 1);
			pageRows.add(row);
		}

		Map<String, Object> result = new LinkedHashMap<String, Object>();
		result.put("rows", pageRows);
		result.put("filteredRecords", totalFiltered);
		result.put("page", safePage);
		result.put("size", safeSize);
		result.put("totalPages", totalPages);
		result.put("startRecord", totalFiltered == 0 ? 0 : startIndex + 1);
		result.put("endRecord", endIndex);
		return result;
	}

	/**
	 * Generates the quarter-wise Excel workbook (.xlsx) in the exact 8-column sign-off format.
	 */
	public static byte[] buildExcel(String periodLabel, List<Map<String, Object>> rows) throws Exception {
		Workbook workbook = new XSSFWorkbook();
		ByteArrayOutputStream out = new ByteArrayOutputStream();
		try {
			Sheet sheet = workbook.createSheet("Dept Sign Off");

			Font titleFont = workbook.createFont();
			titleFont.setBold(true);
			titleFont.setFontHeightInPoints((short) 13);
			titleFont.setColor(IndexedColors.BLACK.getIndex());

			CellStyle titleStyle = workbook.createCellStyle();
			titleStyle.setFont(titleFont);
			titleStyle.setAlignment(HorizontalAlignment.LEFT);
			titleStyle.setVerticalAlignment(VerticalAlignment.CENTER);

			Font periodFont = workbook.createFont();
			periodFont.setBold(true);
			periodFont.setFontHeightInPoints((short) 10);

			CellStyle periodStyle = workbook.createCellStyle();
			periodStyle.setFont(periodFont);
			periodStyle.setAlignment(HorizontalAlignment.LEFT);

			Font headerFont = workbook.createFont();
			headerFont.setBold(true);
			headerFont.setFontHeightInPoints((short) 10);
			headerFont.setColor(IndexedColors.BLACK.getIndex());

			CellStyle headerStyle = workbook.createCellStyle();
			headerStyle.setFont(headerFont);
			headerStyle.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
			headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
			headerStyle.setAlignment(HorizontalAlignment.CENTER);
			headerStyle.setVerticalAlignment(VerticalAlignment.CENTER);
			headerStyle.setWrapText(true);
			applyBorders(headerStyle);

			CellStyle textStyle = workbook.createCellStyle();
			textStyle.setVerticalAlignment(VerticalAlignment.CENTER);
			textStyle.setWrapText(true);
			applyBorders(textStyle);

			CellStyle centerStyle = workbook.createCellStyle();
			centerStyle.setAlignment(HorizontalAlignment.CENTER);
			centerStyle.setVerticalAlignment(VerticalAlignment.CENTER);
			centerStyle.setWrapText(true);
			applyBorders(centerStyle);

			Row titleRow = sheet.createRow(0);
			titleRow.setHeightInPoints(24);
			Cell titleCell = titleRow.createCell(0);
			titleCell.setCellValue("Department Sign Off Status");
			titleCell.setCellStyle(titleStyle);
			sheet.addMergedRegion(new CellRangeAddress(0, 0, 0, EXPORT_HEADERS.length - 1));

			Row periodRow = sheet.createRow(1);
			periodRow.setHeightInPoints(18);
			Cell periodCell = periodRow.createCell(0);
			periodCell.setCellValue("Period: " + (periodLabel == null ? "" : periodLabel));
			periodCell.setCellStyle(periodStyle);
			sheet.addMergedRegion(new CellRangeAddress(1, 1, 0, EXPORT_HEADERS.length - 1));

			Row headerRow = sheet.createRow(3);
			headerRow.setHeightInPoints(28);
			for (int c = 0; c < EXPORT_HEADERS.length; c++) {
				Cell cell = headerRow.createCell(c);
				cell.setCellValue(EXPORT_HEADERS[c]);
				cell.setCellStyle(headerStyle);
			}

			for (int i = 0; rows != null && i < rows.size(); i++) {
				Map<String, Object> r = rows.get(i);
				Row dataRow = sheet.createRow(4 + i);
				dataRow.setHeightInPoints(22);

				Cell c0 = dataRow.createCell(0);
				c0.setCellValue(i + 1);
				c0.setCellStyle(centerStyle);

				Cell c1 = dataRow.createCell(1);
				c1.setCellValue(stringVal(r.get("department")));
				c1.setCellStyle(textStyle);

				Cell c2 = dataRow.createCell(2);
				c2.setCellValue(stringVal(r.get("tables")));
				c2.setCellStyle(centerStyle);

				Cell c3 = dataRow.createCell(3);
				c3.setCellValue(intVal(r.get("dataPoints")));
				c3.setCellStyle(centerStyle);

				Cell c4 = dataRow.createCell(4);
				c4.setCellValue(stringVal(r.get("makerDisplay")));
				c4.setCellStyle(textStyle);

				Cell c5 = dataRow.createCell(5);
				c5.setCellValue(stringVal(r.get("checkerDisplay")));
				c5.setCellStyle(textStyle);

				Cell c6 = dataRow.createCell(6);
				c6.setCellValue(stringVal(r.get("deptHeadDisplay")));
				c6.setCellStyle(textStyle);

				Cell c7 = dataRow.createCell(7);
				c7.setCellValue(stringVal(r.get("evidence")));
				c7.setCellStyle(centerStyle);
			}

			int[] widths = { 2200, 5500, 4200, 3400, 9500, 9500, 9500, 4400 };
			for (int c = 0; c < widths.length; c++) {
				sheet.setColumnWidth(c, widths[c]);
			}

			workbook.write(out);
			return out.toByteArray();
		} finally {
			try {
				workbook.close();
			} catch (Exception ignored) {
			}
			try {
				out.close();
			} catch (Exception ignored) {
			}
		}
	}

	private static List<String> splitFilterTokens(String raw) {
		List<String> tokens = new ArrayList<String>();
		if (raw == null || raw.trim().isEmpty()) {
			return tokens;
		}
		String[] parts = raw.split("\\|\\|");
		for (int i = 0; i < parts.length; i++) {
			String item = parts[i].trim();
			if (!item.isEmpty()) {
				tokens.add(item);
			}
		}
		return tokens;
	}

	private static boolean matchesTextTokens(String rowVal, List<String> tokens) {
		if (tokens.isEmpty()) {
			return true;
		}
		String cleanRow = rowVal == null ? "" : rowVal.trim();
		for (int i = 0; i < tokens.size(); i++) {
			String tok = tokens.get(i);
			if ("(Blank)".equalsIgnoreCase(tok)) {
				if (cleanRow.isEmpty()) {
					return true;
				}
			} else if (cleanRow.toLowerCase().contains(tok.toLowerCase())) {
				return true;
			}
		}
		return false;
	}

	private static boolean matchesTableTokens(String rowTables, List<String> tokens) {
		if (tokens.isEmpty()) {
			return true;
		}
		String cleanRow = rowTables == null ? "" : rowTables.trim();
		for (int i = 0; i < tokens.size(); i++) {
			String tok = tokens.get(i);
			if ("(Blank)".equalsIgnoreCase(tok)) {
				if (cleanRow.isEmpty() || "-".equals(cleanRow)) {
					return true;
				}
			} else if (cleanRow.equalsIgnoreCase(tok) || containsTableToken(cleanRow, tok)
					|| cleanRow.toLowerCase().contains(tok.toLowerCase())) {
				return true;
			}
		}
		return false;
	}

	private static boolean matchesDataPointTokens(int rowDp, List<String> tokens) {
		if (tokens.isEmpty()) {
			return true;
		}
		for (int i = 0; i < tokens.size(); i++) {
			String tok = tokens.get(i);
			if ("(Blank)".equalsIgnoreCase(tok)) {
				continue;
			}
			if (rowDp == Integer.parseInt(tok)) {
				return true;
			}
		}
		return false;
	}

	private static boolean matchesGlobalSearch(String dept, String tables, int dp, String maker, String checker,
			String deptHead, String evidence, String searchLow) {
		if (dept.toLowerCase().contains(searchLow)) return true;
		if (tables.toLowerCase().contains(searchLow)) return true;
		if (String.valueOf(dp).contains(searchLow)) return true;
		if (maker.toLowerCase().contains(searchLow)) return true;
		if (checker.toLowerCase().contains(searchLow)) return true;
		if (deptHead.toLowerCase().contains(searchLow)) return true;
		if (evidence.toLowerCase().contains(searchLow)) return true;
		return false;
	}

	private static boolean containsTableToken(String tablesCsv, String targetTable) {
		if (tablesCsv == null || tablesCsv.trim().isEmpty()) {
			return false;
		}
		String[] parts = tablesCsv.split(",");
		for (int i = 0; i < parts.length; i++) {
			if (parts[i].trim().equalsIgnoreCase(targetTable)) {
				return true;
			}
		}
		return false;
	}

	private static void applyBorders(CellStyle style) {
		style.setBorderTop(BorderStyle.THIN);
		style.setBorderBottom(BorderStyle.THIN);
		style.setBorderLeft(BorderStyle.THIN);
		style.setBorderRight(BorderStyle.THIN);
	}

	private static String stringVal(Object obj) {
		return obj == null ? "" : String.valueOf(obj);
	}

	private static int intVal(Object obj) {
		if (obj instanceof Number) {
			return ((Number) obj).intValue();
		}
		return 0;
	}
}
