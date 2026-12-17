package com.bornfire.xbrl.services;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertNotNull;
import static org.junit.Assert.assertTrue;

import java.io.ByteArrayInputStream;
import java.math.BigDecimal;
import java.text.ParseException;
import java.text.SimpleDateFormat;
import java.util.Arrays;
import java.util.Date;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.Test;

import com.bornfire.xbrl.entities.RT_MC_DEPARTMENT_SIGNOFF_ENTITY;

public class DeptSignOffHelperTest {

	private RT_MC_DEPARTMENT_SIGNOFF_ENTITY makeEntity(long id, String dept, int dp, String makerName, String makerId,
			String makerTime, String checkerName, String checkerTime, String deptHeadName, String deptHeadTime,
			String evidence) throws Exception {
		SimpleDateFormat sdf = new SimpleDateFormat("dd.MM.yyyy HH:mm");
		RT_MC_DEPARTMENT_SIGNOFF_ENTITY e = new RT_MC_DEPARTMENT_SIGNOFF_ENTITY();
		e.setId(BigDecimal.valueOf(id));
		e.setDepartment(dept);
		e.setTablesName("ALL TABLES");
		e.setDataPoints(dp);
		e.setMakerName(makerName);
		e.setEntryUser(makerId);
		e.setMakerDatetime(sdf.parse(makerTime));
		e.setCheckerName(checkerName);
		e.setCheckerDatetime(sdf.parse(checkerTime));
		e.setDeptHeadName(deptHeadName);
		e.setDeptHeadDatetime(deptHeadTime == null ? null : sdf.parse(deptHeadTime));
		e.setEvidenceUploaded(evidence);
		return e;
	}

	private Map<String, String> deptMap() {
		Map<String, String> m = new LinkedHashMap<String, String>();
		m.put("RETAIL/SME", "2, 4, 7");
		m.put("CFO", "1, 4, 9");
		m.put("HR", "5, 6");
		return m;
	}

	@Test
	public void prepareRowsDeduplicatesAndFormatsFields() throws Exception {
		RT_MC_DEPARTMENT_SIGNOFF_ENTITY oldRetail = makeEntity(1L, "Retail/SME", 10, "Ali", "U1", "10.12.2026 09:00",
				"Sara (C1)", "10.12.2026 10:00", null, null, "N");
		RT_MC_DEPARTMENT_SIGNOFF_ENTITY newRetail = makeEntity(2L, "Retail/SME", 14, "Ali", "U1", "16.12.2026 09:30",
				"Sara (C1)", "16.12.2026 11:45", "Sara (C1)", "16.12.2026 11:45", "Y");
		RT_MC_DEPARTMENT_SIGNOFF_ENTITY cfo = makeEntity(3L, "CFO", 8, "Omar", "U2", "15.12.2026 14:00",
				"Nadia (C2)", "15.12.2026 16:15", null, null, "N");

		List<Map<String, Object>> rows = DeptSignOffHelper.prepareDepartmentRows(
				Arrays.asList(oldRetail, newRetail, cfo), deptMap());

		assertEquals(2, rows.size());
		assertEquals("CFO", rows.get(0).get("department"));
		assertEquals("1, 4, 9", rows.get(0).get("tables"));
		assertEquals("Retail/SME", rows.get(1).get("department"));
		assertEquals("2, 4, 7", rows.get(1).get("tables"));
		assertEquals("Ali (U1) 16.12.2026 09:30", rows.get(1).get("makerDisplay"));
		assertEquals("Sara (C1) 16.12.2026 11:45", rows.get(1).get("checkerDisplay"));
		assertEquals("Sara (C1) 16.12.2026 11:45", rows.get(1).get("deptHeadDisplay"));
		assertEquals("Yes", rows.get(1).get("evidence"));
	}

	@Test
	public void multiColumnFiltersAndDistinctValuesWorkLikeAuditScreen() throws Exception {
		List<Map<String, Object>> all = DeptSignOffHelper.prepareDepartmentRows(Arrays.asList(
				makeEntity(1L, "Retail/SME", 14, "Ali", "U1", "16.12.2026 09:30", "Sara (C1)", "16.12.2026 11:45",
						"Sara (C1)", "16.12.2026 11:45", "Y"),
				makeEntity(2L, "CFO", 8, "Omar", "U2", "15.12.2026 14:00", "Nadia (C2)", "15.12.2026 16:15",
						null, null, "N"),
				makeEntity(3L, "HR", 6, "Lina", "U3", "14.12.2026 08:15", "Zaid (C3)", "14.12.2026 12:00",
						null, null, "Y")),
				deptMap());

		// Multi-select with || preserves commas inside "2, 4, 7" and "1, 4, 9".
		List<Map<String, Object>> byTables = DeptSignOffHelper.filterRows(all, "", "", "2, 4, 7||5, 6", "", "", "", "", "");
		assertEquals(2, byTables.size());

		// Single table token match inside "2, 4, 7" and "1, 4, 9".
		List<Map<String, Object>> byTable4 = DeptSignOffHelper.filterRows(all, "", "", "4", "", "", "", "", "");
		assertEquals(2, byTable4.size());

		// (Blank) matches rows with no Department Head approval.
		List<Map<String, Object>> blankHead = DeptSignOffHelper.filterRows(all, "", "", "", "", "", "", "(Blank)", "");
		assertEquals(2, blankHead.size());

		List<String> distinctHead = DeptSignOffHelper.getDistinctColumnValues(all, "deptHeadDisplay");
		assertTrue(distinctHead.contains("(Blank)"));
		assertTrue(distinctHead.contains("Sara (C1) 16.12.2026 11:45"));
	}

	@Test(expected = ParseException.class)
	public void strictDateRejectsInvalidCalendarDate() throws Exception {
		DeptSignOffHelper.parseStrictDate("31-02-2026", "dd-MM-yyyy", "Report Date");
	}

	@Test(expected = IllegalArgumentException.class)
	public void invalidDataPointsFilterThrowsClearException() throws Exception {
		List<Map<String, Object>> all = DeptSignOffHelper.prepareDepartmentRows(Arrays.asList(
				makeEntity(1L, "Retail/SME", 14, "Ali", "U1", "16.12.2026 09:30", "Sara (C1)", "16.12.2026 11:45",
						null, null, "Y")),
				deptMap());
		DeptSignOffHelper.filterRows(all, "", "", "", "abc", "", "", "", "");
	}

	@Test
	@SuppressWarnings("unchecked")
	public void paginationSlicesRowsAndUpdatesSerialNumbers() throws Exception {
		List<Map<String, Object>> all = DeptSignOffHelper.prepareDepartmentRows(Arrays.asList(
				makeEntity(1L, "CFO", 8, "Omar", "U2", "15.12.2026 14:00", "Nadia (C2)", "15.12.2026 16:15", null, null, "N"),
				makeEntity(2L, "HR", 6, "Lina", "U3", "14.12.2026 08:15", "Zaid (C3)", "14.12.2026 12:00", null, null, "Y"),
				makeEntity(3L, "Retail/SME", 14, "Ali", "U1", "16.12.2026 09:30", "Sara (C1)", "16.12.2026 11:45", null, null, "Y")),
				deptMap());

		Map<String, Object> page2 = DeptSignOffHelper.paginateRows(all, 2, 2);
		assertEquals(Integer.valueOf(2), page2.get("page"));
		assertEquals(Integer.valueOf(2), page2.get("totalPages"));
		assertEquals(Integer.valueOf(3), page2.get("startRecord"));
		assertEquals(Integer.valueOf(3), page2.get("endRecord"));

		List<Map<String, Object>> pageRows = (List<Map<String, Object>>) page2.get("rows");
		assertEquals(1, pageRows.size());
		assertEquals(Integer.valueOf(3), pageRows.get(0).get("sno"));
		assertEquals("Retail/SME", pageRows.get(0).get("department"));
	}

	@Test
	public void excelExportContainsRequestedFormat() throws Exception {
		List<Map<String, Object>> all = DeptSignOffHelper.prepareDepartmentRows(Arrays.asList(
				makeEntity(1L, "Retail/SME", 14, "Ali", "U1", "16.12.2026 09:30", "Sara (C1)", "16.12.2026 11:45",
						"Sara (C1)", "16.12.2026 11:45", "Y")),
				deptMap());
		Date rd = DeptSignOffHelper.parseStrictDate("31-12-2026", "dd-MM-yyyy", "Report Date");
		String periodLabel = DeptSignOffHelper.buildQuarterLabel(rd, "QUARTERLY");

		byte[] excelBytes = DeptSignOffHelper.buildExcel(periodLabel, all);
		assertNotNull(excelBytes);
		XSSFWorkbook wb = new XSSFWorkbook(new ByteArrayInputStream(excelBytes));
		try {
			Sheet sheet = wb.getSheetAt(0);
			Row headerRow = sheet.getRow(3);
			assertEquals("S.No.", headerRow.getCell(0).getStringCellValue());
			assertEquals("Department", headerRow.getCell(1).getStringCellValue());
			assertEquals("Tables", headerRow.getCell(2).getStringCellValue());
			assertEquals("Data points", headerRow.getCell(3).getStringCellValue());
			assertEquals("Evidence uploaded", headerRow.getCell(7).getStringCellValue());

			Row dataRow = sheet.getRow(4);
			assertEquals(1.0, dataRow.getCell(0).getNumericCellValue(), 0.001);
			assertEquals("Retail/SME", dataRow.getCell(1).getStringCellValue());
			assertEquals("2, 4, 7", dataRow.getCell(2).getStringCellValue());
			assertEquals(14.0, dataRow.getCell(3).getNumericCellValue(), 0.001);
			assertEquals("Ali (U1) 16.12.2026 09:30", dataRow.getCell(4).getStringCellValue());
			assertEquals("Sara (C1) 16.12.2026 11:45", dataRow.getCell(5).getStringCellValue());
			assertEquals("Sara (C1) 16.12.2026 11:45", dataRow.getCell(6).getStringCellValue());
			assertEquals("Yes", dataRow.getCell(7).getStringCellValue());
		} finally {
			wb.close();
		}
	}
}
