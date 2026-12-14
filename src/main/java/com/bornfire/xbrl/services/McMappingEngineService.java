package com.bornfire.xbrl.services;

import java.math.BigDecimal;
import java.math.RoundingMode;
import java.util.Collections;
import java.util.Date;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import javax.persistence.EntityManager;
import javax.persistence.PersistenceContext;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.stereotype.Service;

import com.bornfire.xbrl.entities.RT_MC_DATA_RECORD_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_DATA_RECORD_REPO;
import com.bornfire.xbrl.entities.RT_MC_MAPPING_RULES_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_MAPPING_RULES_REPO;

@Service
public class McMappingEngineService {

	private static final Logger logger = LoggerFactory.getLogger(McMappingEngineService.class);
	private static final Pattern TOKEN_PATTERN = Pattern.compile("\\{([a-zA-Z0-9_]+):([a-zA-Z0-9_]+)\\}");
	private static final Pattern SAFE_IDENT = Pattern.compile("^[A-Za-z0-9_]+$");

	@PersistenceContext
	private EntityManager entityManager;

	@Autowired
	private RT_MC_MAPPING_RULES_REPO mappingRulesRepo;

	@Autowired
	private RT_MC_TABLE_ALL_Service tableAllService;

	@Autowired
	private RT_MC_DATA_RECORD_REPO dataRecordRepo;

	/**
	 * Evaluates and cascades any DB-configured mapping rules that depend on the saved (formMode, cellName).
	 * Uses a visited set to prevent cycles in chained cross-table formulas.
	 */
	public Map<String, String> cascadeMappings(String changedFormMode, String changedCellName, Date reportDate,
			String timeperiod) {
		if (changedFormMode == null || changedCellName == null || reportDate == null || timeperiod == null) {
			return Collections.emptyMap();
		}

		List<RT_MC_MAPPING_RULES_ENTITY> activeRules;
		try {
			activeRules = mappingRulesRepo.findByActiveFlgOrderByExecOrderAsc("Y");
		} catch (Exception e) {
			logger.warn("Could not load RT_MC_MAPPING_RULES: {}", e.getMessage());
			return Collections.emptyMap();
		}

		if (activeRules == null || activeRules.isEmpty()) {
			return Collections.emptyMap();
		}

		Map<String, String> updatedValues = new LinkedHashMap<>();
		Set<String> visited = new HashSet<>();
		cascadeRecursive(changedFormMode.trim().toLowerCase(), changedCellName.trim().toUpperCase(), reportDate,
				timeperiod.trim(), activeRules, visited, updatedValues);
		return updatedValues;
	}

	/**
	 * Fetches current DB values for all active mapping target cells belonging to the given formMode.
	 */
	public Map<String, String> getTargetCellValuesForFormMode(String formMode, Date reportDate, String timeperiod) {
		if (formMode == null || reportDate == null || timeperiod == null) {
			return Collections.emptyMap();
		}
		List<RT_MC_MAPPING_RULES_ENTITY> rules;
		try {
			rules = mappingRulesRepo.findByTargetFormModeAndActiveFlgOrderByExecOrderAsc(
					formMode.trim().toLowerCase(), "Y");
		} catch (Exception e) {
			logger.warn("Could not load RT_MC_MAPPING_RULES for {}: {}", formMode, e.getMessage());
			return Collections.emptyMap();
		}
		if (rules == null || rules.isEmpty()) {
			return Collections.emptyMap();
		}

		Map<String, String> result = new LinkedHashMap<>();
		for (RT_MC_MAPPING_RULES_ENTITY rule : rules) {
			String cell = rule.getTargetCell() != null ? rule.getTargetCell().trim().toUpperCase() : "";
			if (!cell.isEmpty()) {
				String mode = rule.getTargetFormMode() != null ? rule.getTargetFormMode().trim().toLowerCase()
						: formMode.trim().toLowerCase();
				String val = readCellRawValue(mode, cell, reportDate, timeperiod.trim());
				if (val != null) {
					result.put(cell, val);
				}
			}
		}
		return result;
	}

	private void cascadeRecursive(String changedFormMode, String changedCellName, Date reportDate, String timeperiod,
			List<RT_MC_MAPPING_RULES_ENTITY> activeRules, Set<String> visited, Map<String, String> updatedValues) {

		String triggerToken = ("{" + changedFormMode + ":" + changedCellName + "}").toLowerCase();

		for (RT_MC_MAPPING_RULES_ENTITY rule : activeRules) {
			if (rule.getFormulaExpr() == null || rule.getTargetFormMode() == null || rule.getTargetCell() == null) {
				continue;
			}
			if (!rule.getFormulaExpr().toLowerCase().contains(triggerToken)) {
				continue;
			}

			String targetMode = rule.getTargetFormMode().trim().toLowerCase();
			String targetCell = rule.getTargetCell().trim().toUpperCase();
			String visitKey = targetMode + ":" + targetCell;
			if (!visited.add(visitKey)) {
				continue;
			}

			try {
				int scale = (rule.getRoundScale() != null && rule.getRoundScale() >= 0) ? rule.getRoundScale() : 2;
				BigDecimal evaluated = evaluateFormula(rule.getFormulaExpr(), reportDate, timeperiod, scale);
				String formattedVal = formatDecimal(evaluated, scale);

				persistMappedTarget(targetMode, targetCell, formattedVal, reportDate, timeperiod);
				updatedValues.put(visitKey, formattedVal);

				cascadeRecursive(targetMode, targetCell, reportDate, timeperiod, activeRules, visited, updatedValues);
			} catch (Exception ex) {
				logger.error("Error evaluating mapping rule {} ({}:{}): {}", rule.getRuleId(), targetMode, targetCell,
						ex.getMessage());
			}
		}
	}

	private BigDecimal evaluateFormula(String formulaExpr, Date reportDate, String timeperiod, int scale) {
		Matcher m = TOKEN_PATTERN.matcher(formulaExpr);
		StringBuffer resolved = new StringBuffer();
		while (m.find()) {
			String opFormMode = m.group(1).trim().toLowerCase();
			String opCellName = m.group(2).trim().toUpperCase();
			BigDecimal num = readCellNumericValue(opFormMode, opCellName, reportDate, timeperiod);
			m.appendReplacement(resolved, Matcher.quoteReplacement(num.toPlainString()));
		}
		m.appendTail(resolved);

		return new SafeMathParser(resolved.toString(), scale).parse();
	}

	private BigDecimal readCellNumericValue(String formMode, String cellName, Date reportDate, String timeperiod) {
		String raw = readCellRawValue(formMode, cellName, reportDate, timeperiod);
		if (raw == null) {
			return BigDecimal.ZERO;
		}
		String cleaned = raw.trim().replace(",", "").replace("%", "");
		if (cleaned.isEmpty() || "-".equals(cleaned) || "Not Applicable".equalsIgnoreCase(cleaned)
				|| "Not Available".equalsIgnoreCase(cleaned)) {
			return BigDecimal.ZERO;
		}
		try {
			return new BigDecimal(cleaned);
		} catch (NumberFormatException e) {
			return BigDecimal.ZERO;
		}
	}

	private String readCellRawValue(String formMode, String cellName, Date reportDate, String timeperiod) {
		if (!SAFE_IDENT.matcher(cellName).matches()) {
			return null;
		}
		String mainTable = tableAllService.getMainTableName(formMode, cellName);
		if (mainTable == null || !SAFE_IDENT.matcher(mainTable).matches()) {
			return null;
		}
		try {
			String sql = "SELECT " + cellName + " FROM " + mainTable
					+ " WHERE REPORT_DATE = :reportDate AND BRANCH_CODE = :timeperiod";
			@SuppressWarnings("unchecked")
			List<Object> rows = entityManager.createNativeQuery(sql)
					.setParameter("reportDate", new java.sql.Date(reportDate.getTime()))
					.setParameter("timeperiod", timeperiod).getResultList();
			if (rows != null && !rows.isEmpty() && rows.get(0) != null) {
				return rows.get(0).toString();
			}
		} catch (Exception e) {
			logger.warn("Failed reading {}.{} for mapping: {}", mainTable, cellName, e.getMessage());
		}
		return null;
	}

	private void persistMappedTarget(String targetMode, String targetCell, String newValue, Date reportDate,
			String timeperiod) {
		if (!SAFE_IDENT.matcher(targetCell).matches()) {
			return;
		}
		String mainTable = tableAllService.getMainTableName(targetMode, targetCell);
		if (mainTable == null || !SAFE_IDENT.matcher(mainTable).matches()) {
			return;
		}

		String updateSql = "UPDATE " + mainTable + " SET " + targetCell
				+ " = :val WHERE REPORT_DATE = :reportDate AND BRANCH_CODE = :timeperiod";
		entityManager.createNativeQuery(updateSql).setParameter("val", newValue)
				.setParameter("reportDate", new java.sql.Date(reportDate.getTime()))
				.setParameter("timeperiod", timeperiod).executeUpdate();

		RT_MC_DATA_RECORD_ENTITY record = dataRecordRepo
				.findTopByFormModeAndReportDateAndCellNameAndTimeperiodOrderByIdDesc(targetMode, reportDate, targetCell,
						timeperiod);
		if (record == null) {
			record = new RT_MC_DATA_RECORD_ENTITY();
			synchronized (RT_MC_DATA_RECORD_REPO.class) {
				BigDecimal maxId = dataRecordRepo.findMaxId();
				record.setId((maxId != null ? maxId : BigDecimal.ZERO).add(BigDecimal.ONE));
			}
			record.setFormMode(targetMode);
			record.setReportDate(reportDate);
			record.setCellName(targetCell);
			record.setCellId(targetCell);
			record.setColumnHeader(targetCell);
			record.setRowCol2Value("Total");
			record.setTimeperiod(timeperiod);
		}
		record.setSource("System Auto-Mapping");
		record.setDataValue(newValue);
		record.setModifyFlg("C");
		record.setVerifyFlg(null);
		record.setCroVerifyFlg(null);
		record.setCcoVerifyFlg(null);
		dataRecordRepo.save(record);
	}

	private String formatDecimal(BigDecimal value, int scale) {
		if (value == null || value.compareTo(BigDecimal.ZERO) == 0) {
			return "0";
		}
		BigDecimal scaled = value.setScale(scale, RoundingMode.HALF_UP).stripTrailingZeros();
		if (scaled.scale() < 0) {
			scaled = scaled.setScale(0, RoundingMode.UNNECESSARY);
		}
		return scaled.toPlainString();
	}

	/**
	 * Lightweight recursive-descent arithmetic parser for +, -, *, /, and parentheses using BigDecimal.
	 */
	private static class SafeMathParser {
		private final String str;
		private final int scale;
		private int pos = -1;
		private int ch;

		SafeMathParser(String str, int scale) {
			this.str = str;
			this.scale = Math.max(2, scale + 4);
		}

		void nextChar() {
			ch = (++pos < str.length()) ? str.charAt(pos) : -1;
		}

		boolean eat(int charToEat) {
			while (ch == ' ') {
				nextChar();
			}
			if (ch == charToEat) {
				nextChar();
				return true;
			}
			return false;
		}

		BigDecimal parse() {
			nextChar();
			BigDecimal x = parseExpression();
			if (pos < str.length()) {
				throw new IllegalArgumentException("Unexpected character: " + (char) ch);
			}
			return x;
		}

		BigDecimal parseExpression() {
			BigDecimal x = parseTerm();
			for (;;) {
				if (eat('+')) {
					x = x.add(parseTerm());
				} else if (eat('-')) {
					x = x.subtract(parseTerm());
				} else {
					return x;
				}
			}
		}

		BigDecimal parseTerm() {
			BigDecimal x = parseFactor();
			for (;;) {
				if (eat('*')) {
					x = x.multiply(parseFactor());
				} else if (eat('/')) {
					BigDecimal divisor = parseFactor();
					if (divisor.compareTo(BigDecimal.ZERO) == 0) {
						x = BigDecimal.ZERO;
					} else {
						x = x.divide(divisor, scale, RoundingMode.HALF_UP);
					}
				} else {
					return x;
				}
			}
		}

		BigDecimal parseFactor() {
			if (eat('+')) {
				return parseFactor();
			}
			if (eat('-')) {
				return parseFactor().negate();
			}
			BigDecimal x;
			int startPos = this.pos;
			if (eat('(')) {
				x = parseExpression();
				eat(')');
			} else if ((ch >= '0' && ch <= '9') || ch == '.') {
				while ((ch >= '0' && ch <= '9') || ch == '.') {
					nextChar();
				}
				x = new BigDecimal(str.substring(startPos, this.pos));
			} else {
				throw new IllegalArgumentException("Unexpected token in formula at position " + this.pos);
			}
			return x;
		}
	}
}
