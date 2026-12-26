package com.bornfire.xbrl.services;

import java.lang.reflect.Field;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.sql.SQLException;
import java.text.SimpleDateFormat;
import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collection;
import java.util.Collections;
import java.util.Date;
import java.util.Deque;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Map;
import java.util.Optional;
import java.util.Set;
import java.util.concurrent.ConcurrentHashMap;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import javax.persistence.EntityManager;
import javax.persistence.PersistenceContext;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.stereotype.Service;
import org.springframework.transaction.annotation.Transactional;

import com.bornfire.xbrl.entities.RT_MC_DATA_RECORD_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_DATA_RECORD_REPO;
import com.bornfire.xbrl.entities.RT_MC_Description_Entity;
import com.bornfire.xbrl.entities.RT_MC_Description_Repo;
import com.bornfire.xbrl.entities.RT_MC_MAPPING_RULES_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_MAPPING_RULES_REPO;
import com.bornfire.xbrl.entities.RT_MC_TABLE1_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_TABLE2_1_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_TABLE2_2_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_TABLE3_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_TABLE4_1_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_TABLE4_2_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_TABLE5_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_TABLE6_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_TABLE7_1_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_TABLE7_2_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_TABLE8_ENTITY;
import com.bornfire.xbrl.entities.RT_MC_TABLE9_ENTITY;

@Service
public class McMappingEngineService {

	private static final Logger logger = LoggerFactory.getLogger(McMappingEngineService.class);
	private static final Pattern TOKEN_PATTERN = Pattern.compile("\\{([a-zA-Z0-9_]+):([a-zA-Z0-9_]+)\\}");
	private static final Pattern SAFE_IDENT = Pattern.compile("^[A-Za-z0-9_]+$");
	private static final Pattern DATA_FIELD_PATTERN = Pattern.compile("^R(\\d+)_(.+)$");

	private static final Map<String, String> FORM_MODE_LABELS;
	static {
		Map<String, String> labels = new LinkedHashMap<>();
		labels.put("bankinformation", "Table 1 - Bank Information");
		labels.put("bankconsumers", "Table 2 - Bank Consumers");
		labels.put("complaints", "Table 3 - Complaints");
		labels.put("retailproducts", "Table 4 - Retail Products");
		labels.put("bankemployee", "Table 5 - Bank Employee");
		labels.put("trainings", "Table 6 - Trainings");
		labels.put("additionalinformation", "Table 7 - Additional Information");
		labels.put("islamicbanking", "Table 8 - Islamic Banking");
		labels.put("conductcultureassessment", "Table 9 - Conduct Culture Assessment");
		FORM_MODE_LABELS = Collections.unmodifiableMap(labels);
	}

	private final Map<String, Set<String>> validColumnCache = new ConcurrentHashMap<>();

	@PersistenceContext
	private EntityManager entityManager;

	@Autowired
	private RT_MC_MAPPING_RULES_REPO mappingRulesRepo;

	@Autowired
	private RT_MC_TABLE_ALL_Service tableAllService;

	@Autowired
	private RT_MC_DATA_RECORD_REPO dataRecordRepo;

	@Autowired
	private RT_MC_Description_Repo descriptionRepo;

	@Autowired
	private AuditService auditService;

	public Map<String, String> getFormModeLabels() {
		return FORM_MODE_LABELS;
	}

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

	/**
	 * Returns all active target cell names grouped by normalized formMode.
	 */
	public Map<String, Set<String>> getActiveTargetCellsByFormMode() {
		List<RT_MC_MAPPING_RULES_ENTITY> activeRules = safeLoadActiveRules();
		if (activeRules.isEmpty()) {
			return Collections.emptyMap();
		}
		Map<String, Set<String>> byMode = new HashMap<>();
		for (RT_MC_MAPPING_RULES_ENTITY r : activeRules) {
			String mode = safeLower(r.getTargetFormMode());
			String cell = safeUpper(r.getTargetCell());
			if (!mode.isEmpty() && !cell.isEmpty()) {
				byMode.computeIfAbsent(mode, k -> new LinkedHashSet<>()).add(cell);
			}
		}
		return byMode;
	}

	/**
	 * Returns all active target cell names for a specific formMode.
	 */
	public Set<String> getActiveTargetCellsForFormMode(String formMode) {
		String mode = safeLower(formMode);
		if (mode.isEmpty()) {
			return Collections.emptySet();
		}
		Map<String, Set<String>> byMode = getActiveTargetCellsByFormMode();
		return byMode.getOrDefault(mode, Collections.emptySet());
	}

	/**
	 * Returns all mapping rules enriched with allocation warnings and downstream dependency indicators.
	 */
	public List<Map<String, Object>> listAllRulesEnriched() {
		List<RT_MC_MAPPING_RULES_ENTITY> rules;
		try {
			rules = mappingRulesRepo.findAllByOrderByExecOrderAscRuleIdAsc();
		} catch (Exception e) {
			logger.warn("Could not load RT_MC_MAPPING_RULES: {}", e.getMessage());
			return Collections.emptyList();
		}
		if (rules == null || rules.isEmpty()) {
			return Collections.emptyList();
		}

		Map<String, Map<String, String>> deptByMode = new HashMap<>();
		List<Map<String, Object>> out = new ArrayList<>();

		for (RT_MC_MAPPING_RULES_ENTITY r : rules) {
			String mode = safeLower(r.getTargetFormMode());
			String cell = safeUpper(r.getTargetCell());
			Map<String, String> deptMap = deptByMode.computeIfAbsent(mode, this::loadDeptAllocationsForFormMode);
			String allocVal = deptMap.getOrDefault(cell, "");

			List<String> downstream = findDirectDownstreamRuleIds(rules, mode, cell, r.getRuleId());

			Map<String, Object> item = new LinkedHashMap<>();
			item.put("ruleId", r.getRuleId());
			item.put("ruleName", r.getRuleName());
			item.put("ruleDesc", r.getRuleDesc());
			item.put("targetFormMode", mode);
			item.put("targetFormLabel", FORM_MODE_LABELS.getOrDefault(mode, mode));
			item.put("targetCell", cell);
			item.put("formulaExpr", r.getFormulaExpr());
			item.put("isPercentage", "Y".equalsIgnoreCase(r.getIsPercentage()) ? "Y" : "N");
			item.put("roundScale", r.getRoundScale() != null ? r.getRoundScale() : 2);
			item.put("execOrder", r.getExecOrder() != null ? r.getExecOrder() : 10);
			item.put("activeFlg", "Y".equalsIgnoreCase(r.getActiveFlg()) ? "Y" : "N");
			item.put("deptAllocation", allocVal);
			item.put("isDeptAllocated", isAllocatedValue(allocVal));
			item.put("downstreamRuleIds", downstream);
			item.put("createdBy", r.getCreatedBy());
			item.put("createdTime", r.getCreatedTime());
			item.put("updatedBy", r.getUpdatedBy());
			item.put("updatedTime", r.getUpdatedTime());
			out.add(item);
		}
		return out;
	}

	/**
	 * Builds the searchable field catalog for a given formMode, combining entity columns,
	 * RT_MC_DESCRIPTION labels, and DEPT row allocations.
	 */
	public List<Map<String, Object>> getFieldCatalog(String formMode) {
		String mode = safeLower(formMode);
		if (!FORM_MODE_LABELS.containsKey(mode)) {
			return Collections.emptyList();
		}

		Map<String, String> descMap = loadDescriptionsForFormMode(mode);
		Map<String, String> deptMap = loadDeptAllocationsForFormMode(mode);
		List<Class<?>> entities = getEntityClassesForFormMode(mode);

		List<Map<String, Object>> catalog = new ArrayList<>();
		Set<String> seen = new LinkedHashSet<>();

		for (Class<?> clazz : entities) {
			for (Field f : clazz.getDeclaredFields()) {
				String col = f.getName().toUpperCase();
				if (!seen.add(col) || !isDataCellColumn(col)) {
					continue;
				}
				Matcher m = DATA_FIELD_PATTERN.matcher(col);
				String rowCode = m.matches() ? ("R" + m.group(1)) : "";
				String colSuffix = m.matches() ? m.group(2) : col;

				String label = descMap.get(col);
				if (label == null || label.isEmpty()) {
					label = descMap.get(colSuffix);
				}
				if (label == null) {
					label = "";
				}

				String alloc = deptMap.getOrDefault(col, "");
				boolean isTotalRow = isSummaryRow(mode, rowCode);

				Map<String, Object> entry = new LinkedHashMap<>();
				entry.put("cellName", col);
				entry.put("rowCode", rowCode);
				entry.put("columnSuffix", colSuffix);
				entry.put("label", label);
				entry.put("isTotalRow", isTotalRow);
				entry.put("deptAllocation", alloc);
				entry.put("isDeptAllocated", isAllocatedValue(alloc));
				entry.put("isNotApplicable", isNotApplicableValue(alloc));
				catalog.add(entry);
			}
		}
		return catalog;
	}

	/**
	 * Returns allocation, conflict, and cascade metadata for a selected Target Cell.
	 */
	public Map<String, Object> getTargetCellInfo(String formMode, String cellName, String excludeRuleId) {
		String mode = safeLower(formMode);
		String cell = safeUpper(cellName);

		Map<String, Object> info = new LinkedHashMap<>();
		info.put("formMode", mode);
		info.put("cellName", cell);

		boolean valid = isValidField(mode, cell);
		info.put("valid", valid);
		if (!valid) {
			return info;
		}

		Map<String, String> deptMap = loadDeptAllocationsForFormMode(mode);
		String alloc = deptMap.getOrDefault(cell, "");
		info.put("deptAllocation", alloc);
		info.put("isDeptAllocated", isAllocatedValue(alloc));
		info.put("isNotApplicable", isNotApplicableValue(alloc));

		Map<String, String> descMap = loadDescriptionsForFormMode(mode);
		String suffix = cell.replaceFirst("^R\\d+_", "");
		String label = descMap.getOrDefault(cell, descMap.getOrDefault(suffix, ""));
		info.put("label", label);

		List<RT_MC_MAPPING_RULES_ENTITY> allRules = safeLoadAllRules();
		String activeConflictRuleId = null;
		for (RT_MC_MAPPING_RULES_ENTITY r : allRules) {
			if (!"Y".equalsIgnoreCase(r.getActiveFlg())) {
				continue;
			}
			if (excludeRuleId != null && excludeRuleId.equalsIgnoreCase(r.getRuleId())) {
				continue;
			}
			if (mode.equalsIgnoreCase(safeLower(r.getTargetFormMode()))
					&& cell.equalsIgnoreCase(safeUpper(r.getTargetCell()))) {
				activeConflictRuleId = r.getRuleId();
				break;
			}
		}
		info.put("existingActiveRuleId", activeConflictRuleId);
		info.put("downstreamRuleIds", findDirectDownstreamRuleIds(allRules, mode, cell, excludeRuleId));
		return info;
	}

	/**
	 * Simulates a candidate formula against live DB data without modifying any table.
	 */
	@Transactional(readOnly = true)
	public Map<String, Object> dryRunFormula(String ruleId, String targetFormMode, String targetCell,
			String formulaExpr, Integer roundScale, Date reportDate, String timeperiod) {
		Map<String, Object> response = new LinkedHashMap<>();
		String mode = safeLower(targetFormMode);
		String cell = safeUpper(targetCell);
		int scale = normalizeScale(roundScale);

		try {
			validateFormulaSyntaxAndTokens(formulaExpr);
			if (!mode.isEmpty() && !cell.isEmpty()) {
				validateTargetAndCycles(ruleId, mode, cell, formulaExpr, true);
			}

			List<Map<String, Object>> operandValues = new ArrayList<>();
			Matcher m = TOKEN_PATTERN.matcher(formulaExpr);
			StringBuffer resolved = new StringBuffer();

			while (m.find()) {
				String opMode = safeLower(m.group(1));
				String opCell = safeUpper(m.group(2));
				String raw = (reportDate != null && timeperiod != null)
						? readCellRawValue(opMode, opCell, reportDate, timeperiod.trim())
						: null;
				BigDecimal num = parseNumericValue(raw);

				Map<String, Object> opInfo = new LinkedHashMap<>();
				opInfo.put("token", "{" + opMode + ":" + opCell + "}");
				opInfo.put("formMode", opMode);
				opInfo.put("formLabel", FORM_MODE_LABELS.getOrDefault(opMode, opMode));
				opInfo.put("cellName", opCell);
				opInfo.put("rawValue", raw != null ? raw : "");
				opInfo.put("numericValue", num.toPlainString());
				operandValues.add(opInfo);

				String replacement = num.signum() < 0 ? "(" + num.toPlainString() + ")" : num.toPlainString();
				m.appendReplacement(resolved, Matcher.quoteReplacement(replacement));
			}
			m.appendTail(resolved);

			BigDecimal evaluated = new SafeMathParser(resolved.toString(), scale).parse();
			String formattedResult = formatDecimal(evaluated, scale);

			response.put("valid", true);
			response.put("result", formattedResult);
			response.put("operands", operandValues);

			if (!mode.isEmpty() && !cell.isEmpty() && reportDate != null && timeperiod != null) {
				response.put("downstreamPreview", simulateDownstreamPreview(mode, cell, formattedResult, reportDate,
						timeperiod.trim(), ruleId));
			} else {
				response.put("downstreamPreview", Collections.emptyList());
			}
		} catch (Exception e) {
			response.put("valid", false);
			response.put("error", e.getMessage());
		}
		return response;
	}

	/**
	 * Validates and saves (create or update) a mapping rule, logging an audit entry.
	 */
	@Transactional
	public Map<String, Object> saveRule(Map<String, Object> payload, String userId) {
		String requestedId = trimToEmpty(asString(payload.get("ruleId")));
		String targetMode = safeLower(asString(payload.get("targetFormMode")));
		String targetCell = safeUpper(asString(payload.get("targetCell")));
		String formulaExpr = trimToEmpty(asString(payload.get("formulaExpr")));
		String isPercentage = "Y".equalsIgnoreCase(trimToEmpty(asString(payload.get("isPercentage")))) ? "Y" : "N";
		Integer roundScale = normalizeScale(asInteger(payload.get("roundScale"), 2));
		Integer execOrder = asInteger(payload.get("execOrder"), null);
		String activeFlg = "N".equalsIgnoreCase(trimToEmpty(asString(payload.get("activeFlg")))) ? "N" : "Y";
		String ruleName = trimToEmpty(asString(payload.get("ruleName")));
		String ruleDesc = trimToEmpty(asString(payload.get("ruleDesc")));

		validateTargetAndCycles(requestedId.isEmpty() ? null : requestedId, targetMode, targetCell, formulaExpr,
				"Y".equals(activeFlg));

		RT_MC_MAPPING_RULES_ENTITY entity;
		boolean isNew = requestedId.isEmpty();
		Date now = new Date();
		String actor = (userId != null && !userId.trim().isEmpty()) ? userId.trim() : "SYSTEM";

		if (!isNew) {
			Optional<RT_MC_MAPPING_RULES_ENTITY> existingOpt = mappingRulesRepo.findById(requestedId);
			if (existingOpt.isPresent()) {
				entity = existingOpt.get();
			} else {
				entity = new RT_MC_MAPPING_RULES_ENTITY();
				entity.setRuleId(requestedId);
				entity.setCreatedBy(actor);
				entity.setCreatedTime(now);
				isNew = true;
			}
		} else {
			entity = new RT_MC_MAPPING_RULES_ENTITY();
			entity.setRuleId(generateNextRuleId());
			entity.setCreatedBy(actor);
			entity.setCreatedTime(now);
		}

		if (execOrder == null) {
			execOrder = suggestNextExecOrder();
		}

		entity.setTargetFormMode(targetMode);
		entity.setTargetCell(targetCell);
		entity.setFormulaExpr(formulaExpr);
		entity.setIsPercentage(isPercentage);
		entity.setRoundScale(roundScale);
		entity.setExecOrder(execOrder);
		entity.setActiveFlg(activeFlg);
		entity.setRuleName(ruleName.isEmpty() ? (targetMode + ":" + targetCell) : truncate(ruleName, 120));
		entity.setRuleDesc(truncate(ruleDesc, 300));
		entity.setUpdatedBy(actor);
		entity.setUpdatedTime(now);

		RT_MC_MAPPING_RULES_ENTITY saved = mappingRulesRepo.save(entity);

		auditMappingRuleAction(isNew ? "ADD MAPPING RULE" : "MODIFY MAPPING RULE", saved,
				"Saved formula for " + targetMode + ":" + targetCell + " = " + formulaExpr);

		Map<String, Object> out = new LinkedHashMap<>();
		out.put("status", "OK");
		out.put("ruleId", saved.getRuleId());
		out.put("message", "Mapping rule " + saved.getRuleId() + " saved successfully.");
		return out;
	}

	/**
	 * Enables or disables an existing mapping rule after validating conflict/cycle constraints on enable.
	 */
	@Transactional
	public Map<String, Object> toggleRule(String ruleId, String activeFlg, String userId) {
		RT_MC_MAPPING_RULES_ENTITY entity = mappingRulesRepo.findById(ruleId)
				.orElseThrow(() -> new IllegalArgumentException("Mapping rule not found: " + ruleId));

		String targetFlg = "Y".equalsIgnoreCase(trimToEmpty(activeFlg)) ? "Y" : "N";
		if ("Y".equals(targetFlg)) {
			validateTargetAndCycles(entity.getRuleId(), safeLower(entity.getTargetFormMode()),
					safeUpper(entity.getTargetCell()), entity.getFormulaExpr(), true);
		}

		entity.setActiveFlg(targetFlg);
		entity.setUpdatedBy((userId != null && !userId.trim().isEmpty()) ? userId.trim() : "SYSTEM");
		entity.setUpdatedTime(new Date());
		mappingRulesRepo.save(entity);

		auditMappingRuleAction("Y".equals(targetFlg) ? "ENABLE MAPPING RULE" : "DISABLE MAPPING RULE", entity,
				"Rule " + ruleId + " activeFlg set to " + targetFlg);

		Map<String, Object> out = new LinkedHashMap<>();
		out.put("status", "OK");
		out.put("ruleId", ruleId);
		out.put("activeFlg", targetFlg);
		return out;
	}

	/**
	 * Deletes a mapping rule if no active downstream rule depends on its target cell.
	 */
	@Transactional
	public Map<String, Object> deleteRule(String ruleId, String userId) {
		RT_MC_MAPPING_RULES_ENTITY entity = mappingRulesRepo.findById(ruleId)
				.orElseThrow(() -> new IllegalArgumentException("Mapping rule not found: " + ruleId));

		List<RT_MC_MAPPING_RULES_ENTITY> allRules = safeLoadAllRules();
		List<String> activeDependents = new ArrayList<>();
		String token = ("{" + safeLower(entity.getTargetFormMode()) + ":" + safeUpper(entity.getTargetCell()) + "}")
				.toLowerCase();
		for (RT_MC_MAPPING_RULES_ENTITY other : allRules) {
			if (other.getRuleId().equalsIgnoreCase(ruleId) || !"Y".equalsIgnoreCase(other.getActiveFlg())) {
				continue;
			}
			if (other.getFormulaExpr() != null && other.getFormulaExpr().toLowerCase().contains(token)) {
				activeDependents.add(other.getRuleId());
			}
		}
		if (!activeDependents.isEmpty()) {
			throw new IllegalStateException("Cannot delete " + ruleId + " because active rule(s) "
					+ String.join(", ", activeDependents) + " depend on " + entity.getTargetFormMode() + ":"
					+ entity.getTargetCell() + ". Deactivate or update those rule(s) first.");
		}

		mappingRulesRepo.delete(entity);
		auditMappingRuleAction("DELETE MAPPING RULE", entity,
				"Deleted mapping rule " + ruleId + " (" + entity.getTargetFormMode() + ":" + entity.getTargetCell() + ")");

		Map<String, Object> out = new LinkedHashMap<>();
		out.put("status", "OK");
		out.put("message", "Mapping rule " + ruleId + " deleted.");
		return out;
	}

	/**
	 * Evaluates and persists a single rule (plus any downstream cascade) for a selected period.
	 */
	@Transactional
	public Map<String, Object> applyRuleForPeriod(String ruleId, Date reportDate, String timeperiod, String userId) {
		if (reportDate == null || timeperiod == null || timeperiod.trim().isEmpty()) {
			throw new IllegalArgumentException("Report Date and Timeperiod are required.");
		}
		RT_MC_MAPPING_RULES_ENTITY rule = mappingRulesRepo.findById(ruleId)
				.orElseThrow(() -> new IllegalArgumentException("Mapping rule not found: " + ruleId));

		String targetMode = safeLower(rule.getTargetFormMode());
		String targetCell = safeUpper(rule.getTargetCell());
		int scale = normalizeScale(rule.getRoundScale());
		String cleanPeriod = timeperiod.trim();

		BigDecimal evaluated = evaluateFormula(rule.getFormulaExpr(), reportDate, cleanPeriod, scale);
		String formattedVal = formatDecimal(evaluated, scale);
		persistMappedTarget(targetMode, targetCell, formattedVal, reportDate, cleanPeriod);

		Map<String, String> cascaded = new LinkedHashMap<>();
		cascaded.put(targetMode + ":" + targetCell, formattedVal);

		List<RT_MC_MAPPING_RULES_ENTITY> activeRules = safeLoadActiveRules();
		if (!activeRules.isEmpty()) {
			Set<String> visited = new HashSet<>();
			visited.add(targetMode + ":" + targetCell);
			cascadeRecursive(targetMode, targetCell, reportDate, cleanPeriod, activeRules, visited, cascaded);
		}

		auditMappingRuleAction("APPLY MAPPING RULE", rule,
				"Applied rule " + ruleId + " for " + new SimpleDateFormat("dd-MM-yyyy").format(reportDate)
						+ " (" + cleanPeriod + ") => " + formattedVal);

		Map<String, Object> out = new LinkedHashMap<>();
		out.put("status", "OK");
		out.put("ruleId", ruleId);
		out.put("value", formattedVal);
		out.put("cascadedUpdates", cascaded);
		return out;
	}

	private void validateTargetAndCycles(String currentRuleId, String targetMode, String targetCell,
			String formulaExpr, boolean active) {
		if (!FORM_MODE_LABELS.containsKey(targetMode)) {
			throw new IllegalArgumentException("Invalid Target Table: " + targetMode);
		}
		if (!SAFE_IDENT.matcher(targetCell).matches() || !isValidField(targetMode, targetCell)) {
			throw new IllegalArgumentException("Invalid Target Cell '" + targetCell + "' for table " + targetMode);
		}

		List<String> operandKeys = validateFormulaSyntaxAndTokens(formulaExpr);
		String targetKey = targetMode + ":" + targetCell;

		for (String opKey : operandKeys) {
			if (targetKey.equalsIgnoreCase(opKey)) {
				throw new IllegalArgumentException(
						"Self-referencing formula is not allowed: " + targetKey + " cannot reference itself.");
			}
		}

		List<RT_MC_MAPPING_RULES_ENTITY> allRules = safeLoadAllRules();

		if (active) {
			for (RT_MC_MAPPING_RULES_ENTITY existing : allRules) {
				if (!"Y".equalsIgnoreCase(existing.getActiveFlg())) {
					continue;
				}
				if (currentRuleId != null && currentRuleId.equalsIgnoreCase(existing.getRuleId())) {
					continue;
				}
				String exKey = safeLower(existing.getTargetFormMode()) + ":" + safeUpper(existing.getTargetCell());
				if (targetKey.equalsIgnoreCase(exKey)) {
					throw new IllegalArgumentException("Target cell " + targetKey + " is already mapped by active rule "
							+ existing.getRuleId() + ". Edit or deactivate " + existing.getRuleId() + " first.");
				}
			}

			Map<String, Set<String>> graph = new HashMap<>();
			for (RT_MC_MAPPING_RULES_ENTITY existing : allRules) {
				if (!"Y".equalsIgnoreCase(existing.getActiveFlg())) {
					continue;
				}
				if (currentRuleId != null && currentRuleId.equalsIgnoreCase(existing.getRuleId())) {
					continue;
				}
				String node = safeLower(existing.getTargetFormMode()) + ":" + safeUpper(existing.getTargetCell());
				graph.put(node, new LinkedHashSet<>(extractTokens(existing.getFormulaExpr())));
			}
			graph.put(targetKey, new LinkedHashSet<>(operandKeys));

			List<String> cyclePath = findCyclePath(targetKey, graph);
			if (cyclePath != null) {
				throw new IllegalArgumentException("Circular dependency detected: " + String.join(" -> ", cyclePath));
			}
		}
	}

	private List<String> validateFormulaSyntaxAndTokens(String formulaExpr) {
		if (formulaExpr == null || formulaExpr.trim().isEmpty()) {
			throw new IllegalArgumentException("Formula expression cannot be empty.");
		}
		Matcher m = TOKEN_PATTERN.matcher(formulaExpr);
		List<String> keys = new ArrayList<>();
		StringBuffer dummy = new StringBuffer();

		while (m.find()) {
			String opMode = safeLower(m.group(1));
			String opCell = safeUpper(m.group(2));
			if (!FORM_MODE_LABELS.containsKey(opMode)) {
				throw new IllegalArgumentException("Unknown source table '" + opMode + "' in formula.");
			}
			if (!SAFE_IDENT.matcher(opCell).matches() || !isValidField(opMode, opCell)) {
				throw new IllegalArgumentException(
						"Invalid source cell '" + opCell + "' for table '" + opMode + "'.");
			}
			keys.add(opMode + ":" + opCell);
			m.appendReplacement(dummy, "1");
		}
		m.appendTail(dummy);

		if (keys.isEmpty()) {
			throw new IllegalArgumentException("Formula must reference at least one {table:CELL} operand.");
		}

		try {
			new SafeMathParser(dummy.toString(), 4).parse();
		} catch (Exception e) {
			throw new IllegalArgumentException("Invalid formula syntax: " + e.getMessage());
		}
		return keys;
	}

	private List<String> findCyclePath(String startNode, Map<String, Set<String>> graph) {
		Deque<String> stack = new ArrayDeque<>();
		Set<String> visiting = new HashSet<>();
		Set<String> visited = new HashSet<>();
		return dfsCycle(startNode, startNode, graph, visiting, visited, stack);
	}

	private List<String> dfsCycle(String current, String origin, Map<String, Set<String>> graph, Set<String> visiting,
			Set<String> visited, Deque<String> path) {
		visiting.add(current);
		path.addLast(current);

		Set<String> deps = graph.getOrDefault(current, Collections.emptySet());
		for (String next : deps) {
			if (next.equalsIgnoreCase(origin)) {
				List<String> cycle = new ArrayList<>(path);
				cycle.add(origin);
				return cycle;
			}
			if (!visited.contains(next) && !visiting.contains(next) && graph.containsKey(next)) {
				List<String> found = dfsCycle(next, origin, graph, visiting, visited, path);
				if (found != null) {
					return found;
				}
			}
		}

		path.removeLast();
		visiting.remove(current);
		visited.add(current);
		return null;
	}

	private List<Map<String, Object>> simulateDownstreamPreview(String changedMode, String changedCell,
			String simulatedVal, Date reportDate, String timeperiod, String excludeRuleId) {
		List<RT_MC_MAPPING_RULES_ENTITY> activeRules = safeLoadActiveRules();
		if (activeRules.isEmpty()) {
			return Collections.emptyList();
		}

		Map<String, String> overrides = new HashMap<>();
		overrides.put(changedMode + ":" + changedCell, simulatedVal);

		List<Map<String, Object>> preview = new ArrayList<>();
		Set<String> visited = new HashSet<>();
		visited.add(changedMode + ":" + changedCell);

		simulateCascadeRecursive(changedMode, changedCell, reportDate, timeperiod, activeRules, overrides, visited,
				preview, excludeRuleId);
		return preview;
	}

	private void simulateCascadeRecursive(String changedMode, String changedCell, Date reportDate, String timeperiod,
			List<RT_MC_MAPPING_RULES_ENTITY> activeRules, Map<String, String> overrides, Set<String> visited,
			List<Map<String, Object>> preview, String excludeRuleId) {
		String triggerToken = ("{" + changedMode + ":" + changedCell + "}").toLowerCase();

		for (RT_MC_MAPPING_RULES_ENTITY rule : activeRules) {
			if (excludeRuleId != null && excludeRuleId.equalsIgnoreCase(rule.getRuleId())) {
				continue;
			}
			if (rule.getFormulaExpr() == null || !rule.getFormulaExpr().toLowerCase().contains(triggerToken)) {
				continue;
			}
			String tMode = safeLower(rule.getTargetFormMode());
			String tCell = safeUpper(rule.getTargetCell());
			String visitKey = tMode + ":" + tCell;
			if (!visited.add(visitKey)) {
				continue;
			}

			int scale = normalizeScale(rule.getRoundScale());
			Matcher m = TOKEN_PATTERN.matcher(rule.getFormulaExpr());
			StringBuffer resolved = new StringBuffer();
			while (m.find()) {
				String opKey = safeLower(m.group(1)) + ":" + safeUpper(m.group(2));
				BigDecimal val = overrides.containsKey(opKey) ? parseNumericValue(overrides.get(opKey))
						: readCellNumericValue(safeLower(m.group(1)), safeUpper(m.group(2)), reportDate, timeperiod);
				String rep = val.signum() < 0 ? "(" + val.toPlainString() + ")" : val.toPlainString();
				m.appendReplacement(resolved, Matcher.quoteReplacement(rep));
			}
			m.appendTail(resolved);

			String computed = formatDecimal(new SafeMathParser(resolved.toString(), scale).parse(), scale);
			overrides.put(visitKey, computed);

			Map<String, Object> step = new LinkedHashMap<>();
			step.put("ruleId", rule.getRuleId());
			step.put("targetFormMode", tMode);
			step.put("targetCell", tCell);
			step.put("simulatedValue", computed);
			preview.add(step);

			simulateCascadeRecursive(tMode, tCell, reportDate, timeperiod, activeRules, overrides, visited, preview,
					excludeRuleId);
		}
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
				int scale = normalizeScale(rule.getRoundScale());
				BigDecimal evaluated = evaluateFormula(rule.getFormulaExpr(), reportDate, timeperiod, scale);
				String formattedVal = formatDecimal(evaluated, scale);

				persistMappedTarget(targetMode, targetCell, formattedVal, reportDate, timeperiod);
				updatedValues.put(visitKey, formattedVal);

				cascadeRecursive(targetMode, targetCell, reportDate, timeperiod, activeRules, visited, updatedValues);
			} catch (Exception ex) {
				if (isDuplicateRecord(ex)) {
					throw ex; // the transaction can no longer be saved; the user has to try again
				}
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
			String replacement = num.signum() < 0 ? "(" + num.toPlainString() + ")" : num.toPlainString();
			m.appendReplacement(resolved, Matcher.quoteReplacement(replacement));
		}
		m.appendTail(resolved);

		return new SafeMathParser(resolved.toString(), scale).parse();
	}

	private BigDecimal readCellNumericValue(String formMode, String cellName, Date reportDate, String timeperiod) {
		return parseNumericValue(readCellRawValue(formMode, cellName, reportDate, timeperiod));
	}

	private BigDecimal parseNumericValue(String raw) {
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

	/**
	 * Recalculates every active mapping rule and the given auto-calculated totals from the values currently in the DB.
	 * Totals and mapped cells can feed each other, so it repeats until nothing changes. Only values that really changed
	 * are saved. A value signed off by both CRO and CCO is not changed here; it is reported under "signedOff".
	 *
	 * @param totals one entry per total cell: "cell", "op" (SUM, MAX, ...) and "children" (the cells above it)
	 */
	@Transactional
	public Map<String, Object> recalculateTable(String formMode, List<Map<String, Object>> totals, Date reportDate,
			String timeperiod) {
		String mode = safeLower(formMode);
		String period = trimToEmpty(timeperiod);
		if (!FORM_MODE_LABELS.containsKey(mode) || reportDate == null || period.isEmpty()) {
			throw new IllegalArgumentException("Table, Report Date and Timeperiod are required.");
		}

		List<RT_MC_MAPPING_RULES_ENTITY> rules = safeLoadActiveRules();
		Set<String> mappedTargets = new HashSet<>();
		Set<String> needed = new LinkedHashSet<>();
		for (RT_MC_MAPPING_RULES_ENTITY rule : rules) {
			String key = safeLower(rule.getTargetFormMode()) + ":" + safeUpper(rule.getTargetCell());
			mappedTargets.add(key);
			needed.add(key);
			needed.addAll(extractTokens(rule.getFormulaExpr()));
		}

		Map<String, String> totalOps = new LinkedHashMap<>();
		Map<String, List<String>> totalChildren = new LinkedHashMap<>();
		if (totals != null) {
			for (Map<String, Object> t : totals) {
				String cell = safeUpper(asString(t.get("cell")));
				if (!isValidField(mode, cell) || !isSummaryRow(mode, cell.substring(0, cell.indexOf('_')))
						|| mappedTargets.contains(mode + ":" + cell) || !(t.get("children") instanceof List)) {
					continue;
				}
				List<String> children = new ArrayList<>();
				for (Object c : (List<?>) t.get("children")) {
					String child = safeUpper(asString(c));
					if (isValidField(mode, child) && !child.equals(cell)) {
						children.add(mode + ":" + child);
					}
				}
				if (!children.isEmpty()) {
					totalOps.put(cell, safeUpper(asString(t.get("op"))));
					totalChildren.put(cell, children);
					needed.add(mode + ":" + cell);
					needed.addAll(children);
				}
			}
		}

		Map<String, String> values = loadCellValues(needed, reportDate, period);
		Map<String, String> savedRecords = new HashMap<>();
		Set<String> signedOff = new HashSet<>();
		Set<String> skipped = new LinkedHashSet<>();
		Set<String> modes = new LinkedHashSet<>();
		modes.add(mode);
		for (String key : mappedTargets) {
			modes.add(key.substring(0, key.indexOf(':')));
		}
		for (String m : modes) {
			loadSavedRecordValues(m, reportDate, period, savedRecords, signedOff);
		}

		Map<String, String> updated = new LinkedHashMap<>();
		Set<String> failedRules = new LinkedHashSet<>();
		boolean changed = true;
		for (int pass = 0; changed; pass++) {
			if (pass >= 20) {
				// rolls everything back
				throw new IllegalArgumentException(
						"The formulas and totals depend on each other in a loop. Please check the formula mappings.");
			}
			changed = false;

			for (RT_MC_MAPPING_RULES_ENTITY rule : rules) {
				String targetMode = safeLower(rule.getTargetFormMode());
				String targetCell = safeUpper(rule.getTargetCell());
				String key = targetMode + ":" + targetCell;
				if (!values.containsKey(key)) {
					continue; // this table has no data for the period
				}
				boolean anyInput = false;
				for (String token : extractTokens(rule.getFormulaExpr())) {
					anyInput = anyInput || !trimToEmpty(values.get(token)).isEmpty();
				}
				if (!anyInput && trimToEmpty(values.get(key)).isEmpty()) {
					continue; // nothing entered yet
				}
				String newValue;
				try {
					int scale = normalizeScale(rule.getRoundScale());
					newValue = formatDecimal(evaluateWithValues(rule.getFormulaExpr(), values, scale), scale);
				} catch (Exception ex) {
					logger.warn("Recalculate: rule {} failed: {}", rule.getRuleId(), ex.getMessage());
					failedRules.add(rule.getRuleId());
					continue;
				}
				if (needsSave(key, newValue, values, savedRecords)) {
					if (signedOff.contains(key)) {
						skipped.add(key);
						continue;
					}
					persistMappedTarget(targetMode, targetCell, newValue, reportDate, period);
					values.put(key, newValue);
					savedRecords.put(key, newValue);
					updated.put(key, newValue);
					changed = true;
				}
			}

			for (Map.Entry<String, List<String>> e : totalChildren.entrySet()) {
				String key = mode + ":" + e.getKey();
				if (!values.containsKey(key)) {
					continue;
				}
				List<String> childValues = new ArrayList<>();
				for (String child : e.getValue()) {
					childValues.add(values.get(child));
				}
				String newValue = calculateTotal(totalOps.get(e.getKey()), childValues);
				if (newValue != null && needsSave(key, newValue, values, savedRecords)) {
					if (signedOff.contains(key)) {
						skipped.add(key);
						continue;
					}
					persistCalculatedCell(mode, e.getKey(), newValue, reportDate, period, "System Auto-Calculation");
					values.put(key, newValue);
					savedRecords.put(key, newValue);
					updated.put(key, newValue);
					changed = true;
				}
			}
		}

		Map<String, Object> out = new LinkedHashMap<>();
		out.put("updated", updated);
		out.put("failedRules", failedRules);
		out.put("signedOff", skipped);
		return out;
	}

	/** Current DB values by "mode:CELL". Cells of a table that has no row for the period are left out. */
	private Map<String, String> loadCellValues(Set<String> keys, Date reportDate, String timeperiod) {
		Map<String, List<String>> keysByTable = new LinkedHashMap<>();
		for (String key : keys) {
			String mode = key.substring(0, key.indexOf(':'));
			String cell = key.substring(key.indexOf(':') + 1);
			if (isValidField(mode, cell)) {
				keysByTable.computeIfAbsent(tableAllService.getMainTableName(mode, cell), k -> new ArrayList<>()).add(key);
			}
		}
		Map<String, String> values = new HashMap<>();
		for (Map.Entry<String, List<String>> e : keysByTable.entrySet()) {
			List<String> tableKeys = e.getValue();
			for (int from = 0; from < tableKeys.size(); from += 400) {
				List<String> part = tableKeys.subList(from, Math.min(from + 400, tableKeys.size()));
				StringBuilder sql = new StringBuilder("SELECT BRANCH_CODE");
				for (String key : part) {
					sql.append(", ").append(key.substring(key.indexOf(':') + 1));
				}
				sql.append(" FROM ").append(e.getKey())
						.append(" WHERE REPORT_DATE = :reportDate AND BRANCH_CODE = :timeperiod");
				List<?> rows = entityManager.createNativeQuery(sql.toString())
						.setParameter("reportDate", new java.sql.Date(reportDate.getTime()))
						.setParameter("timeperiod", timeperiod).getResultList();
				if (rows.isEmpty()) {
					break;
				}
				Object[] row = (Object[]) rows.get(0);
				for (int i = 0; i < part.size(); i++) {
					values.put(part.get(i), row[i + 1] == null ? "" : row[i + 1].toString());
				}
			}
		}
		return values;
	}

	/** Latest RT_MC_DATA_RECORD entry of each cell by "mode:CELL": its value, and whether both CRO and CCO verified it. */
	private void loadSavedRecordValues(String mode, Date reportDate, String timeperiod, Map<String, String> into,
			Set<String> signedOff) {
		List<?> rows = entityManager
				.createQuery("SELECT r.cellName, r.dataValue, r.croVerifyFlg, r.ccoVerifyFlg"
						+ " FROM RT_MC_DATA_RECORD_ENTITY r WHERE r.formMode = :formMode"
						+ " AND r.reportDate = :reportDate AND r.timeperiod = :timeperiod ORDER BY r.id")
				.setParameter("formMode", mode).setParameter("reportDate", reportDate)
				.setParameter("timeperiod", timeperiod).getResultList();
		for (Object o : rows) {
			Object[] row = (Object[]) o;
			if (row[0] != null) {
				String key = mode + ":" + safeUpper(row[0].toString());
				into.put(key, row[1] == null ? "" : row[1].toString());
				if ("Y".equals(row[2]) && "Y".equals(row[3])) {
					signedOff.add(key);
				} else {
					signedOff.remove(key);
				}
			}
		}
	}

	private boolean needsSave(String key, String newValue, Map<String, String> values, Map<String, String> savedRecords) {
		return !savedRecords.containsKey(key) || !isSameValue(values.get(key), newValue)
				|| !isSameValue(savedRecords.get(key), newValue);
	}

	/** "1,200.00" and "1200" are the same value; "5%" and "5" are not. */
	private boolean isSameValue(String a, String b) {
		String x = trimToEmpty(a);
		String y = trimToEmpty(b);
		if (x.equalsIgnoreCase(y)) {
			return true;
		}
		if (x.contains("%") != y.contains("%")) {
			return false;
		}
		try {
			return new BigDecimal(x.replace(",", "").replace("%", "").trim())
					.compareTo(new BigDecimal(y.replace(",", "").replace("%", "").trim())) == 0;
		} catch (NumberFormatException e) {
			return false;
		}
	}

	private BigDecimal evaluateWithValues(String formulaExpr, Map<String, String> values, int scale) {
		Matcher m = TOKEN_PATTERN.matcher(formulaExpr);
		StringBuffer resolved = new StringBuffer();
		while (m.find()) {
			BigDecimal num = parseNumericValue(values.get(safeLower(m.group(1)) + ":" + safeUpper(m.group(2))));
			String replacement = num.signum() < 0 ? "(" + num.toPlainString() + ")" : num.toPlainString();
			m.appendReplacement(resolved, Matcher.quoteReplacement(replacement));
		}
		m.appendTail(resolved);
		return new SafeMathParser(resolved.toString(), scale).parse();
	}

	/** Same rules as calculateColumnTotal() in RBS_MC_Reports.html. Returns null when no cell has a value yet. */
	public String calculateTotal(String op, List<String> childValues) {
		List<BigDecimal> numbers = new ArrayList<>();
		boolean anyValue = false;
		boolean hasPercent = false;
		boolean hasNotApplicable = false;
		boolean hasNotAvailable = false;
		for (String raw : childValues) {
			String val = trimToEmpty(raw);
			if (val.isEmpty()) {
				continue;
			}
			anyValue = true;
			if ("not applicable".equalsIgnoreCase(val)) {
				hasNotApplicable = true;
			} else if ("not available".equalsIgnoreCase(val)) {
				hasNotAvailable = true;
			} else if (!"-".equals(val)) {
				hasPercent = hasPercent || val.contains("%");
				try {
					numbers.add(new BigDecimal(val.replace(",", "").replace("%", "").trim()));
				} catch (NumberFormatException ignored) {
					// text is not part of the total
				}
			}
		}
		if (!anyValue) {
			return null;
		}
		if (numbers.isEmpty()) {
			return hasNotAvailable ? "Not Available" : (hasNotApplicable ? "Not Applicable" : "0");
		}

		Collections.sort(numbers);
		int n = numbers.size();
		BigDecimal sum = BigDecimal.ZERO;
		for (BigDecimal num : numbers) {
			sum = sum.add(num);
		}
		BigDecimal result;
		switch (op) {
		case "MAX":
			result = numbers.get(n - 1);
			break;
		case "MIN":
			result = numbers.get(0);
			break;
		case "AVG":
			result = sum.divide(BigDecimal.valueOf(n), 10, RoundingMode.HALF_UP);
			break;
		case "COUNT":
			result = BigDecimal.valueOf(n);
			break;
		case "MEDIAN":
			result = n % 2 != 0 ? numbers.get(n / 2)
					: numbers.get(n / 2 - 1).add(numbers.get(n / 2)).divide(BigDecimal.valueOf(2));
			break;
		default:
			result = sum;
		}
		result = result.setScale(2, RoundingMode.HALF_UP);
		if (result.remainder(BigDecimal.ONE).signum() == 0) {
			result = result.setScale(0);
		}
		return result.toPlainString() + (hasPercent ? "%" : "");
	}

	private void persistMappedTarget(String targetMode, String targetCell, String newValue, Date reportDate,
			String timeperiod) {
		persistCalculatedCell(targetMode, targetCell, newValue, reportDate, timeperiod, "System Auto-Mapping");
	}

	/** Saves a calculated value and asks for CRO/CCO verification again. */
	private void persistCalculatedCell(String targetMode, String targetCell, String newValue, Date reportDate,
			String timeperiod, String source) {
		if (!SAFE_IDENT.matcher(targetCell).matches()) {
			return;
		}
		String mainTable = tableAllService.getMainTableName(targetMode, targetCell);
		if (mainTable == null || !SAFE_IDENT.matcher(mainTable).matches()) {
			return;
		}

		RT_MC_DATA_RECORD_ENTITY record = dataRecordRepo
				.findTopByFormModeAndReportDateAndCellNameAndTimeperiodOrderByIdDesc(targetMode, reportDate, targetCell,
						timeperiod);
		// Same value as before (e.g. only a source cell was verified): keep the CRO/CCO approvals
		if (record != null && isSameValue(record.getDataValue(), newValue)
				&& isSameValue(readCellRawValue(targetMode, targetCell, reportDate, timeperiod), newValue)) {
			return;
		}

		String updateSql = "UPDATE " + mainTable + " SET " + targetCell
				+ " = :val WHERE REPORT_DATE = :reportDate AND BRANCH_CODE = :timeperiod";
		entityManager.createNativeQuery(updateSql).setParameter("val", newValue)
				.setParameter("reportDate", new java.sql.Date(reportDate.getTime()))
				.setParameter("timeperiod", timeperiod).executeUpdate();

		if (record == null) {
			record = new RT_MC_DATA_RECORD_ENTITY();
			record.setId(dataRecordRepo.nextId());
			record.setFormMode(targetMode);
			record.setReportDate(reportDate);
			record.setCellName(targetCell);
			record.setCellId(targetCell);
			record.setColumnHeader(targetCell);
			record.setRowCol2Value("Total");
			record.setTimeperiod(timeperiod);
		}
		record.setSource(source);
		record.setDataValue(newValue);
		record.setModifyFlg("C");
		record.setVerifyFlg(null);
		record.setCroVerifyFlg(null);
		record.setCcoVerifyFlg(null);
		dataRecordRepo.saveAndFlush(record); // reports a duplicate record here, not at the end of the transaction
		clearTableTick(targetMode, reportDate, timeperiod);
	}

	/** Removes the tick mark of a table: one of its cells has a new value or is no longer verified. */
	public void clearTableTick(String formMode, Date reportDate, String timeperiod) {
		if (formMode == null || reportDate == null || timeperiod == null) {
			return;
		}
		String mode = formMode.trim().toLowerCase();
		// Some tables are stored in two database tables; both hold the flag
		Set<String> tables = new LinkedHashSet<>(Arrays.asList(tableAllService.getMainTableName(mode, "R7_X"),
				tableAllService.getMainTableName(mode, "R99_X")));
		for (String table : tables) {
			if (table == null || !table.matches("RT_MC_TABLE[0-9_]+")) {
				continue;
			}
			entityManager
					.createNativeQuery("UPDATE " + table + " SET VERIFY_FLG = NULL WHERE REPORT_DATE = :reportDate"
							+ " AND BRANCH_CODE = :timeperiod AND VERIFY_FLG = 'Y'")
					.setParameter("reportDate", new java.sql.Date(reportDate.getTime()))
					.setParameter("timeperiod", timeperiod).executeUpdate();
		}
	}

	/** true when the database refused a record because another user saved the same one at the same moment (ORA-00001). */
	public static boolean isDuplicateRecord(Throwable e) {
		for (Throwable t = e; t != null; t = t.getCause()) {
			if (t instanceof SQLException && ((SQLException) t).getErrorCode() == 1) {
				return true;
			}
		}
		return false;
	}

	/** Saved values of the given cells of one table, by cell name. */
	public Map<String, String> readCellValues(String formMode, Collection<String> cells, Date reportDate,
			String timeperiod) {
		String mode = safeLower(formMode);
		Set<String> keys = new LinkedHashSet<>();
		for (String cell : cells) {
			keys.add(mode + ":" + safeUpper(cell));
		}
		Map<String, String> values = new HashMap<>();
		for (Map.Entry<String, String> e : loadCellValues(keys, reportDate, trimToEmpty(timeperiod)).entrySet()) {
			values.put(e.getKey().substring(mode.length() + 1), e.getValue());
		}
		return values;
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

	private List<Class<?>> getEntityClassesForFormMode(String formMode) {
		switch (safeLower(formMode)) {
		case "bankinformation":
			return Collections.singletonList(RT_MC_TABLE1_ENTITY.class);
		case "bankconsumers":
			return Arrays.asList(RT_MC_TABLE2_1_ENTITY.class, RT_MC_TABLE2_2_ENTITY.class);
		case "complaints":
			return Collections.singletonList(RT_MC_TABLE3_ENTITY.class);
		case "retailproducts":
			return Arrays.asList(RT_MC_TABLE4_1_ENTITY.class, RT_MC_TABLE4_2_ENTITY.class);
		case "bankemployee":
			return Collections.singletonList(RT_MC_TABLE5_ENTITY.class);
		case "trainings":
			return Collections.singletonList(RT_MC_TABLE6_ENTITY.class);
		case "additionalinformation":
			return Arrays.asList(RT_MC_TABLE7_1_ENTITY.class, RT_MC_TABLE7_2_ENTITY.class);
		case "islamicbanking":
			return Collections.singletonList(RT_MC_TABLE8_ENTITY.class);
		case "conductcultureassessment":
			return Collections.singletonList(RT_MC_TABLE9_ENTITY.class);
		default:
			return Collections.emptyList();
		}
	}

	public Set<String> getValidColumnsForFormMode(String formMode) {
		String mode = safeLower(formMode);
		return validColumnCache.computeIfAbsent(mode, k -> {
			Set<String> cols = new HashSet<>();
			for (Class<?> clazz : getEntityClassesForFormMode(k)) {
				for (Field f : clazz.getDeclaredFields()) {
					String name = f.getName().toUpperCase();
					if (isDataCellColumn(name)) {
						cols.add(name);
					}
				}
			}
			return Collections.unmodifiableSet(cols);
		});
	}

	private boolean isValidField(String formMode, String cellName) {
		if (formMode == null || cellName == null) {
			return false;
		}
		return getValidColumnsForFormMode(formMode).contains(safeUpper(cellName));
	}

	private boolean isDataCellColumn(String colName) {
		if (!DATA_FIELD_PATTERN.matcher(colName).matches()) {
			return false;
		}
		return !(colName.endsWith("_BANK") || colName.endsWith("_PRODUCT") || colName.endsWith("_EMP_TYPE")
				|| colName.endsWith("_SR_NO") || colName.endsWith("_ASES_CLASS"));
	}

	private boolean isSummaryRow(String formMode, String rowCode) {
		if (formMode == null || rowCode == null) {
			return false;
		}
		switch (safeLower(formMode)) {
		case "bankinformation":
		case "bankconsumers":
		case "complaints":
		case "retailproducts":
			return "R22".equals(rowCode);
		case "bankemployee":
		case "trainings":
			return "R12".equals(rowCode);
		case "additionalinformation":
			return "R23".equals(rowCode);
		case "islamicbanking":
			return "R24".equals(rowCode);
		default:
			return false;
		}
	}

	private Map<String, String> loadDescriptionsForFormMode(String formMode) {
		Map<String, String> map = new HashMap<>();
		try {
			List<RT_MC_Description_Entity> list = descriptionRepo.findBySectionName(formMode);
			if (list != null) {
				for (RT_MC_Description_Entity d : list) {
					if (d.getCellName() == null) {
						continue;
					}
					String key = d.getCellName().trim().toUpperCase();
					String label = (d.getDataElement() != null && !d.getDataElement().trim().isEmpty())
							? d.getDataElement().trim()
							: (d.getDescription() != null ? d.getDescription().trim() : "");
					if (!key.isEmpty() && !label.isEmpty()) {
						map.putIfAbsent(key, label);
						map.putIfAbsent(key.replaceFirst("^R\\d+_", ""), label);
					}
				}
			}
		} catch (Exception e) {
			logger.debug("Could not load RT_MC_DESCRIPTION for {}: {}", formMode, e.getMessage());
		}
		return map;
	}

	public Map<String, String> loadDeptAllocationsForFormMode(String formMode) {
		Map<String, String> allocs = new HashMap<>();
		Set<String> tables = new LinkedHashSet<>();
		String t1 = tableAllService.getMainTableName(formMode, "R7_X");
		String t2 = tableAllService.getMainTableName(formMode, "R99_X");
		if (t1 != null && SAFE_IDENT.matcher(t1).matches()) {
			tables.add(t1);
		}
		if (t2 != null && SAFE_IDENT.matcher(t2).matches()) {
			tables.add(t2);
		}

		for (String table : tables) {
			try {
				List<Class<?>> entities = getEntityClassesForFormMode(formMode);
				for (Class<?> clazz : entities) {
					String expected = resolveEntityTableName(clazz);
					if (!table.equalsIgnoreCase(expected)) {
						continue;
					}
					@SuppressWarnings("unchecked")
					List<Object> entityRows = entityManager
							.createNativeQuery("SELECT * FROM " + table + " WHERE BRANCH_CODE = 'DEPT'", clazz)
							.getResultList();
					if (entityRows != null && !entityRows.isEmpty()) {
						Object deptEntity = entityRows.get(0);
						for (Field f : clazz.getDeclaredFields()) {
							String col = f.getName().toUpperCase();
							if (!isDataCellColumn(col)) {
								continue;
							}
							f.setAccessible(true);
							Object val = f.get(deptEntity);
							if (val != null) {
								allocs.put(col, val.toString().trim());
							}
						}
					}
				}
			} catch (Exception e) {
				logger.debug("Could not load DEPT row for {} ({}): {}", formMode, table, e.getMessage());
			}
		}
		return allocs;
	}

	private String resolveEntityTableName(Class<?> clazz) {
		javax.persistence.Table tbl = clazz.getAnnotation(javax.persistence.Table.class);
		return tbl != null ? tbl.name() : "";
	}

	private boolean isAllocatedValue(String val) {
		if (val == null) {
			return false;
		}
		String trimmed = val.trim();
		if (trimmed.isEmpty() || "-".equals(trimmed) || isNotApplicableValue(trimmed)) {
			return false;
		}
		try {
			return Double.parseDouble(trimmed.replace(",", "")) != 0.0;
		} catch (NumberFormatException e) {
			return true;
		}
	}

	private boolean isNotApplicableValue(String val) {
		if (val == null) {
			return false;
		}
		String lower = val.trim().toLowerCase();
		return "na".equals(lower) || "n/a".equals(lower) || lower.contains("not applicable");
	}

	private List<String> extractTokens(String formulaExpr) {
		if (formulaExpr == null) {
			return Collections.emptyList();
		}
		List<String> tokens = new ArrayList<>();
		Matcher m = TOKEN_PATTERN.matcher(formulaExpr);
		while (m.find()) {
			tokens.add(safeLower(m.group(1)) + ":" + safeUpper(m.group(2)));
		}
		return tokens;
	}

	private List<String> findDirectDownstreamRuleIds(List<RT_MC_MAPPING_RULES_ENTITY> allRules, String mode,
			String cell, String excludeRuleId) {
		String token = ("{" + mode + ":" + cell + "}").toLowerCase();
		List<String> ids = new ArrayList<>();
		for (RT_MC_MAPPING_RULES_ENTITY r : allRules) {
			if (excludeRuleId != null && excludeRuleId.equalsIgnoreCase(r.getRuleId())) {
				continue;
			}
			if (r.getFormulaExpr() != null && r.getFormulaExpr().toLowerCase().contains(token)) {
				ids.add(r.getRuleId());
			}
		}
		return ids;
	}

	private List<RT_MC_MAPPING_RULES_ENTITY> safeLoadAllRules() {
		try {
			List<RT_MC_MAPPING_RULES_ENTITY> list = mappingRulesRepo.findAllByOrderByExecOrderAscRuleIdAsc();
			return list != null ? list : Collections.emptyList();
		} catch (Exception e) {
			return Collections.emptyList();
		}
	}

	private List<RT_MC_MAPPING_RULES_ENTITY> safeLoadActiveRules() {
		try {
			List<RT_MC_MAPPING_RULES_ENTITY> list = mappingRulesRepo.findByActiveFlgOrderByExecOrderAsc("Y");
			return list != null ? list : Collections.emptyList();
		} catch (Exception e) {
			return Collections.emptyList();
		}
	}

	private synchronized String generateNextRuleId() {
		int maxNum = 0;
		for (RT_MC_MAPPING_RULES_ENTITY r : safeLoadAllRules()) {
			if (r.getRuleId() != null && r.getRuleId().toUpperCase().startsWith("MAP_")) {
				try {
					int n = Integer.parseInt(r.getRuleId().substring(4).trim());
					if (n > maxNum) {
						maxNum = n;
					}
				} catch (NumberFormatException ignored) {
				}
			}
		}
		return "MAP_" + (maxNum + 1);
	}

	private int suggestNextExecOrder() {
		int maxOrder = 0;
		for (RT_MC_MAPPING_RULES_ENTITY r : safeLoadAllRules()) {
			if (r.getExecOrder() != null && r.getExecOrder() > maxOrder) {
				maxOrder = r.getExecOrder();
			}
		}
		return maxOrder + 10;
	}

	private void auditMappingRuleAction(String actionType, RT_MC_MAPPING_RULES_ENTITY rule, String details) {
		try {
			auditService.auditMCEntitymanual(actionType, rule.getRuleId(), "Cross-Table Mapping Studio",
					"RT_MC_MAPPING_RULES", rule.getTargetFormMode() + ":" + rule.getTargetCell(), details,
					rule.getFormulaExpr());
		} catch (Exception e) {
			logger.warn("Audit logging failed for mapping rule {}: {}", rule.getRuleId(), e.getMessage());
		}
	}

	private int normalizeScale(Integer scale) {
		if (scale == null) {
			return 2;
		}
		return Math.max(0, Math.min(6, scale));
	}

	private String safeLower(String s) {
		return s == null ? "" : s.trim().toLowerCase();
	}

	private String safeUpper(String s) {
		return s == null ? "" : s.trim().toUpperCase();
	}

	private String trimToEmpty(String s) {
		return s == null ? "" : s.trim();
	}

	private String asString(Object o) {
		return o == null ? null : String.valueOf(o);
	}

	private Integer asInteger(Object o, Integer defaultVal) {
		if (o == null) {
			return defaultVal;
		}
		String s = String.valueOf(o).trim();
		if (s.isEmpty()) {
			return defaultVal;
		}
		try {
			return Integer.valueOf(s);
		} catch (NumberFormatException e) {
			return defaultVal;
		}
	}

	private String truncate(String s, int maxLen) {
		if (s == null || s.length() <= maxLen) {
			return s;
		}
		return s.substring(0, maxLen);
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
			while (ch == ' ') {
				nextChar();
			}
			if (pos < str.length()) {
				throw new IllegalArgumentException("Unexpected character: '" + (char) ch + "'");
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
				if (!eat(')')) {
					throw new IllegalArgumentException("Missing closing parenthesis ')'");
				}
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
