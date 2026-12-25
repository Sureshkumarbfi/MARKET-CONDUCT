package com.bornfire.xbrl.services;

import java.lang.reflect.Field;
import java.lang.reflect.Modifier;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.Date;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;

import javax.servlet.http.HttpSession;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.stereotype.Service;
import org.springframework.ui.Model;

import com.bornfire.xbrl.entities.RT_MC_ALLOCATIONS_REPO;

/** Applies the department restriction of the Market Conduct tables on the server. */
@Service
public class McCellAccessService {

	private static final Logger logger = LoggerFactory.getLogger(McCellAccessService.class);

	@Autowired
	private McMappingEngineService mappingEngine;

	@Autowired
	private RT_MC_ALLOCATIONS_REPO allocationsRepo;

	/** Access of the logged-in user to one table. Always uses the login's own department, never a request parameter. */
	public McCellAccess forSession(HttpSession session, String formMode) {
		Set<String> cells = new HashSet<>(mappingEngine.getValidColumnsForFormMode(formMode));
		cells.removeIf(c -> c.endsWith("_ASSES_CLASS")); // row label of Table 9, not a value
		return new McCellAccess((String) session.getAttribute("ROLEID"), (String) session.getAttribute("DESIGNATION"),
				(String) session.getAttribute("DEPARTMENT"), formMode, cells,
				mappingEngine.loadDeptAllocationsForFormMode(formMode),
				mappingEngine.getActiveTargetCellsForFormMode(formMode), calcOps());
	}

	/** Total of the saved cells above it. The browser cannot calculate it when some of those cells are hidden. */
	public String calculateAutoTotal(McCellAccess access, String formMode, String totalCell, Date reportDate,
			String timeperiod) {
		List<String> children = access.childrenOf(totalCell);
		Map<String, String> values = mappingEngine.readCellValues(formMode, children, reportDate, timeperiod);
		return total(access, totalCell, values);
	}

	/**
	 * Replaces the given model rows by copies without the values this user may not see, so they never reach the page
	 * source. Adds "mcHiddenCells" (cell -> has a value) so the page knows which totals it cannot calculate itself.
	 */
	public void hideOtherDepartments(Model md, McCellAccess access, String... attributes) {
		if (access.isFullAccess()) {
			return;
		}
		Map<String, Object> model = md.asMap();
		try {
			Map<String, String> values = new HashMap<>();
			for (String attribute : attributes) {
				List<?> rows = (List<?>) model.get(attribute);
				if (rows != null && !rows.isEmpty()) {
					for (Field f : dataFields(rows.get(0).getClass())) {
						Object value = f.get(rows.get(0));
						values.put(f.getName().toUpperCase(), value == null ? "" : value.toString().trim());
					}
				}
			}

			Map<String, Boolean> hidden = new LinkedHashMap<>();
			for (String attribute : attributes) {
				List<?> rows = (List<?>) model.get(attribute);
				if (rows == null) {
					continue;
				}
				List<Object> copies = new ArrayList<>();
				for (Object row : rows) {
					// Never change the entity itself: Hibernate could write the empty values to the database
					Object copy = row.getClass().getDeclaredConstructor().newInstance();
					for (Field f : dataFields(row.getClass())) {
						String cell = f.getName().toUpperCase();
						if (!access.isKnownCell(cell) || access.canView(cell)) {
							f.set(copy, f.get(row));
						} else {
							hidden.put(cell, !values.get(cell).isEmpty());
						}
					}
					copies.add(copy);
				}
				md.addAttribute(attribute, copies);
			}

			for (String attribute : attributes) {
				List<?> rows = (List<?>) model.get(attribute);
				if (rows != null && !rows.isEmpty()) {
					fillTotalsOfHiddenCells(rows.get(0), access, values, hidden);
				}
			}
			md.addAttribute("mcHiddenCells", hidden);
		} catch (ReflectiveOperationException e) {
			// Showing nothing is better than showing the values of another department
			throw new IllegalStateException("Could not apply the department restriction", e);
		}
	}

	private void fillTotalsOfHiddenCells(Object row, McCellAccess access, Map<String, String> values,
			Map<String, Boolean> hidden) throws IllegalAccessException {
		for (Field f : dataFields(row.getClass())) {
			String cell = f.getName().toUpperCase();
			if (f.getType() != String.class || !access.isAutoTotal(cell) || !access.canView(cell)) {
				continue;
			}
			for (String child : access.childrenOf(cell)) {
				if (Boolean.TRUE.equals(hidden.get(child))) {
					f.set(row, total(access, cell, values));
					break;
				}
			}
		}
	}

	private String total(McCellAccess access, String totalCell, Map<String, String> values) {
		List<String> childValues = new ArrayList<>();
		for (String child : access.childrenOf(totalCell)) {
			childValues.add(values.get(child));
		}
		String total = mappingEngine.calculateTotal(access.operationOf(totalCell), childValues);
		return total == null ? "0" : total;
	}

	private List<Field> dataFields(Class<?> type) {
		List<Field> fields = new ArrayList<>();
		for (Field f : type.getDeclaredFields()) {
			if (!Modifier.isStatic(f.getModifiers())) {
				f.setAccessible(true);
				fields.add(f);
			}
		}
		return fields;
	}

	private List<String> calcOps() {
		List<String> ops = Collections.emptyList();
		try {
			ops = allocationsRepo.findFunctions();
		} catch (Exception e) {
			logger.warn("Could not load functions from RT_MC_ALLOCATIONS: {}", e.getMessage());
		}
		return ops == null || ops.isEmpty() ? Arrays.asList("SUM", "MAX", "AVG", "MIN") : ops;
	}
}
