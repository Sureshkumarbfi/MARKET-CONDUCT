package com.bornfire.xbrl.services;

import java.util.ArrayList;
import java.util.Collection;
import java.util.Collections;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;

/**
 * Which cells of one Market Conduct table a login may see and save. These are the same rules RBS_MC_Reports.html uses to
 * hide cells on the screen ("isAuthorized"); the server applies them because the browser cannot be trusted.
 */
public final class McCellAccess {

	/** Source text the page sends when a CRO/CCO revert also reverts the cells above the total. */
	static final String AUTO_REVERT_SOURCE = "System Auto-Revert";

	private final String role;
	private final String designation;
	private final Set<String> departments = new HashSet<>();
	private final String formMode;
	private final int totalRow;
	private final Set<String> cells;
	private final Map<String, String> allocations;
	private final Set<String> mappedCells;
	private final List<String> calcOps;

	/**
	 * @param department  department(s) of the login, comma separated
	 * @param cells       every data cell of the table, in upper case
	 * @param allocations the DEPT row of the table: cell -> department(s), function or "Not Applicable"
	 * @param mappedCells cells filled by an active mapping rule, in upper case
	 * @param calcOps     function names such as SUM, MAX
	 */
	public McCellAccess(String role, String designation, String department, String formMode, Set<String> cells,
			Map<String, String> allocations, Set<String> mappedCells, Collection<String> calcOps) {
		this.role = upper(role);
		this.designation = upper(designation);
		this.departments.addAll(tokens(department));
		this.formMode = formMode == null ? "" : formMode.trim().toLowerCase();
		this.totalRow = totalRowOf(formMode);
		this.cells = cells;
		this.allocations = allocations;
		this.mappedCells = mappedCells;
		this.calcOps = new ArrayList<>();
		for (String op : calcOps) {
			this.calcOps.add(upper(op));
		}
	}

	/** Row number of the total row, or -1 when the table has none. */
	public static int totalRowOf(String formMode) {
		if (formMode == null) {
			return -1;
		}
		switch (formMode.trim().toLowerCase()) {
		case "bankinformation":
		case "bankconsumers":
		case "complaints":
		case "retailproducts":
			return 22;
		case "bankemployee":
		case "trainings":
			return 12;
		case "additionalinformation":
			return 23;
		case "islamicbanking":
			return 24;
		default:
			return -1;
		}
	}

	/** Admins and managers work across departments. */
	public boolean isFullAccess() {
		return isManager() || "ADM-M".equals(role) || "ADM-C".equals(role);
	}

	/** false = not a data cell of this table. Must be checked before a cell name is used in SQL. */
	public boolean isKnownCell(String cell) {
		return cells.contains(upper(cell));
	}

	public boolean canView(String cellName) {
		String cell = upper(cellName);
		if (!cells.contains(cell)) {
			return false;
		}
		if (isFullAccess() || isAllottedToUser(cell)) {
			return true;
		}
		boolean autoTotal = isAutoTotal(cell);
		if (isExec() && isTotal(cell) && (autoTotal || !isNotApplicable(cell))) {
			return true;
		}
		if (autoTotal) {
			for (String child : childrenOf(cell)) {
				if (isAllottedToUser(child)) {
					return true;
				}
			}
		}
		// A mapped cell without a department belongs to nobody, so only CRO/CCO see it (besides admins and managers)
		return isExec() && mappedCells.contains(cell) && !isAllotted(cell) && !isNotApplicable(cell);
	}

	/** Checks the role for the requested action and the department for the cell. */
	public boolean canSave(String cellName, String verifyFlg, String execRole, String source) {
		String cell = upper(cellName);
		if (!cells.contains(cell)) {
			return false;
		}
		if (!upper(execRole).isEmpty()) {
			return isExec() && designation.equals(upper(execRole)) && canView(cell);
		}
		if (isExecAutoRevert(cell, verifyFlg, execRole, source)) {
			return true;
		}
		if (!canView(cell)) {
			return false;
		}
		boolean maker = "USR-M".equals(role) || "ADM-M".equals(role);
		boolean checker = "USR-C".equals(role) || "ADM-C".equals(role);
		switch (upper(verifyFlg)) {
		case "Y":
		case "N":
		case "REVOKE_CHECKER":
			return checker;
		case "MR":
			return isManager();
		case "REVOKE_MAKER":
			return maker;
		case "":
			// After a verification the page saves the column total again, and Table 9 sends a checker revoke without a flag
			return (maker && !mappedCells.contains(cell))
					|| (checker && (isAutoTotal(cell) || "conductcultureassessment".equals(formMode)));
		default:
			return false;
		}
	}

	/** CRO/CCO reverted a total: the page also sends every cell above it back to the maker. */
	public boolean isExecAutoRevert(String cellName, String verifyFlg, String execRole, String source) {
		String cell = upper(cellName);
		if (!isExec() || !upper(execRole).isEmpty() || !"N".equals(upper(verifyFlg))
				|| !AUTO_REVERT_SOURCE.equals(source) || totalRow <= 0 || isTotal(cell)) {
			return false;
		}
		return canView("R" + totalRow + "_" + suffix(cell));
	}

	/** A total calculated from the cells above it: not allotted to a department and not formula mapped. */
	public boolean isAutoTotal(String cellName) {
		String cell = upper(cellName);
		return !"bankinformation".equals(formMode) && cells.contains(cell) && isTotal(cell) && !isAllotted(cell)
				&& !mappedCells.contains(cell);
	}

	/** The cells above a total. */
	public List<String> childrenOf(String totalCell) {
		String suffix = suffix(upper(totalCell));
		List<String> children = new ArrayList<>();
		for (int row = 1; row < totalRow; row++) {
			String child = "R" + row + "_" + suffix;
			if (cells.contains(child)) {
				children.add(child);
			}
		}
		return children;
	}

	/** Function configured for a total; SUM when none is set. */
	public String operationOf(String totalCell) {
		Set<String> configured = tokens(allocations.get(upper(totalCell)));
		for (String op : calcOps) {
			if (configured.contains(op)) {
				return op;
			}
		}
		return "SUM";
	}

	private boolean isManager() {
		return "MGR".equals(role) || "SUP-ADM".equals(role);
	}

	private boolean isExec() {
		return "CRO".equals(designation) || "CCO".equals(designation);
	}

	private boolean isTotal(String cell) {
		return totalRow > 0 && cell.startsWith("R" + totalRow + "_");
	}

	private boolean isAllottedToUser(String cell) {
		Set<String> allotted = tokens(allocations.get(cell));
		return allotted.contains("ALL") || !Collections.disjoint(allotted, departments);
	}

	/** true when at least one department (not just a function or Not Applicable) is set for the cell. */
	private boolean isAllotted(String cell) {
		for (String t : tokens(allocations.get(cell))) {
			if (!"-".equals(t) && !"NA".equals(t) && !"N/A".equals(t) && !t.contains("NOT APPLICABLE")
					&& !calcOps.contains(t)) {
				return true;
			}
		}
		return false;
	}

	private boolean isNotApplicable(String cell) {
		String value = upper(allocations.get(cell));
		return value.contains("NOT APPLICABLE") || "NA".equals(value) || "N/A".equals(value);
	}

	private static String suffix(String cell) {
		return cell.replaceFirst("^R\\d+_", "");
	}

	private static Set<String> tokens(String csv) {
		Set<String> out = new HashSet<>();
		for (String part : upper(csv).split(",")) {
			if (!part.trim().isEmpty()) {
				out.add(part.trim());
			}
		}
		return out;
	}

	private static String upper(String s) {
		return s == null ? "" : s.trim().toUpperCase();
	}
}
