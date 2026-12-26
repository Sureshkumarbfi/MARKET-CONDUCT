package com.bornfire.xbrl.entities;

import java.math.BigDecimal;
import java.util.Date;
import java.util.List;

import org.springframework.data.jpa.repository.JpaRepository;
import org.springframework.data.jpa.repository.Query;
import org.springframework.data.repository.query.Param;
import org.springframework.stereotype.Repository;

@Repository
public interface RT_MC_DEPARTMENT_SIGNOFF_REPO extends JpaRepository<RT_MC_DEPARTMENT_SIGNOFF_ENTITY, BigDecimal> {

	/** Unique even when several users sign off at the same time (see db/oracle/RT_MC_RECORD_ID_SEQUENCES.sql). */
	@Query(value = "SELECT RT_MC_DEPT_SIGNOFF_SEQ.NEXTVAL FROM DUAL", nativeQuery = true)
	BigDecimal nextId();

	/** Sign-off rows of one table / report date / period. */
	List<RT_MC_DEPARTMENT_SIGNOFF_ENTITY> findByFormModeAndReportDateAndTimeperiodAndDelFlgOrderBySnoAsc(
			String formMode, Date reportDate, String timeperiod, String delFlg);

	/** Cell name, modify flag and verify flag of every saved cell of one table. */
	@Query(value = "SELECT CELL_NAME, MODIFY_FLG, VERIFY_FLG FROM RT_MC_DATA_RECORD WHERE FORM_MODE = :formMode "
			+ "AND REPORT_DATE = TO_DATE(:reportDate, 'DD-MM-YYYY') AND TIMEPERIOD = :timeperiod", nativeQuery = true)
	List<Object[]> findCellStates(@Param("formMode") String formMode, @Param("reportDate") String reportDate,
			@Param("timeperiod") String timeperiod);

	/** Latest sign-off of one department for one period. */
	RT_MC_DEPARTMENT_SIGNOFF_ENTITY findFirstByFormModeAndReportDateAndTimeperiodAndDepartmentIgnoreCaseAndDelFlgOrderByIdDesc(
			String formMode, Date reportDate, String timeperiod, String department, String delFlg);

	/** Column headers of the given cells (duplicates are removed in the controller). */
	@Query(value = "SELECT COLUMN_HEADER FROM RT_MC_DATA_RECORD WHERE FORM_MODE = :formMode "
			+ "AND REPORT_DATE = TO_DATE(:reportDate, 'DD-MM-YYYY') AND TIMEPERIOD = :timeperiod "
			+ "AND CELL_NAME IN (:cells)", nativeQuery = true)
	List<String> findColumnHeaders(@Param("formMode") String formMode, @Param("reportDate") String reportDate,
			@Param("timeperiod") String timeperiod, @Param("cells") List<String> cells);

	/** Data-entry audit entries of one table screen and report date, newest first, made by any user. */
	@Query("SELECT a FROM MC_Service_audit_entity a WHERE a.audit_screen = :screen AND a.domain_id = :reportDate "
			+ "AND a.func_code IN (:funcCodes) ORDER BY a.entry_time DESC")
	List<MC_Service_audit_entity> findMakerEntries(@Param("screen") String screen,
			@Param("reportDate") String reportDate, @Param("funcCodes") List<String> funcCodes);

	/**
	 * Audit entries of one report date that can be a verification by the CCO or CRO, newest first. The first save of a
	 * cell is audited as ADD, also when it is a verification, so the ADD entries of these users are included.
	 */
	@Query("SELECT a FROM MC_Service_audit_entity a WHERE a.domain_id = :reportDate AND (a.func_code = :verifyCode "
			+ "OR (a.func_code = 'ADD' AND a.entry_user IN "
			+ "(SELECT u.userid FROM UserProfile u WHERE UPPER(TRIM(u.designation)) = :role))) "
			+ "ORDER BY a.entry_time DESC")
	List<MC_Service_audit_entity> findExecVerifyEntries(@Param("reportDate") String reportDate,
			@Param("role") String role, @Param("verifyCode") String verifyCode);

	/** Form mode and column header of every cell of the period(s) that is verified by the CCO now. */
	@Query("SELECT r.formMode, r.columnHeader FROM RT_MC_DATA_RECORD_ENTITY r WHERE r.reportDate = :reportDate "
			+ "AND r.timeperiod IN (:timeperiods) AND r.ccoVerifyFlg = 'Y'")
	List<Object[]> findCcoVerifiedCells(@Param("reportDate") Date reportDate,
			@Param("timeperiods") List<String> timeperiods);

	/** Form mode and column header of every cell of the period(s) that is verified by the CRO now. */
	@Query("SELECT r.formMode, r.columnHeader FROM RT_MC_DATA_RECORD_ENTITY r WHERE r.reportDate = :reportDate "
			+ "AND r.timeperiod IN (:timeperiods) AND r.croVerifyFlg = 'Y'")
	List<Object[]> findCroVerifiedCells(@Param("reportDate") Date reportDate,
			@Param("timeperiods") List<String> timeperiods);

	/** Department of a login, from the user profile. */
	@Query("SELECT u.department FROM UserProfile u WHERE u.userid = :userId")
	String findDepartmentByUserId(@Param("userId") String userId);

	/** Display name of a login, from the user profile. */
	@Query("SELECT u.username FROM UserProfile u WHERE u.userid = :userId")
	String findUserNameByUserId(@Param("userId") String userId);
	
	/** Sign-off rows of one period: by department, then in the order they were signed off. */
	List<RT_MC_DEPARTMENT_SIGNOFF_ENTITY>
		findByFormModeAndReportDateAndTimeperiodAndDelFlgOrderByDepartmentAscCheckerDatetimeDescIdDesc(
			String formMode, Date reportDate, String timeperiod, String delFlg);
}