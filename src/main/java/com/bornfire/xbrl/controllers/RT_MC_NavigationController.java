package com.bornfire.xbrl.controllers;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.io.InputStream;
import java.io.UnsupportedEncodingException;
import java.lang.reflect.Field;
import java.lang.reflect.Method;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;
import java.sql.Timestamp;
import java.text.DateFormat;
import java.text.ParseException;
import java.text.SimpleDateFormat;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.time.temporal.TemporalAdjusters;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Calendar;
import java.util.Collections;
import java.util.Date;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Objects;
import java.util.Optional;
import java.util.Set;
import java.util.TreeSet;
import java.util.StringJoiner;
import java.util.UUID;
import java.util.concurrent.ConcurrentHashMap;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.stream.Stream;
import java.util.LinkedHashSet;


import javax.persistence.EntityManager;
import javax.persistence.NoResultException;
import javax.persistence.PersistenceContext;
import javax.servlet.http.HttpServletRequest;
import javax.servlet.http.HttpServletResponse;
import javax.servlet.http.HttpSession;
import javax.transaction.Transactional;

import org.apache.poi.hssf.usermodel.HSSFFont;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.hssf.util.HSSFColor;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xwpf.extractor.XWPFWordExtractor;
import org.apache.poi.xwpf.usermodel.XWPFDocument;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.BeanUtils;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.beans.propertyeditors.CustomDateEditor;
import org.springframework.core.io.ByteArrayResource;
import org.springframework.format.annotation.DateTimeFormat;
import org.springframework.http.HttpHeaders;
import org.springframework.http.HttpStatus;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.jdbc.core.JdbcTemplate;
import org.springframework.stereotype.Controller;
import org.springframework.transaction.interceptor.TransactionAspectSupport;
import org.springframework.ui.Model;
import org.springframework.web.bind.WebDataBinder;
import org.springframework.web.bind.annotation.DeleteMapping;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.InitBinder;
import org.springframework.web.bind.annotation.ModelAttribute;
import org.springframework.web.bind.annotation.PathVariable;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestBody;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RequestMethod;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.bind.annotation.ResponseBody;
import org.springframework.web.context.request.RequestContextHolder;
import org.springframework.web.context.request.ServletRequestAttributes;
import org.springframework.web.multipart.MultipartFile;
import org.springframework.web.server.ResponseStatusException;
import org.springframework.web.servlet.HandlerMapping;

import com.bornfire.xbrl.entities.*;
import com.bornfire.xbrl.entities.RT_MC_DATA_RECORD_REPO.RecordMetadataProjection;
import com.bornfire.xbrl.services.AuditService;
import com.bornfire.xbrl.services.DeptSignOffHelper;
import com.bornfire.xbrl.services.McCellAccess;
import com.bornfire.xbrl.services.McCellAccessService;
import com.bornfire.xbrl.services.McMappingEngineService;
import com.bornfire.xbrl.services.McServiceAuditDateHelper;
import com.bornfire.xbrl.services.McServiceAuditDateHelper.ResolvedDates;
import com.bornfire.xbrl.services.RT_MC_TABLE_ALL_Service;
import com.fasterxml.jackson.core.type.TypeReference;
import com.fasterxml.jackson.databind.ObjectMapper;

@Controller
public class RT_MC_NavigationController {

	private static final Logger logger = LoggerFactory.getLogger(RT_MC_NavigationController.class);

	@PersistenceContext
	private EntityManager entityManager;

	@Autowired
	RT_MC_TABLE1_REPO RT_MC_TABLE1_REPO;
	@Autowired
	RT_MC_TABLE2_1_REPO RT_MC_TABLE2_1_REPO;
	@Autowired
	RT_MC_TABLE2_2_REPO RT_MC_TABLE2_2_REPO;
	@Autowired
	RT_MC_TABLE3_REPO RT_MC_TABLE3_REPO;
	@Autowired
	RT_MC_TABLE4_1_REPO RT_MC_TABLE4_1_REPO;
	@Autowired
	RT_MC_TABLE4_2_REPO RT_MC_TABLE4_2_REPO;
	@Autowired
	RT_MC_TABLE5_REPO RT_MC_TABLE5_REPO;
	@Autowired
	RT_MC_TABLE6_REPO RT_MC_TABLE6_REPO;
	@Autowired
	RT_MC_TABLE7_1_REPO RT_MC_TABLE7_1_REPO;
	@Autowired
	RT_MC_TABLE7_2_REPO RT_MC_TABLE7_2_REPO;
	@Autowired
	RT_MC_TABLE8_REPO RT_MC_TABLE8_REPO;
	@Autowired
	RT_MC_TABLE9_REPO RT_MC_TABLE9_REPO;
	@Autowired
	RT_MC_TABLE_ALL_Service rT_MC_TABLE_Service;
	@Autowired
	RT_MC_DATA_RECORD_REPO rT_MC_DATA_RECORD_REPO;
	@Autowired
	RT_MC_Description_Repo RT_MC_Description_Repo;
	@Autowired
	AuditService auditService;
	@Autowired
	private JdbcTemplate jdbcTemplate;
	@Autowired
	RT_MC_ALLOCATIONS_REPO rtMcAllocationsRepo;

	@Autowired
	RT_MC_SPECIAL_ALLOCATIONS_REPO rtMcSpecialAllocationsRepo;

	@Autowired
	McMappingEngineService mcMappingEngineService;

	@Autowired
	McCellAccessService mcCellAccessService;

	/**
	 * Runs before every request of this controller. These requests write whole tables, the department allocations or the
	 * manager sign off, so the role is checked here and not only by hiding the button.
	 */
	@ModelAttribute
	public void checkRoleForTableSaves(HttpServletRequest req) {
		String mapping = String.valueOf(req.getAttribute(HandlerMapping.BEST_MATCHING_PATTERN_ATTRIBUTE));
		String role = String.valueOf(req.getSession().getAttribute("ROLEID")).trim().toUpperCase();
		boolean manager = "MGR".equals(role) || "SUP-ADM".equals(role);
		boolean adminSave = mapping.startsWith("/saveMcReport_") || mapping.startsWith("/verifyMcReport_")
				|| mapping.startsWith("/saveSpecialAllocations");
		boolean managerSave = mapping.startsWith("/managerVerifyAction") || mapping.startsWith("/signoffsave");
		if ((adminSave && !hasMappingAdminAccess(req)) || (managerSave && !manager)) {
			throw new ResponseStatusException(HttpStatus.FORBIDDEN, "Access denied");
		}
	}

	@InitBinder
	public void initBinder(WebDataBinder binder) {
		SimpleDateFormat sdf = new SimpleDateFormat("yyyy-MM-dd");
		sdf.setLenient(false);
		binder.registerCustomEditor(Date.class, new CustomDateEditor(sdf, true));
	}

	@RequestMapping(value = "RT_MC_Reports", method = RequestMethod.GET)
	public String RT_MC_Reports(@RequestParam(required = false) String formmode,@RequestParam(required = false) String reportDate,
			@RequestParam(required = false) String branch, @RequestParam(required = false) String deptvalid,@RequestParam(required = false) String specialvalid,@RequestParam(required = false) String dept,@RequestParam(required = false) String mgrsummary,@RequestParam(required = false) String timeperiod, Model md,
			HttpServletRequest req) {

		String BRANCHCODE = (String) req.getSession().getAttribute("BRANCHCODE");
		String ROLEID = (String) req.getSession().getAttribute("ROLEID");
		String DESIGNATION = (String) req.getSession().getAttribute("DESIGNATION");
		md.addAttribute("ROLEID", ROLEID);
		md.addAttribute("DESIGNATION", DESIGNATION);
		System.out.println("ROLEID : " + ROLEID);
		if (!hasMappingAdminAccess(req)) {
			// Only admins and managers may look at another department or open the admin views through the URL
			dept = null;
			deptvalid = "NO";
			specialvalid = "NO";
			mgrsummary = "NO";
		}
		if (deptvalid == null) {
			deptvalid = "NO";
		}
		if (specialvalid == null) {
			specialvalid = "NO";
		}
		md.addAttribute("SPECIALALLOCATION", specialvalid);
		if (mgrsummary == null) {
			mgrsummary = "NO";
		}
		md.addAttribute("mgrsummary", mgrsummary);
		System.out.println("DEPARTMENT VALIDATION : " + deptvalid);
		String DEPARTMENT ;
		if(dept==null || dept.isEmpty()) {
			DEPARTMENT = (String) req.getSession().getAttribute("DEPARTMENT");
		}
		else {
			DEPARTMENT=dept;
		}
		md.addAttribute("DEPARTMENT", DEPARTMENT);
		System.out.println("DEPARTMENT : " + DEPARTMENT);

		if (branch == null || branch.isEmpty()) {
			branch = BRANCHCODE;
			md.addAttribute("BRANCHCODE", BRANCHCODE);
		} else {
			md.addAttribute("BRANCHCODE", branch);
		}
		List<String> deptOptions = null;
		List<String> funcOptions = null;
		try {
			deptOptions = rtMcAllocationsRepo.findDepartments();
			funcOptions = rtMcAllocationsRepo.findFunctions();
		} catch (Exception e) {
			logger.warn("Could not load allocations from RT_MC_ALLOCATIONS table: {}", e.getMessage());
		}
		if (deptOptions == null || deptOptions.isEmpty()) {
			deptOptions = Arrays.asList("IT", "Risk", "HR", "Operations","CFO","CED","Digital","FRM","Retail-CASA","ISO","Retail/SME","Recovery","Marketing","IA","Compliance");
		}
		if (funcOptions == null || funcOptions.isEmpty()) {
			funcOptions = Arrays.asList("SUM", "MAX", "AVG", "MIN");
		}
		md.addAttribute("md", deptOptions);
		md.addAttribute("funcList", funcOptions);
		List<RT_MC_SPECIAL_ALLOCATIONS_ENTITY> specialAllocList = Collections.emptyList();
		String resolvedMode = (formmode == null || formmode.trim().isEmpty() || "null".equalsIgnoreCase(formmode))
				? "bankinformation"
				: formmode.trim().toLowerCase();
		try {
			specialAllocList = rtMcSpecialAllocationsRepo.findByFormMode(resolvedMode);
		} catch (Exception e) {
			logger.warn("Could not load special allocations from RT_MC_SPECIAL_ALLOCATIONS: {}", e.getMessage());
		}
		md.addAttribute("specialAllocList", specialAllocList);
		md.addAttribute("mcMappedTargets",
				new ArrayList<>(mcMappingEngineService.getActiveTargetCellsForFormMode(resolvedMode)));
		System.out.println("branch : " + branch);
		
		if (reportDate == null || reportDate.isEmpty()) {
			// default = the CURRENT quarter (never Yearly) when its data exists
			Calendar cq = Calendar.getInstance();
			cq.set(cq.get(Calendar.YEAR), (cq.get(Calendar.MONTH) / 3) * 3 + 2, 1);
			cq.set(Calendar.DAY_OF_MONTH, cq.getActualMaximum(Calendar.DAY_OF_MONTH));
			String currentQuarterEnd = new SimpleDateFormat("dd-MM-yyyy").format(cq.getTime());
			if (RT_MC_TABLE1_REPO.countByReportDateAndTimeperiod(currentQuarterEnd, "QUARTERLY") > 0) {
				reportDate = currentQuarterEnd;
				timeperiod = "QUARTERLY";
			} else {
				Map<String, Object> latestReportData = RT_MC_TABLE1_REPO.findLatestReportDateAndTimeperiod();
				if (latestReportData != null && !latestReportData.isEmpty()) {
					reportDate = (String) latestReportData.get("REPORT_DATE_STRING");
					timeperiod = (String) latestReportData.get("BRANCH_CODE");
					if ("YEARLY".equalsIgnoreCase(timeperiod)
							&& RT_MC_TABLE1_REPO.countByReportDateAndTimeperiod(reportDate, "QUARTERLY") > 0) {
						timeperiod = "QUARTERLY";
					}
					System.out.println("Latest Date: " + reportDate);
					System.out.println("Time Period: " + timeperiod);
				}
			}
		}

		if(reportDate == null || reportDate.isEmpty()) {
			reportDate="31-03-2026";
		}
		if (timeperiod == null) {
			timeperiod = "QUARTERLY";
		}
		md.addAttribute("REPORT_DATE", reportDate);
		md.addAttribute("timeperiod", timeperiod);
		String sessionId = req.getSession().getId();
		//System.out.println("Session ID : "+sessionId);
		
		if (("MGR".equals(ROLEID) || "SUP-ADM".equals(ROLEID) || "ADM-M".equals(ROLEID) || "ADM-C".equals(ROLEID))
				&& !"YES".equals(deptvalid)) {
			mgrsummary = "YES";
		}
		md.addAttribute("mgrscreen", mgrsummary);
		if ("bankinformation".equalsIgnoreCase(formmode) || formmode == null || "null".equalsIgnoreCase(formmode)) {
			if ("YES".equals(deptvalid)) {
				List<RT_MC_TABLE1_ENTITY> reportlist = RT_MC_TABLE1_REPO.findBybranchcode("DEPT");

				if (reportlist == null || reportlist.isEmpty()) {
					System.out.println("Report Date : " + reportDate);
					executeprocedure("RT_MC_TABLE1_PROCEDURE('" + reportDate + "', 'DEPT')");
					reportlist = RT_MC_TABLE1_REPO.findBybranchcode("DEPT");
				}
				
				System.out.println("size : " + reportlist.size());
				md.addAttribute("reportlist", reportlist);
				md.addAttribute("DEPARTMENTVALIDATION", "YES");
			} else {
		        if ("YES".equals(mgrsummary)) {
		        	formmode= "bankinformation";
					Map<String, Object> reportData = rT_MC_TABLE_Service.getManagerViewData(formmode,reportDate,timeperiod);
			        md.addAttribute("quarterDates", reportData.get("headerDates"));
			        md.addAttribute("reportRows", reportData.get("reportRows"));
			        md.addAttribute("yearDates", reportData.get("yearDates"));
		        }
		        
				List<RT_MC_TABLE1_ENTITY> reportlist = RT_MC_TABLE1_REPO.findByReportDateAndBranchCode(reportDate,timeperiod);
				System.out.println("size : " + reportlist.size());
				md.addAttribute("reportlist", reportlist);

				List<RT_MC_TABLE1_ENTITY> deptreportlist = RT_MC_TABLE1_REPO.findBybranchcode("DEPT");

				if ((deptreportlist == null || deptreportlist.isEmpty())
						&& (reportlist != null && !reportlist.isEmpty())) {
					System.out.println("Report Date : " + formatDate(reportlist.get(0).getREPORT_DATE()));
					executeprocedure(
							"RT_MC_TABLE1_PROCEDURE('" + formatDate(reportlist.get(0).getREPORT_DATE()) + "', 'DEPT')");
					deptreportlist = RT_MC_TABLE1_REPO.findBybranchcode("DEPT");
				}

				System.out.println("size : " + deptreportlist.size());
				if (deptreportlist != null && !deptreportlist.isEmpty()) {
				    md.addAttribute("deptreportlist", deptreportlist.get(0));
				}

				md.addAttribute("DEPARTMENTVALIDATION", "NO");
			}
			md.addAttribute("formmode", "bankinformation");
		}

		else if ("bankconsumers".equalsIgnoreCase(formmode)) {
			if ("YES".equals(deptvalid)) {
				List<RT_MC_TABLE2_1_ENTITY> reportlist1 = RT_MC_TABLE2_1_REPO.findBybranchcode("DEPT");
				List<RT_MC_TABLE2_2_ENTITY> reportlist2 = RT_MC_TABLE2_2_REPO.findBybranchcode("DEPT");

				if (reportlist1 == null || reportlist1.isEmpty()) {
					System.out.println("Report Date :" + reportDate);
					executeprocedure("RT_MC_TABLE2_PROCEDURE('" + reportDate + "', 'DEPT')");
					reportlist1 = RT_MC_TABLE2_1_REPO.findBybranchcode("DEPT");
					reportlist2 = RT_MC_TABLE2_2_REPO.findBybranchcode("DEPT");
				}
				
				md.addAttribute("reportlist1", reportlist1);
				md.addAttribute("reportlist2", reportlist2);
				md.addAttribute("DEPARTMENTVALIDATION", "YES");

			} else {
				 if ("YES".equals(mgrsummary)) {
						Map<String, Object> reportData = rT_MC_TABLE_Service.getManagerViewData(formmode,reportDate,timeperiod);
				        md.addAttribute("quarterDates", reportData.get("headerDates"));
				        md.addAttribute("reportRows", reportData.get("reportRows"));
				        md.addAttribute("yearDates", reportData.get("yearDates"));
			        }
				List<RT_MC_TABLE2_1_ENTITY> reportlist1 = RT_MC_TABLE2_1_REPO.findByReportDateAndBranchCode(reportDate,timeperiod);
				List<RT_MC_TABLE2_2_ENTITY> reportlist2 = RT_MC_TABLE2_2_REPO.findByReportDateAndBranchCode(reportDate,timeperiod);
				md.addAttribute("reportlist1", reportlist1);
				md.addAttribute("reportlist2", reportlist2);

				List<RT_MC_TABLE2_1_ENTITY> deptreportlist1 = RT_MC_TABLE2_1_REPO.findBybranchcode("DEPT");
				List<RT_MC_TABLE2_2_ENTITY> deptreportlist2 = RT_MC_TABLE2_2_REPO.findBybranchcode("DEPT");

				if ((deptreportlist1 == null || deptreportlist1.isEmpty())
						&& (reportlist1 != null && !reportlist1.isEmpty())) {
					 System.out.println("Report Date :"+formatDate(reportlist1.get(0).getREPORT_DATE()));
					executeprocedure("RT_MC_TABLE2_PROCEDURE('" + formatDate(reportlist1.get(0).getREPORT_DATE())
							+ "', 'DEPT')");
					deptreportlist1 = RT_MC_TABLE2_1_REPO.findBybranchcode("DEPT");
					deptreportlist2 = RT_MC_TABLE2_2_REPO.findBybranchcode("DEPT");
				}
				if (deptreportlist1 != null && !deptreportlist1.isEmpty() && deptreportlist2 != null && !deptreportlist2.isEmpty()) {
					md.addAttribute("deptreportlist", deptreportlist1.get(0));
					md.addAttribute("deptreportlist2", deptreportlist2.get(0));
				}
				
				md.addAttribute("DEPARTMENTVALIDATION", "NO");

			}

			md.addAttribute("formmode", "bankconsumers");
		}

		else if ("complaints".equalsIgnoreCase(formmode)) {

			if ("YES".equals(deptvalid)) {
				List<RT_MC_TABLE3_ENTITY> reportlist = RT_MC_TABLE3_REPO.findBybranchcode("DEPT");

				if (reportlist == null || reportlist.isEmpty()) {
					System.out.println("Report Date : " + reportDate);
					executeprocedure("RT_MC_TABLE3_PROCEDURE('" + reportDate + "', 'DEPT')");
					reportlist = RT_MC_TABLE3_REPO.findBybranchcode("DEPT");
				}
				
				System.out.println("size : " + reportlist.size());
				md.addAttribute("reportlist", reportlist);
				md.addAttribute("DEPARTMENTVALIDATION", "YES");
			} else {
				if ("YES".equals(mgrsummary)) {
					Map<String, Object> reportData = rT_MC_TABLE_Service.getManagerViewData(formmode,reportDate,timeperiod);
			        md.addAttribute("quarterDates", reportData.get("headerDates"));
			        md.addAttribute("reportRows", reportData.get("reportRows"));
			        md.addAttribute("yearDates", reportData.get("yearDates"));
		        }
				List<RT_MC_TABLE3_ENTITY> reportlist = RT_MC_TABLE3_REPO.findByReportDateAndBranchCode(reportDate,timeperiod);
				 System.out.println("Branch : " + branch);
				 System.out.println("TABLE3 Size : " + reportlist.size());

				md.addAttribute("reportlist", reportlist);

				List<RT_MC_TABLE3_ENTITY> deptreportlist = RT_MC_TABLE3_REPO.findBybranchcode("DEPT");

				if ((deptreportlist == null || deptreportlist.isEmpty())
						&& (reportlist != null && !reportlist.isEmpty())) {
					System.out.println("Report Date : " + formatDate(reportlist.get(0).getREPORT_DATE()));
					executeprocedure(
							"RT_MC_TABLE3_PROCEDURE('" + formatDate(reportlist.get(0).getREPORT_DATE()) + "', 'DEPT')");
					deptreportlist = RT_MC_TABLE3_REPO.findBybranchcode("DEPT");
				}

				System.out.println("size : " + deptreportlist.size());
				if (deptreportlist != null && !deptreportlist.isEmpty()) {
				    md.addAttribute("deptreportlist", deptreportlist.get(0));
				}

				md.addAttribute("DEPARTMENTVALIDATION", "NO");

			}
			md.addAttribute("formmode", "complaints");
		} else if ("retailproducts".equalsIgnoreCase(formmode)) {

			if ("YES".equals(deptvalid)) {
				List<RT_MC_TABLE4_1_ENTITY> reportlist1 = RT_MC_TABLE4_1_REPO.findBybranchcode("DEPT");
				List<RT_MC_TABLE4_2_ENTITY> reportlist2 = RT_MC_TABLE4_2_REPO.findBybranchcode("DEPT");

				if (reportlist1 == null || reportlist1.isEmpty()) {
					System.out.println("Report Date : " + reportDate);
					executeprocedure("RT_MC_TABLE4_PROCEDURE('" + reportDate + "', 'DEPT')");
					reportlist1 = RT_MC_TABLE4_1_REPO.findBybranchcode("DEPT");
					reportlist2 = RT_MC_TABLE4_2_REPO.findBybranchcode("DEPT");
				}

				md.addAttribute("reportlist", reportlist1);
				md.addAttribute("reportlist1", reportlist2);
				md.addAttribute("DEPARTMENTVALIDATION", "YES");

			} else {
				if ("YES".equals(mgrsummary)) {
					Map<String, Object> reportData = rT_MC_TABLE_Service.getManagerViewData(formmode,reportDate,timeperiod);
			        md.addAttribute("quarterDates", reportData.get("headerDates"));
			        md.addAttribute("reportRows", reportData.get("reportRows"));
			        md.addAttribute("yearDates", reportData.get("yearDates"));
		        }
				List<RT_MC_TABLE4_1_ENTITY> reportlist = RT_MC_TABLE4_1_REPO.findByReportDateAndBranchCode(reportDate,timeperiod);
				 System.out.println("Branch : " + branch);
				 System.out.println("TABLE4 Size : " + reportlist.size());
				List<RT_MC_TABLE4_2_ENTITY> reportlist1 = RT_MC_TABLE4_2_REPO.findByReportDateAndBranchCode(reportDate,timeperiod);
				md.addAttribute("reportlist", reportlist);
				md.addAttribute("reportlist1", reportlist1);

				List<RT_MC_TABLE4_1_ENTITY> deptreportlist1 = RT_MC_TABLE4_1_REPO.findBybranchcode("DEPT");
				List<RT_MC_TABLE4_2_ENTITY> deptreportlist2 = RT_MC_TABLE4_2_REPO.findBybranchcode("DEPT");

				if ((deptreportlist1 == null || deptreportlist1.isEmpty())
						&& (reportlist != null && !reportlist.isEmpty())) {
					 System.out.println("Report Date : "+formatDate(reportlist.get(0).getREPORT_DATE()));
					executeprocedure("RT_MC_TABLE4_PROCEDURE('" + formatDate(reportlist.get(0).getREPORT_DATE())
							+ "', 'DEPT')");
					deptreportlist1 = RT_MC_TABLE4_1_REPO.findBybranchcode("DEPT");
					deptreportlist2 = RT_MC_TABLE4_2_REPO.findBybranchcode("DEPT");
				}

				if (deptreportlist1 != null && !deptreportlist1.isEmpty() && deptreportlist2 != null && !deptreportlist2.isEmpty()) {
					md.addAttribute("deptreportlist", deptreportlist1.get(0));
					md.addAttribute("deptreportlist2", deptreportlist2.get(0));
				}
				md.addAttribute("DEPARTMENTVALIDATION", "NO");

			}
			md.addAttribute("formmode", "retailproducts");
		} else if ("bankemployee".equalsIgnoreCase(formmode)) {
			if ("YES".equals(deptvalid)) {
				List<RT_MC_TABLE5_ENTITY> reportlist = RT_MC_TABLE5_REPO.findBybranchcode("DEPT");

				if (reportlist == null || reportlist.isEmpty()) {
					System.out.println("Report Date : " + reportDate);
					executeprocedure("RT_MC_TABLE5_PROCEDURE('" + reportDate + "', 'DEPT')");
					reportlist = RT_MC_TABLE5_REPO.findBybranchcode("DEPT");
				}

				System.out.println("size : " + reportlist.size());
				md.addAttribute("reportlist", reportlist);
				md.addAttribute("DEPARTMENTVALIDATION", "YES");
			} else {
				if ("YES".equals(mgrsummary)) {
					Map<String, Object> reportData = rT_MC_TABLE_Service.getManagerViewData(formmode,reportDate,timeperiod);
			        md.addAttribute("quarterDates", reportData.get("headerDates"));
			        md.addAttribute("reportRows", reportData.get("reportRows"));
			        md.addAttribute("yearDates", reportData.get("yearDates"));
		        }
				List<RT_MC_TABLE5_ENTITY> reportlist = RT_MC_TABLE5_REPO.findByReportDateAndBranchCode(reportDate,timeperiod);
				 System.out.println("size : " + reportlist.size());
				md.addAttribute("reportlist", reportlist);

				List<RT_MC_TABLE5_ENTITY> deptreportlist = RT_MC_TABLE5_REPO.findBybranchcode("DEPT");

				if ((deptreportlist == null || deptreportlist.isEmpty())
						&& (reportlist != null && !reportlist.isEmpty())) {
					 System.out.println("Report Date : " +
					 formatDate(reportlist.get(0).getREPORT_DATE()));
					executeprocedure(
							"RT_MC_TABLE5_PROCEDURE('" + formatDate(reportlist.get(0).getREPORT_DATE()) + "', 'DEPT')");
					deptreportlist = RT_MC_TABLE5_REPO.findBybranchcode("DEPT");
				}

				 System.out.println("size : " + deptreportlist.size());
				if (deptreportlist != null && !deptreportlist.isEmpty()) {
				    md.addAttribute("deptreportlist", deptreportlist.get(0));
				}

				md.addAttribute("DEPARTMENTVALIDATION", "NO");
			}

			md.addAttribute("formmode", "bankemployee");
		} else if ("trainings".equalsIgnoreCase(formmode)) {
			if ("YES".equals(deptvalid)) {
				List<RT_MC_TABLE6_ENTITY> reportlist = RT_MC_TABLE6_REPO.findBybranchcode("DEPT");
				if (reportlist == null || reportlist.isEmpty()) {
					System.out.println("Report Date : " + reportDate);
					executeprocedure("RT_MC_TABLE6_PROCEDURE('" + reportDate + "', 'DEPT')");
					reportlist = RT_MC_TABLE6_REPO.findBybranchcode("DEPT");
				}
				System.out.println("size : " + reportlist.size());
				md.addAttribute("reportlist", reportlist);
				md.addAttribute("DEPARTMENTVALIDATION", "YES");
			} else {
				if ("YES".equals(mgrsummary)) {
					Map<String, Object> reportData = rT_MC_TABLE_Service.getManagerViewData(formmode,reportDate,timeperiod);
			        md.addAttribute("quarterDates", reportData.get("headerDates"));
			        md.addAttribute("reportRows", reportData.get("reportRows"));
			        md.addAttribute("yearDates", reportData.get("yearDates"));
		        }
				List<RT_MC_TABLE6_ENTITY> reportlist = RT_MC_TABLE6_REPO.findByReportDateAndBranchCode(reportDate,timeperiod);
				System.out.println("size : " + reportlist.size());
				md.addAttribute("reportlist", reportlist);

				List<RT_MC_TABLE6_ENTITY> deptreportlist = RT_MC_TABLE6_REPO.findBybranchcode("DEPT");

				if ((deptreportlist == null || deptreportlist.isEmpty())
						&& (reportlist != null && !reportlist.isEmpty())) {
					 System.out.println("Report Date : " +
					 formatDate(reportlist.get(0).getREPORT_DATE()));
					executeprocedure(
							"RT_MC_TABLE6_PROCEDURE('" + formatDate(reportlist.get(0).getREPORT_DATE()) + "', 'DEPT')");
					deptreportlist = RT_MC_TABLE6_REPO.findBybranchcode("DEPT");
				}

				 System.out.println("size : " + deptreportlist.size());
				if (deptreportlist != null && !deptreportlist.isEmpty()) {
				    md.addAttribute("deptreportlist", deptreportlist.get(0));
				}

				md.addAttribute("DEPARTMENTVALIDATION", "NO");
			}

			md.addAttribute("formmode", "trainings");
		} else if ("additionalinformation".equalsIgnoreCase(formmode)) {

			if ("YES".equals(deptvalid)) {
				List<RT_MC_TABLE7_1_ENTITY> reportlist1 = RT_MC_TABLE7_1_REPO.findBybranchcode("DEPT");
				List<RT_MC_TABLE7_2_ENTITY> reportlist2 = RT_MC_TABLE7_2_REPO.findBybranchcode("DEPT");

				if (reportlist1 == null || reportlist1.isEmpty()) {
					System.out.println("Report Date : " + reportDate);
					executeprocedure("RT_MC_TABLE7_PROCEDURE('" + reportDate + "', 'DEPT')");
					reportlist1 = RT_MC_TABLE7_1_REPO.findBybranchcode("DEPT");
					reportlist2 = RT_MC_TABLE7_2_REPO.findBybranchcode("DEPT");
				}
				
				md.addAttribute("reportlist1", reportlist1);
				md.addAttribute("reportlist2", reportlist2);
				md.addAttribute("DEPARTMENTVALIDATION", "YES");

			} else {
				if ("YES".equals(mgrsummary)) {
					Map<String, Object> reportData = rT_MC_TABLE_Service.getManagerViewData(formmode,reportDate,timeperiod);
			        md.addAttribute("quarterDates", reportData.get("headerDates"));
			        md.addAttribute("reportRows", reportData.get("reportRows"));
			        md.addAttribute("yearDates", reportData.get("yearDates"));
		        }
				List<RT_MC_TABLE7_1_ENTITY> reportlist1 = RT_MC_TABLE7_1_REPO.findByReportDateAndBranchCode(reportDate,timeperiod);
				List<RT_MC_TABLE7_2_ENTITY> reportlist2 = RT_MC_TABLE7_2_REPO.findByReportDateAndBranchCode(reportDate,timeperiod);
				md.addAttribute("reportlist1", reportlist1);
				md.addAttribute("reportlist2", reportlist2);

				List<RT_MC_TABLE7_1_ENTITY> deptreportlist1 = RT_MC_TABLE7_1_REPO.findBybranchcode("DEPT");
				List<RT_MC_TABLE7_2_ENTITY> deptreportlist2 = RT_MC_TABLE7_2_REPO.findBybranchcode("DEPT");

				if ((deptreportlist1 == null || deptreportlist1.isEmpty())
						&& (reportlist1 != null && !reportlist1.isEmpty())) {
					 System.out.println("Report Date :	 "+formatDate(reportlist1.get(0).getREPORT_DATE()));
					executeprocedure("RT_MC_TABLE7_PROCEDURE('" + formatDate(reportlist1.get(0).getREPORT_DATE())
							+ "', 'DEPT')");
					deptreportlist1 = RT_MC_TABLE7_1_REPO.findBybranchcode("DEPT");
					deptreportlist2 = RT_MC_TABLE7_2_REPO.findBybranchcode("DEPT");
				}

				if (deptreportlist1 != null && !deptreportlist1.isEmpty() && deptreportlist2 != null && !deptreportlist2.isEmpty()) {
					md.addAttribute("deptreportlist", deptreportlist1.get(0));
					md.addAttribute("deptreportlist2", deptreportlist2.get(0));
				}
				md.addAttribute("DEPARTMENTVALIDATION", "NO");

			}
			md.addAttribute("formmode", "additionalinformation");
		} else if ("islamicbanking".equalsIgnoreCase(formmode)) {

			if ("YES".equals(deptvalid)) {
				List<RT_MC_TABLE8_ENTITY> reportlist = RT_MC_TABLE8_REPO.findBybranchcode("DEPT");

				if (reportlist == null || reportlist.isEmpty()) {
					System.out.println("Report Date : " + reportDate);
					executeprocedure("RT_MC_TABLE8_PROCEDURE('" + reportDate + "', 'DEPT')");
					reportlist = RT_MC_TABLE8_REPO.findBybranchcode("DEPT");
				}

				System.out.println("size : " + reportlist.size());
				md.addAttribute("reportlist", reportlist);
				md.addAttribute("DEPARTMENTVALIDATION", "YES");
			} else {
				if ("YES".equals(mgrsummary)) {
					Map<String, Object> reportData = rT_MC_TABLE_Service.getManagerViewData(formmode,reportDate,timeperiod);
			        md.addAttribute("quarterDates", reportData.get("headerDates"));
			        md.addAttribute("reportRows", reportData.get("reportRows"));
			        md.addAttribute("yearDates", reportData.get("yearDates"));
		        }
				List<RT_MC_TABLE8_ENTITY> reportlist = RT_MC_TABLE8_REPO.findByReportDateAndBranchCode(reportDate,timeperiod);
				 System.out.println("size : " + reportlist.size());
				md.addAttribute("reportlist", reportlist);

				List<RT_MC_TABLE8_ENTITY> deptreportlist = RT_MC_TABLE8_REPO.findBybranchcode("DEPT");

				if ((deptreportlist == null || deptreportlist.isEmpty())
						&& (reportlist != null && !reportlist.isEmpty())) {
					 System.out.println("Report Date : " +					 formatDate(reportlist.get(0).getREPORT_DATE()));
					executeprocedure(
							"RT_MC_TABLE8_PROCEDURE('" + formatDate(reportlist.get(0).getREPORT_DATE()) + "', 'DEPT')");
					deptreportlist = RT_MC_TABLE8_REPO.findBybranchcode("DEPT");
				}

				 System.out.println("size : " + deptreportlist.size());
				if (deptreportlist != null && !deptreportlist.isEmpty()) {
				    md.addAttribute("deptreportlist", deptreportlist.get(0));
				}

				md.addAttribute("DEPARTMENTVALIDATION", "NO");
			}

			md.addAttribute("formmode", "islamicbanking");
		} else if ("conductcultureassessment".equalsIgnoreCase(formmode)) {
			if ("YES".equals(deptvalid)) {
				List<RT_MC_TABLE9_ENTITY> reportlist = RT_MC_TABLE9_REPO.findBybranchcode("DEPT");

				if (reportlist == null || reportlist.isEmpty()) {
					System.out.println("Report Date : " + reportDate);
					executeprocedure("RT_MC_TABLE9_PROCEDURE('" + reportDate + "', 'DEPT')");
					reportlist = RT_MC_TABLE9_REPO.findBybranchcode("DEPT");
				}
				
				System.out.println("size : " + reportlist.size());
				md.addAttribute("reportlist", reportlist);
				md.addAttribute("DEPARTMENTVALIDATION", "YES");
			} else {
				List<RT_MC_TABLE9_ENTITY> reportlist = RT_MC_TABLE9_REPO.findByReportDateAndBranchCode(reportDate,timeperiod);
				 System.out.println("size : " + reportlist.size());
				md.addAttribute("reportlist", reportlist);

				List<RT_MC_TABLE9_ENTITY> deptreportlist = RT_MC_TABLE9_REPO.findBybranchcode("DEPT");

				if ((deptreportlist == null || deptreportlist.isEmpty())
						&& (reportlist != null && !reportlist.isEmpty())) {
					 System.out.println("Report Date : " +					 formatDate(reportlist.get(0).getREPORT_DATE()));
					executeprocedure(
							"RT_MC_TABLE9_PROCEDURE('" + formatDate(reportlist.get(0).getREPORT_DATE()) + "', 'DEPT')");
					deptreportlist = RT_MC_TABLE9_REPO.findBybranchcode("DEPT");
				}

				 System.out.println("size : " + deptreportlist.size());
				if (deptreportlist != null && !deptreportlist.isEmpty()) {
				    md.addAttribute("deptreportlist", deptreportlist.get(0));
				}

				md.addAttribute("DEPARTMENTVALIDATION", "NO");
			}

			md.addAttribute("formmode", "conductcultureassessment");
		}
		//}
		mcCellAccessService.hideOtherDepartments(md, mcCellAccessService.forSession(req.getSession(), resolvedMode),
				"reportlist", "reportlist1", "reportlist2");
		return "RBS_MC_Reports";
	}
	public static String formatDate(Date date) {
        SimpleDateFormat formatter = new SimpleDateFormat("dd-MM-yyyy");
        return formatter.format(date);
    }

	
	public void executeprocedure(String procString) {        
        String sql = "{call " + procString + "}";         
        jdbcTemplate.execute(sql);
    }


	@PostMapping("/saveMcReport_bankinformation")
	@ResponseBody
	public ResponseEntity<String> saveReport_bankinformation(@ModelAttribute RT_MC_TABLE1_ENTITY reportData,
			HttpServletRequest req) {

		try {
			System.out.println("branch: " + reportData.getBRANCH_CODE());
			String userid = (String) req.getSession().getAttribute("USERID");
			rT_MC_TABLE_Service.MC_TABLE1_Modify(reportData);
			reportData.setMODIFY_USERID(userid);
			RT_MC_TABLE1_REPO.save(reportData);
			return ResponseEntity.ok("Success");
		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Error saving data");
		}
	}

	@PostMapping("/verifyMcReport_bankinformation")
	@ResponseBody
	public ResponseEntity<String> verifyReport_bankinformation(@ModelAttribute RT_MC_TABLE1_ENTITY reportData,
			HttpServletRequest req) {
		try {
			String userid = (String) req.getSession().getAttribute("USERID");
			if (reportData.getMODIFY_USERID() == userid || userid.equals(reportData.getMODIFY_USERID())) {
				return ResponseEntity.status(500).body("Same User can not Verify");
			} else {
				reportData.setVERIFY_FLG("Y");
				reportData.setVERIFY_USERID(userid);
				auditService.createBusinessAudit(reportData.getREPORT_DATE() + " - " + reportData.getBRANCH_CODE(), "VERIFY", "RBS_MC_TABLE1_Bank_Information", null,"RT_MC_TABLE1");
				RT_MC_TABLE1_REPO.save(reportData);
				return ResponseEntity.ok("Verified");
			}
		} catch (Exception e) {
			return ResponseEntity.status(500).body("Error verifying data");
		}
	}

	@PostMapping("/saveMcReport_bankconsumers")
	@ResponseBody
	public ResponseEntity<String> saveReport_bankconsumers(@ModelAttribute RT_MC_TABLE2_1_ENTITY reportData1,
			RT_MC_TABLE2_2_ENTITY reportData2, HttpServletRequest req) {

		try {
			System.out.println("branch: " + reportData1.getBRANCH_CODE());
			String userid = (String) req.getSession().getAttribute("USERID");
			rT_MC_TABLE_Service.MC_TABLE2_1_Modify(reportData1);
			rT_MC_TABLE_Service.MC_TABLE2_2_Modify(reportData2);
			reportData1.setMODIFY_USERID(userid);
			reportData2.setMODIFY_USERID(userid);
			RT_MC_TABLE2_1_REPO.save(reportData1);
			RT_MC_TABLE2_2_REPO.save(reportData2);
			return ResponseEntity.ok("Success");

		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Error saving data");
		}
	}

	@PostMapping("/verifyMcReport_bankconsumers")
	@ResponseBody
	public ResponseEntity<String> verifyReport_bankconsumers(@ModelAttribute RT_MC_TABLE2_1_ENTITY reportData1,
			RT_MC_TABLE2_2_ENTITY reportData2, HttpServletRequest req) {
		try {
			String userid = (String) req.getSession().getAttribute("USERID");
			if (reportData1.getMODIFY_USERID() == userid || userid.equals(reportData1.getMODIFY_USERID())) {
				return ResponseEntity.status(500).body("Same User can not Verify");
			} else {
				reportData1.setVERIFY_FLG("Y");
				reportData1.setVERIFY_USERID(userid);
				reportData2.setVERIFY_FLG("Y");
				reportData2.setVERIFY_USERID(userid);
				auditService.createBusinessAudit(reportData1.getREPORT_DATE() + " - " + reportData1.getBRANCH_CODE(), "VERIFY", "RBS_MC_TABLE2_Bank_Consumers", null,"RT_MC_TABLE2_1");
				auditService.createBusinessAudit(reportData2.getREPORT_DATE() + " - " + reportData2.getBRANCH_CODE(), "VERIFY", "RBS_MC_TABLE2_Bank_Consumers", null,"RT_MC_TABLE2_2");
				RT_MC_TABLE2_1_REPO.save(reportData1);
				RT_MC_TABLE2_2_REPO.save(reportData2);
				return ResponseEntity.ok("Verified");
			}
		} catch (Exception e) {
			return ResponseEntity.status(500).body("Error verifying data");
		}
	}

	@PostMapping("/saveMcReport_bankemployee")
	@ResponseBody
	public ResponseEntity<String> saveReport_bankemployee(@ModelAttribute RT_MC_TABLE5_ENTITY reportData,
			HttpServletRequest req) {

		try {
			System.out.println("branch: " + reportData.getBRANCH_CODE());
			String userid = (String) req.getSession().getAttribute("USERID");
			reportData.setMODIFY_USERID(userid);
			rT_MC_TABLE_Service.MC_TABLE5_Modify(reportData);
			RT_MC_TABLE5_REPO.save(reportData);

			return ResponseEntity.ok("Success");

		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Error saving data");
		}
	}

	@PostMapping("/verifyMcReport_bankemployee")
	@ResponseBody
	public ResponseEntity<String> verifyReport_bankemployee(@ModelAttribute RT_MC_TABLE5_ENTITY reportData,
			HttpServletRequest req) {
		try {
			String userid = (String) req.getSession().getAttribute("USERID");
			if (reportData.getMODIFY_USERID() == userid || userid.equals(reportData.getMODIFY_USERID())) {
				return ResponseEntity.status(500).body("Same User can not Verify");
			} else {
				reportData.setVERIFY_FLG("Y");
				reportData.setVERIFY_USERID(userid);
				auditService.createBusinessAudit(reportData.getREPORT_DATE() + " - " + reportData.getBRANCH_CODE(), "VERIFY", "RBS_MC_TABLE5_Bank_Employee", null,"RT_MC_TABLE5");
				RT_MC_TABLE5_REPO.save(reportData);
				return ResponseEntity.ok("Verified");
			}
		} catch (Exception e) {
			return ResponseEntity.status(500).body("Error verifying data");
		}
	}

	@PostMapping("/saveMcReport_trainings")
	@ResponseBody
	public ResponseEntity<String> saveReport_trainings(@ModelAttribute RT_MC_TABLE6_ENTITY reportData,
			HttpServletRequest req) {

		try {
			System.out.println("branch: " + reportData.getBRANCH_CODE());
			String userid = (String) req.getSession().getAttribute("USERID");
			reportData.setMODIFY_USERID(userid);
			rT_MC_TABLE_Service.MC_TABLE6_Modify(reportData);
			RT_MC_TABLE6_REPO.save(reportData);

			return ResponseEntity.ok("Success");

		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Error saving data");
		}
	}

	@PostMapping("/verifyMcReport_trainings")
	@ResponseBody
	public ResponseEntity<String> verifyReport_trainings(@ModelAttribute RT_MC_TABLE6_ENTITY reportData,
			HttpServletRequest req) {
		try {
			String userid = (String) req.getSession().getAttribute("USERID");
			if (reportData.getMODIFY_USERID() == userid || userid.equals(reportData.getMODIFY_USERID())) {
				return ResponseEntity.status(500).body("Same User can not Verify");
			} else {
				reportData.setVERIFY_FLG("Y");
				reportData.setVERIFY_USERID(userid);
				auditService.createBusinessAudit(reportData.getREPORT_DATE() + " - " + reportData.getBRANCH_CODE(), "VERIFY", "RBS_MC_TABLE6_Trainings", null,"RT_MC_TABLE6");
				RT_MC_TABLE6_REPO.save(reportData);
				return ResponseEntity.ok("Verified");
			}
		} catch (Exception e) {
			return ResponseEntity.status(500).body("Error verifying data");
		}
	}
	

	@PostMapping("/saveMcReport_complaints")
	@ResponseBody
	public ResponseEntity<String> saveReport_complaints(@ModelAttribute RT_MC_TABLE3_ENTITY reportData,
			HttpServletRequest req) {
		try {
			System.out.println("branch: " + reportData.getBRANCH_CODE());
			String userid = (String) req.getSession().getAttribute("USERID");
			reportData.setMODIFY_USERID(userid);
			rT_MC_TABLE_Service.MC_TABLE3_Modify(reportData);
			RT_MC_TABLE3_REPO.save(reportData);
			return ResponseEntity.ok("Success");
		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Error saving data");
		}
	}

	@PostMapping("/verifyMcReport_complaints")
	@ResponseBody
	public ResponseEntity<String> verifyReport_complaints(@ModelAttribute RT_MC_TABLE3_ENTITY reportData,
			HttpServletRequest req) {
		try {
			String userid = (String) req.getSession().getAttribute("USERID");
			if (reportData.getMODIFY_USERID() == userid || userid.equals(reportData.getMODIFY_USERID())) {
				return ResponseEntity.status(500).body("Same User can not Verify");
			} else {
				reportData.setVERIFY_FLG("Y");
				reportData.setVERIFY_USERID(userid);
				auditService.createBusinessAudit(reportData.getREPORT_DATE() + " - " + reportData.getBRANCH_CODE(), "VERIFY", "RBS_MC_TABLE3_Complaints", null,"RT_MC_TABLE3");
				RT_MC_TABLE3_REPO.save(reportData);
				return ResponseEntity.ok("Verified");
			}
		} catch (Exception e) {
			return ResponseEntity.status(500).body("Error verifying data");
		}
	}
	
	@PostMapping("/saveMcReport_retailproducts")
	@ResponseBody
	public ResponseEntity<String> saveReport_retailproducts(@ModelAttribute RT_MC_TABLE4_1_ENTITY reportData1,
			RT_MC_TABLE4_2_ENTITY reportData2, HttpServletRequest req) {

		try {
			System.out.println("branch: " + reportData1.getBRANCH_CODE());
			System.out.println("R6_BANK: " + reportData1.getR6_BANK());
			String userid = (String) req.getSession().getAttribute("USERID");
			rT_MC_TABLE_Service.MC_TABLE4_1_Modify(reportData1);
			rT_MC_TABLE_Service.MC_TABLE4_2_Modify(reportData2);
			reportData1.setMODIFY_USERID(userid);
			reportData2.setMODIFY_USERID(userid);
			RT_MC_TABLE4_1_REPO.save(reportData1);
			RT_MC_TABLE4_2_REPO.save(reportData2);
			return ResponseEntity.ok("Success");

		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Error saving data");
		}
	}

	@PostMapping("/verifyMcReport_retailproducts")
	@ResponseBody
	public ResponseEntity<String> verifyReport_retailproducts(@ModelAttribute RT_MC_TABLE4_1_ENTITY reportData1,
			RT_MC_TABLE4_2_ENTITY reportData2, HttpServletRequest req) {
		try {
			String userid = (String) req.getSession().getAttribute("USERID");
			if (reportData1.getMODIFY_USERID() == userid || userid.equals(reportData1.getMODIFY_USERID())) {
				return ResponseEntity.status(500).body("Same User can not Verify");
			} else {
				reportData1.setVERIFY_FLG("Y");
				reportData1.setVERIFY_USERID(userid);
				reportData2.setVERIFY_FLG("Y");
				reportData2.setVERIFY_USERID(userid);
				auditService.createBusinessAudit(reportData1.getREPORT_DATE() + " - " + reportData1.getBRANCH_CODE(), "VERIFY", "RBS_MC_TABLE4_Retail_Products", null,"RT_MC_TABLE4_1");
				auditService.createBusinessAudit(reportData2.getREPORT_DATE() + " - " + reportData2.getBRANCH_CODE(), "VERIFY", "RBS_MC_TABLE4_Retail_Products", null,"RT_MC_TABLE2_2");
				RT_MC_TABLE4_1_REPO.save(reportData1);
				RT_MC_TABLE4_2_REPO.save(reportData2);

				return ResponseEntity.ok("Verified");
			}
		} catch (Exception e) {
			return ResponseEntity.status(500).body("Error verifying data");
		}
	}
	
	@PostMapping("/saveMcReport_islamicbanking")
	@ResponseBody
	public ResponseEntity<String> saveReport_islamicbanking(@ModelAttribute RT_MC_TABLE8_ENTITY reportData,
			HttpServletRequest req) {

		try {
			System.out.println("branch: " + reportData.getBRANCH_CODE());
			String userid = (String) req.getSession().getAttribute("USERID");
			reportData.setMODIFY_USERID(userid);
			rT_MC_TABLE_Service.MC_TABLE8_Modify(reportData);
			RT_MC_TABLE8_REPO.save(reportData);
			return ResponseEntity.ok("Success");
		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Error saving data");
		}
	}

	@PostMapping("/verifyMcReport_islamicbanking")
	@ResponseBody
	public ResponseEntity<String> verifyReport_islamicbanking(@ModelAttribute RT_MC_TABLE8_ENTITY reportData,
			HttpServletRequest req) {
		try {
			String userid = (String) req.getSession().getAttribute("USERID");
			if (reportData.getMODIFY_USERID() == userid || userid.equals(reportData.getMODIFY_USERID())) {
				return ResponseEntity.status(500).body("Same User can not Verify");
			} else {
				reportData.setVERIFY_FLG("Y");
				reportData.setVERIFY_USERID(userid);
				auditService.createBusinessAudit(reportData.getREPORT_DATE() + " - " + reportData.getBRANCH_CODE(), "VERIFY", "RBS_MC_TABLE8_Islamic_Banking", null,"RT_MC_TABLE8");
				RT_MC_TABLE8_REPO.save(reportData);
				return ResponseEntity.ok("Verified");
			}
		} catch (Exception e) {
			return ResponseEntity.status(500).body("Error verifying data");
		}
	}
	@PostMapping("/saveMcReport_additionalinformation")
	@ResponseBody
	public ResponseEntity<String> saveReport_additionalinformation(@ModelAttribute RT_MC_TABLE7_1_ENTITY reportData1,
			RT_MC_TABLE7_2_ENTITY reportData2, HttpServletRequest req) {

		try {
			System.out.println("branch: " + reportData1.getBRANCH_CODE());
			String userid = (String) req.getSession().getAttribute("USERID");
			rT_MC_TABLE_Service.MC_TABLE7_1_Modify(reportData1);
			rT_MC_TABLE_Service.MC_TABLE7_2_Modify(reportData2);
			reportData1.setMODIFY_USERID(userid);
			reportData2.setMODIFY_USERID(userid);
			RT_MC_TABLE7_1_REPO.save(reportData1);
			RT_MC_TABLE7_2_REPO.save(reportData2);
			return ResponseEntity.ok("Success");

		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Error saving data");
		}
	}

	@PostMapping("/verifyMcReport_additionalinformation")
	@ResponseBody
	public ResponseEntity<String> verifyReport_additionalinformation(@ModelAttribute RT_MC_TABLE7_1_ENTITY reportData1,
			RT_MC_TABLE7_2_ENTITY reportData2, HttpServletRequest req) {
		try {
			String userid = (String) req.getSession().getAttribute("USERID");
			if (reportData1.getMODIFY_USERID() == userid || userid.equals(reportData1.getMODIFY_USERID())) {
				return ResponseEntity.status(500).body("Same User can not Verify");
			} else {
				reportData1.setVERIFY_FLG("Y");
				reportData1.setVERIFY_USERID(userid);
				reportData2.setVERIFY_FLG("Y");
				reportData2.setVERIFY_USERID(userid);
				auditService.createBusinessAudit(reportData1.getREPORT_DATE() + " - " + reportData1.getBRANCH_CODE(), "VERIFY", "RBS_MC_TABLE7_Additional_Information", null,"RT_MC_TABLE7_1");
				auditService.createBusinessAudit(reportData2.getREPORT_DATE() + " - " + reportData2.getBRANCH_CODE(), "VERIFY", "RBS_MC_TABLE7_Additional_Information", null,"RT_MC_TABLE7_2");
				RT_MC_TABLE7_1_REPO.save(reportData1);
				RT_MC_TABLE7_2_REPO.save(reportData2);
				return ResponseEntity.ok("Verified");
			}
		} catch (Exception e) {
			return ResponseEntity.status(500).body("Error verifying data");
		}
	}
	@PostMapping("/saveMcReport_conductcultureassessment")
	@ResponseBody
	public ResponseEntity<String> saveReport_conductcultureassessment(@ModelAttribute RT_MC_TABLE9_ENTITY reportData,
			HttpServletRequest req) {

		try {
			System.out.println("branch: " + reportData.getBRANCH_CODE());
			String userid = (String) req.getSession().getAttribute("USERID");
			reportData.setMODIFY_USERID(userid);
			rT_MC_TABLE_Service.MC_TABLE9_Modify(reportData);
			RT_MC_TABLE9_REPO.save(reportData);
			return ResponseEntity.ok("Success");
		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Error saving data");
		}
	}

	@PostMapping("/verifyMcReport_conductcultureassessment")
	@ResponseBody
	public ResponseEntity<String> verifyReport_conductcultureassessment(@ModelAttribute RT_MC_TABLE9_ENTITY reportData,
			HttpServletRequest req) {
		try {
			String userid = (String) req.getSession().getAttribute("USERID");
			if (reportData.getMODIFY_USERID() == userid || userid.equals(reportData.getMODIFY_USERID())) {
				return ResponseEntity.status(500).body("Same User can not Verify");
			} else {
				reportData.setVERIFY_FLG("Y");
				reportData.setVERIFY_USERID(userid);
				auditService.createBusinessAudit(reportData.getREPORT_DATE() + " - " + reportData.getBRANCH_CODE(), "VERIFY", "RBS_MC_TABLE9_Conduct_Culture_Assessment", null,"RT_MC_TABLE9");
				RT_MC_TABLE9_REPO.save(reportData);
				return ResponseEntity.ok("Verified");
			}
		} catch (Exception e) {
			return ResponseEntity.status(500).body("Error verifying data");
		}
	}
	
	private final Map<String, byte[]> newTaskFileStore = new ConcurrentHashMap<>();
	private final Map<String, Integer> newTaskProgress = new ConcurrentHashMap<>();
	private final Map<String, String> newTaskError = new ConcurrentHashMap<>();

	@GetMapping("/startMcReportJob")
	@ResponseBody
	public String startMcReportJob(@RequestParam("branch") String branch, @RequestParam("formmode") String formmode,
			@RequestParam("reportDate") String reportDate, @RequestParam("isConsolidated") String isConsolidated,
			@RequestParam(value = "reportOption", required = false) String reportOption,
			@RequestParam(value = "selectedDepartments", required = false) String selectedDepartments,
			@RequestParam(value = "specialValues", required = false) String specialValues,@RequestParam(value = "tableNames", required = false) String tableNames,
			HttpServletRequest req) {
		boolean adminDownload = !"NO".equalsIgnoreCase(isConsolidated) || "DEPT".equalsIgnoreCase(branch)
				|| !mcsoNz(reportOption).trim().isEmpty() || !mcsoNz(specialValues).trim().isEmpty();
		if (adminDownload && !hasMappingAdminAccess(req)) {
			throw new ResponseStatusException(HttpStatus.FORBIDDEN, "Access denied");
		}
		String jobId = UUID.randomUUID().toString();
		newTaskProgress.put(jobId, 0);
		logger.info(
				"MC download accepted jobId={} formmode={} reportDate={} branch={} consolidated={} reportOption={} departments={} specialValues={} tables={}",
				new Object[] { jobId, formmode, reportDate, branch, isConsolidated, reportOption, selectedDepartments, specialValues, tableNames });
		String userid = (String) req.getSession().getAttribute("USERID");
		ServletRequestAttributes attr = (ServletRequestAttributes) RequestContextHolder.getRequestAttributes();
		new Thread(() -> {
			try {
				logger.info("MC download thread started jobId={}", jobId);
				byte[] fileData = rT_MC_TABLE_Service.generateReportFile(branch, jobId, newTaskProgress, formmode,
						reportDate, userid, attr, isConsolidated, reportOption, selectedDepartments, specialValues, tableNames);
				logger.info("MC download thread finished jobId={} formmode={} bytes={}",
						new Object[] { jobId, formmode, fileData == null ? 0 : fileData.length });
				newTaskFileStore.put(jobId, fileData);
				newTaskProgress.put(jobId, 100);
			} catch (Exception e) {
				logger.error("MC download thread failed jobId=" + jobId + " formmode=" + formmode + " reportDate=" + reportDate + " branch=" + branch, e);
				String reason = e.getMessage();
				if (reason == null || reason.trim().length() == 0) {
					if (e.getCause() != null && e.getCause().getMessage() != null
							&& e.getCause().getMessage().trim().length() > 0) {
						reason = e.getCause().getMessage();
					} else {
						reason = "Unexpected error while creating the file.";
					}
				}
				if (reason.length() > 300) {
					reason = reason.substring(0, 300);
				}
				newTaskError.put(jobId, reason);
				newTaskProgress.put(jobId, -1);
			}
		}).start();

		return jobId;
	}


	@GetMapping("/checkNewTaskStatus")
	@ResponseBody
	public Map<String, Object> checkNewTaskStatus(@RequestParam String jobId) {
		Map<String, Object> response = new HashMap<>();
		response.put("percent", newTaskProgress.getOrDefault(jobId, 0));
		String errorMessage = newTaskError.get(jobId);
		if (errorMessage == null) {
			errorMessage = "";
		}
		response.put("message", errorMessage);
		return response;
	}

	@GetMapping("/getNewTaskFile")
	public ResponseEntity<byte[]> getNewTaskFile(@RequestParam String jobId, @RequestParam String fileName) {
		byte[] fileData = newTaskFileStore.remove(jobId);

		if (fileData == null) {
			return ResponseEntity.notFound().build();
		}

		return ResponseEntity.ok().header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"" + fileName + "\"")
				.contentType(MediaType.APPLICATION_OCTET_STREAM).body(fileData);
	}

	@PostMapping("/preview")
    public ResponseEntity<byte[]> generatePreview(@RequestParam("file") MultipartFile file) {
        try {
            String fileName = file.getOriginalFilename() != null ? file.getOriginalFilename().toLowerCase() : "";
            byte[] fileBytes = file.getBytes();
            HttpHeaders headers = new HttpHeaders();

            if (fileName.endsWith(".pdf")) {
                headers.setContentType(MediaType.APPLICATION_PDF);
                return ResponseEntity.ok().headers(headers).body(fileBytes);
            }

            String htmlPreview;
            if (fileName.endsWith(".xlsx") || fileName.endsWith(".xls")) {
                htmlPreview = convertExcelToHtml(fileBytes);
            } else if (fileName.endsWith(".docx")) {
                htmlPreview = convertWordToHtml(fileBytes);
            } else if (fileName.endsWith(".csv") || fileName.endsWith(".txt")) {
                htmlPreview = convertTextToHtml(fileBytes);
            } else {
                htmlPreview = getFallbackHtml("Preview not supported for this specific file type.");
            }

            headers.setContentType(MediaType.TEXT_HTML);
            return ResponseEntity.ok()
                    .headers(headers)
                    .body(htmlPreview.getBytes("UTF-8"));

        } catch (OutOfMemoryError e) {
            System.gc(); 
            
            String errorHtml = getFallbackHtml(
                "<span style='color: #dc3545; font-size: 30px;'>⚠️</span><br><br>" +
                "<span style='color: #333;'>This Excel file contains too many rows to generate a preview.</span><br>" +
                "<span style='color: #6c757d; font-size: 13px; font-weight: normal;'>The file is too massive for the server memory to render visually.<br>However, it will still be uploaded and saved successfully.</span>"
            );
            
            HttpHeaders headers = new HttpHeaders();
            headers.setContentType(MediaType.TEXT_HTML);
            try {
                return ResponseEntity.ok().headers(headers).body(errorHtml.getBytes("UTF-8"));
            } catch (Exception ignored) {
                return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).build();
            }
            
        } catch (Exception e) {
            e.printStackTrace();
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).build();
        }
    }

    private String convertExcelToHtml(byte[] fileBytes) throws Exception {
        StringBuilder html = new StringBuilder();
        
        html.append("<html><head><meta name='viewport' content='width=device-width, initial-scale=1.0'><style>")
            .append("body { font-family: 'Calibri', Arial, sans-serif; font-size: 14px; margin: 0; padding: 0; background-color: #f3f2f1; display: flex; flex-direction: column; height: 100vh; overflow: hidden; }")
            .append(".sheet-container { flex: 1; overflow: auto; padding: 15px; display: none; background: #c8c6c4; }") 
            .append(".sheet-container.active { display: block; }")
            .append("table { border-collapse: collapse; background: #fff; box-shadow: 0 2px 4px rgba(0,0,0,0.2); table-layout: fixed; }")
            .append("td { border: 1px solid #e0e0e0; white-space: pre-wrap; vertical-align: bottom; overflow: hidden; word-wrap: break-word; }")
            .append(".tab-bar { background-color: #f3f2f1; border-top: 1px solid #c8c6c4; padding: 5px 10px 0 10px; display: flex; gap: 2px; overflow-x: auto; overflow-y: hidden; flex-shrink: 0; }")
            .append(".sheet-tab { background-color: #e1dfdd; color: #666; padding: 6px 20px; cursor: pointer; border: 1px solid #c8c6c4; border-bottom: none; border-radius: 4px 4px 0 0; font-size: 13px; margin-bottom: -1px; transition: background 0.2s; }")
            .append(".sheet-tab:hover { background-color: #fff; }")
            .append(".sheet-tab.active { background-color: #fff; font-weight: bold; color: #217346; border-top: 3px solid #217346; position: relative; z-index: 2; }")
            .append("</style></head><body>");

        try (InputStream is = new ByteArrayInputStream(fileBytes);
             Workbook workbook = WorkbookFactory.create(is)) {

            StringBuilder sheetsHtml = new StringBuilder();
            StringBuilder tabsHtml = new StringBuilder("<div class='tab-bar'>");

            for (int s = 0; s < workbook.getNumberOfSheets(); s++) {
                Sheet sheet = workbook.getSheetAt(s);
                String activeClass = (s == 0) ? " active" : ""; 

                tabsHtml.append("<div class='sheet-tab").append(activeClass)
                        .append("' onclick='switchTab(").append(s).append(")'>")
                        .append(sheet.getSheetName()).append("</div>");

                sheetsHtml.append("<div id='sheet-").append(s).append("' class='sheet-container").append(activeClass).append("'><table>");
                
                int maxColumns = 0;
                for (Row r : sheet) {
                    if (r.getLastCellNum() > maxColumns) maxColumns = r.getLastCellNum();
                }

                sheetsHtml.append("<colgroup>");
                for (int colNum = 0; colNum < maxColumns; colNum++) {
                    int widthPx = (int) ((sheet.getColumnWidth(colNum) / 256.0) * 7.5);
                    sheetsHtml.append("<col style='width: ").append(widthPx).append("px;'/>");
                }
                sheetsHtml.append("</colgroup>");

                for (Row row : sheet) {
                    short height = row.getHeight(); 
                    if (height != sheet.getDefaultRowHeight()) {
                        float heightPt = height / 20.0f; 
                        sheetsHtml.append("<tr style='height: ").append(heightPt).append("pt;'>");
                    } else {
                        sheetsHtml.append("<tr>");
                    }
                    
                    for (int colNum = 0; colNum < maxColumns; colNum++) {
                        Cell cell = row.getCell(colNum);
                        
                        boolean skipCell = false;
                        int rowSpan = 1; int colSpan = 1;
                        for (int i = 0; i < sheet.getNumMergedRegions(); i++) {
                            org.apache.poi.ss.util.CellRangeAddress region = sheet.getMergedRegion(i);
                            if (row.getRowNum() >= region.getFirstRow() && row.getRowNum() <= region.getLastRow() &&
                                colNum >= region.getFirstColumn() && colNum <= region.getLastColumn()) {
                                if (row.getRowNum() == region.getFirstRow() && colNum == region.getFirstColumn()) {
                                    rowSpan = region.getLastRow() - region.getFirstRow() + 1;
                                    colSpan = region.getLastColumn() - region.getFirstColumn() + 1;
                                } else { skipCell = true; }
                                break;
                            }
                        }
                        if (skipCell) continue;

                        StringBuilder inlineCss = new StringBuilder();
                        String cellValue = "";
                        
                        if (cell != null) {
                            CellStyle style = cell.getCellStyle();
                            if (style != null) {
                                if (style.getFillPatternEnum() == org.apache.poi.ss.usermodel.FillPatternType.SOLID_FOREGROUND) {
                                    String bgColor = getHexColor(style.getFillForegroundColorColor());
                                    if (bgColor != null) inlineCss.append("background-color: ").append(bgColor).append("; ");
                                }

                                switch (style.getAlignmentEnum()) {
                                    case CENTER: inlineCss.append("text-align: center; "); break;
                                    case RIGHT: inlineCss.append("text-align: right; "); break;
                                    case LEFT: inlineCss.append("text-align: left; "); break;
                                    default: break;
                                }
                                switch (style.getVerticalAlignmentEnum()) {
                                    case TOP: inlineCss.append("vertical-align: top; "); break;
                                    case CENTER: inlineCss.append("vertical-align: middle; "); break;
                                    default: inlineCss.append("vertical-align: bottom; "); break; 
                                }

                                if (style.getBorderBottomEnum() != org.apache.poi.ss.usermodel.BorderStyle.NONE) inlineCss.append("border-bottom: 1px solid #000; ");
                                if (style.getBorderTopEnum() != org.apache.poi.ss.usermodel.BorderStyle.NONE) inlineCss.append("border-top: 1px solid #000; ");
                                if (style.getBorderLeftEnum() != org.apache.poi.ss.usermodel.BorderStyle.NONE) inlineCss.append("border-left: 1px solid #000; ");
                                if (style.getBorderRightEnum() != org.apache.poi.ss.usermodel.BorderStyle.NONE) inlineCss.append("border-right: 1px solid #000; ");

                                Font font = workbook.getFontAt(style.getFontIndex());
                                inlineCss.append("font-family: '").append(font.getFontName()).append("', sans-serif; ");
                                inlineCss.append("font-size: ").append(font.getFontHeightInPoints()).append("pt; ");
                                if (font.getBold()) inlineCss.append("font-weight: bold; ");
                                if (font.getItalic()) inlineCss.append("font-style: italic; ");
                                
                                if (font instanceof XSSFFont) {
                                    String fColor = getHexColor(((XSSFFont)font).getXSSFColor());
                                    if (fColor != null) inlineCss.append("color: ").append(fColor).append("; ");
                                } else if (font instanceof HSSFFont && workbook instanceof HSSFWorkbook) {
                                    String fColor = getHexColor(((HSSFFont)font).getHSSFColor((HSSFWorkbook)workbook));
                                    if (fColor != null) inlineCss.append("color: ").append(fColor).append("; ");
                                }
                            }
                            
                            DataFormatter formatter = new DataFormatter();
                            cellValue = formatter.formatCellValue(cell);
                        }

                        sheetsHtml.append("<td");
                        if (rowSpan > 1) sheetsHtml.append(" rowspan='").append(rowSpan).append("'");
                        if (colSpan > 1) sheetsHtml.append(" colspan='").append(colSpan).append("'");
                        if (inlineCss.length() > 0) sheetsHtml.append(" style='").append(inlineCss).append("'");
                        
                        sheetsHtml.append("><div style='padding: 2px 4px;'>").append(cellValue.isEmpty() ? "&nbsp;" : cellValue).append("</div></td>");
                    }
                    sheetsHtml.append("</tr>");
                }
                sheetsHtml.append("</table></div>");
            }
            tabsHtml.append("</div>");

            html.append(sheetsHtml);
            html.append(tabsHtml);

            html.append("<script>")
                .append("function switchTab(index) {")
                .append("  document.querySelectorAll('.sheet-container').forEach(function(el) { el.classList.remove('active'); });")
                .append("  document.querySelectorAll('.sheet-tab').forEach(function(el) { el.classList.remove('active'); });")
                .append("  document.getElementById('sheet-' + index).classList.add('active');")
                .append("  document.querySelectorAll('.sheet-tab')[index].classList.add('active');")
                .append("}")
                .append("</script>");
        }
        html.append("</body></html>");
        return html.toString();
    }

    private String getHexColor(org.apache.poi.ss.usermodel.Color color) {
        if (color == null) return null;
        
        try {
            if (color instanceof XSSFColor) {
                XSSFColor xssfColor = (XSSFColor) color;
                byte[] argb = xssfColor.getARGB();
                if (argb != null && argb.length == 4) {
                    return String.format("#%02X%02X%02X", argb[1] & 0xFF, argb[2] & 0xFF, argb[3] & 0xFF);
                } else if (argb != null && argb.length == 3) {
                    return String.format("#%02X%02X%02X", argb[0] & 0xFF, argb[1] & 0xFF, argb[2] & 0xFF);
                }
            } 
            else if (color instanceof HSSFColor) {
                HSSFColor hssfColor = (HSSFColor) color;
                short[] rgb = hssfColor.getTriplet();
                if (rgb != null && rgb.length == 3) {
                    return String.format("#%02X%02X%02X", rgb[0], rgb[1], rgb[2]);
                }
            }
        } catch (Exception e) {
            return null;
        }
        return null;
    }

    private String convertWordToHtml(byte[] fileBytes) throws Exception {
        StringBuilder html = new StringBuilder();
        html.append("<html><body style='font-family: Arial, sans-serif; font-size: 14px; padding: 20px; color: #333; line-height: 1.6;'>");

        try (InputStream is = new ByteArrayInputStream(fileBytes);
             XWPFDocument document = new XWPFDocument(is);
             XWPFWordExtractor extractor = new XWPFWordExtractor(document)) {
            
            String text = extractor.getText();
            html.append(text.replace("\n", "<br/>"));
        }

        html.append("</body></html>");
        return html.toString();
    }

    private String convertTextToHtml(byte[] fileBytes) {
        String content = new String(fileBytes);
        return "<html><body style='padding: 15px; margin: 0; background: #f8f9fa;'>" +
               "<pre style='font-family: Consolas, monospace; font-size: 13px; color: #333; white-space: pre-wrap;'>" +
               content +
               "</pre></body></html>";
    }

    private String getFallbackHtml(String message) {
        return "<html><body style='display: flex; align-items: center; justify-content: center; height: 100vh; font-family: Arial; color: #6c757d;'>" +
               "<h4>" + message + "</h4></body></html>";
    }

	@PostMapping("/savedatarecord")
	@Transactional
	public ResponseEntity<String> saveRecord(@RequestParam("formMode") String formMode,
			@RequestParam("reportDate") String reportDateStr,
			@RequestParam(value = "source", required = false) String source,
			@RequestParam("columnHeader") String columnHeader, @RequestParam("rowCol2Value") String rowCol2Value,
			@RequestParam("cellName") String cellName, @RequestParam("cellId") String cellId,
			@RequestParam("dataValue") String dataValue,
			@RequestParam(value = "justification", required = false) String justification,
			@RequestParam(value = "verifyFlg", required = false) String verifyFlg,
			@RequestParam(value = "modifyFlg", required = false) String modifyFlg,
			@RequestParam(value = "remarks", required = false) String remarks,
			@RequestParam(value = "timeperiod", required = false) String timeperiod,
			@RequestParam(value = "productValue", required = false) String productValue,
			@RequestParam(value = "checkerJustification", required = false) String checkerJustification,
			@RequestParam(value = "execRole", required = false) String execRole,
			@RequestParam(value = "execAction", required = false) String execAction,
			@RequestParam(value = "execRemarks", required = false) String execRemarks,
			@RequestParam(value = "retainedFiles", required = false) List<Integer> retainedFiles,
			@RequestParam(value = "resetExecFlags", required = false) String resetExecFlags,
			@RequestParam(value = "files", required = false) MultipartFile[] files, HttpServletRequest req) {

		try {
			McCellAccess access = mcCellAccessService.forSession(req.getSession(), formMode);
			if (!access.isKnownCell(cellName)) {
				return ResponseEntity.badRequest().body("Unknown cell.");
			}
			if (!access.canSave(cellName, verifyFlg, execRole, source)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN)
						.body("You are not allowed to do this for this cell. It belongs to another department or needs another role.");
			}
			if (!mcsoIsExecAction(req, execRole, source)
			        && ((mcsoIsLocked(req, reportDateStr, timeperiod)
			                && !mcsoOpenCells(req, reportDateStr, timeperiod).contains(cellName))
			            || (mcsoIsAdmin(req) && mcsoSignedOffCells(reportDateStr, timeperiod).contains(cellName)))) {
				return ResponseEntity.status(HttpStatus.LOCKED)
						.body("Department already signed off. Ask Admin / Manager to revoke or revert a cell.");
			}
			SimpleDateFormat dateFormat = new SimpleDateFormat("dd-MM-yyyy");
			Date contextDate = null;
			if (reportDateStr != null && !reportDateStr.trim().isEmpty()) {
				contextDate = dateFormat.parse(reportDateStr);
			}
			if (isCellSignedOff(formMode, contextDate, cellName, timeperiod)) {
				return ResponseEntity.status(HttpStatus.LOCKED)
						.body("CRO and CCO have already signed off this value. Only a Manager can revoke or revert it.");
			}
			String auditType;
			String audittext;

			if (execRole != null && !execRole.trim().isEmpty()) {
				auditType = execRole.toUpperCase() + " " + (execAction != null ? execAction : "ACTION");
				audittext = execRole.toUpperCase() + " Action Processed Successfully";
			} else if ("Y".equals(verifyFlg)) {
				auditType = "VERIFY APPROVE";
				audittext = "Checker Verified Successfully";
			} else if ("N".equals(verifyFlg)) {
				auditType = "VERIFY REVERT";
				audittext = "Checker Reverted Successfully";
			} else if ("MR".equals(verifyFlg)) {
				auditType = "MANAGER REVISION";
				audittext = "Manager Requested Revision Successfully";
			} else if ("REVOKE_CHECKER".equals(verifyFlg)) {
				auditType = "CHECKER REVOKE";
				audittext = "Checker Revoked Successfully";
			} else if ("REVOKE_MAKER".equals(verifyFlg)) {
				auditType = "MAKER REVOKE";
				audittext = "Maker Revoked Successfully";
			} else if ("C".equals(modifyFlg) && (verifyFlg == null || verifyFlg.trim().isEmpty())) {
				auditType = "SAVE AND PROCEED TO VERIFY";
				audittext = "Maker Saved and Submitted to Checker Successfully";
			} else {
				auditType = "MODIFY";
				audittext = "Maker Modified Successfully";
			}

			if (execRole == null && ("Y".equals(verifyFlg) || "N".equals(verifyFlg) || "MR".equals(verifyFlg)
					|| "REVOKE_CHECKER".equals(verifyFlg))) {

				String flagToSave = "REVOKE_CHECKER".equals(verifyFlg) ? null : verifyFlg;

				String existingRemarks = rT_MC_DATA_RECORD_REPO
						.findRemarksByFormModeAndReportDateAndCellNameAndTimeperiod(formMode, contextDate, cellName,
								timeperiod);
				String existingCheckerJustification = rT_MC_DATA_RECORD_REPO
						.findCheckerJustificationByFormModeAndReportDateAndCellNameAndTimeperiod(formMode,
								reportDateStr, cellName, timeperiod);

				String compOldRemarks = (existingRemarks != null && !" - ".equals(existingRemarks)) ? existingRemarks
						: "";
				String compNewRemarks = (remarks != null && !" - ".equals(remarks)) ? remarks : "";

				String compOldJustification = (existingCheckerJustification != null
						&& !" - ".equals(existingCheckerJustification)) ? existingCheckerJustification : "";
				String compNewJustification = (checkerJustification != null && !" - ".equals(checkerJustification))
						? checkerJustification
						: "";

				StringJoiner changesJoiner = new StringJoiner(" ||| ");

				if (!compOldRemarks.equals(compNewRemarks)) {
					String displayOld = compOldRemarks.isEmpty() ? " - " : compOldRemarks;
					String displayNew = compNewRemarks.isEmpty() ? " - " : compNewRemarks;

					changesJoiner.add("Checker Remarks : OldValue: " + displayOld + ", NewValue: " + displayNew);
				}

				if (!compOldJustification.equals(compNewJustification)) {
					String displayOld = compOldJustification.isEmpty() ? " - " : compOldJustification;
					String displayNew = compNewJustification.isEmpty() ? " - " : compNewJustification;

					changesJoiner.add("Checker Justification : OldValue: " + displayOld + ", NewValue: " + displayNew);
				}

				int rowsUpdated = rT_MC_DATA_RECORD_REPO.updateVerifyFlg(flagToSave, formMode, contextDate, cellName,
						remarks, timeperiod, checkerJustification);

				System.out.println("Fast Verification Update. Rows affected: " + rowsUpdated);
				if (rowsUpdated > 0) {
					if (flagToSave == null || "N".equals(flagToSave)) {
						rT_MC_DATA_RECORD_REPO.clearExecVerifyFlags(formMode, contextDate, cellName, timeperiod);
						mcMappingEngineService.clearTableTick(formMode, contextDate, timeperiod);
					}
					String changedDetails = changesJoiner.toString();
					System.out.println("Changed Details : " + changedDetails);
					auditService.auditMCEntitymanual(auditType, reportDateStr, rT_MC_TABLE_Service.screenName(formMode),
							rT_MC_TABLE_Service.getMainTableName(formMode, cellName) + " & RT_MC_DATA_RECORD",
							productValue + " - " + columnHeader, audittext, changedDetails);
					if ("Y".equalsIgnoreCase(flagToSave) && contextDate != null) {
						entityManager.flush();
						autoSignOffTableIfAllVerified(formMode, contextDate, timeperiod, reportDateStr);
					}
					return ResponseEntity.ok("Verification status updated.");
				}
			}

			boolean autoTotal = contextDate != null && access.isAutoTotal(cellName);
			if (autoTotal) {
				dataValue = mcCellAccessService.calculateAutoTotal(access, formMode, cellName, contextDate, timeperiod);
			} else if (contextDate != null && ((execRole != null && !execRole.trim().isEmpty())
					|| access.isExecAutoRevert(cellName, verifyFlg, execRole, source))) {
				// CRO/CCO never change a value, and their page does not contain the values of the departments
				dataValue = mcMappingEngineService
						.readCellValues(formMode, Collections.singletonList(cellName), contextDate, timeperiod)
						.getOrDefault(cellName.trim().toUpperCase(), "");
			}

			RT_MC_DATA_RECORD_ENTITY record = null;
			RT_MC_DATA_RECORD_ENTITY oldcopy = new RT_MC_DATA_RECORD_ENTITY();
			if (contextDate != null) {
				record = rT_MC_DATA_RECORD_REPO.findTopByFormModeAndReportDateAndCellNameAndTimeperiodOrderByIdDesc(
						formMode, contextDate, cellName, timeperiod);
			}

			if (record == null) {
				auditType = "ADD";
				audittext = "Maker Saved Successfully";
				record = new RT_MC_DATA_RECORD_ENTITY();
				record.setId(rT_MC_DATA_RECORD_REPO.nextId());
			} else {
				BeanUtils.copyProperties(record, oldcopy);
			}

			record.setReportDate(contextDate);
			record.setSource(source);
			record.setFormMode(formMode);
			record.setColumnHeader(columnHeader);
			record.setRowCol2Value(rowCol2Value);
			record.setCellName(cellName);
			record.setCellId(cellId);
			record.setDataValue(dataValue);
			record.setJustification(justification);
			record.setCheckerJustification(checkerJustification);
			record.setTimeperiod(timeperiod);

			if (execRole != null && !execRole.trim().isEmpty()) {
				String processedAction = "REVOKE".equals(execAction) ? null : execAction;
				if ("CRO".equalsIgnoreCase(execRole)) {
					record.setCroVerifyFlg(processedAction);
					record.setCroRemarks(execRemarks);
				} else if ("CCO".equalsIgnoreCase(execRole)) {
					record.setCcoVerifyFlg(processedAction);
					record.setCcoRemarks(execRemarks);
				}

				if ("N".equals(execAction)) {
					// A revert by one of them cancels the other one's approval, so both must verify the new value
					if ("CRO".equalsIgnoreCase(execRole) && "Y".equals(record.getCcoVerifyFlg())) {
						record.setCcoVerifyFlg(null);
					} else if ("CCO".equalsIgnoreCase(execRole) && "Y".equals(record.getCroVerifyFlg())) {
						record.setCroVerifyFlg(null);
					}
					record.setVerifyFlg("N");
				} else if (verifyFlg != null && !verifyFlg.trim().isEmpty()) {
					record.setVerifyFlg(verifyFlg);
				} else if (record.getVerifyFlg() == null) {
					record.setVerifyFlg(null);
				}
				record.setModifyFlg(modifyFlg);
				record.setRemarks(execRemarks);

			} else {
				// Maker saved the cell again: an approval given for the old value is no longer valid
				if ("Y".equals(record.getCroVerifyFlg())) {
					record.setCroVerifyFlg(null);
				}
				if ("Y".equals(record.getCcoVerifyFlg())) {
					record.setCcoVerifyFlg(null);
				}
				if ("REVOKE_CHECKER".equals(verifyFlg)) {
					record.setVerifyFlg(null);
					record.setModifyFlg(modifyFlg);
				} else if ("REVOKE_MAKER".equals(verifyFlg)) {
					record.setVerifyFlg(null);
					record.setModifyFlg(null);
					record.setRemarks(null);
				} else if (verifyFlg != null && !verifyFlg.trim().isEmpty()) {
					record.setVerifyFlg(verifyFlg);
					record.setModifyFlg(modifyFlg);
				} else {
					record.setVerifyFlg(null);
					record.setRemarks(null);
					if (modifyFlg != null && !modifyFlg.trim().isEmpty()) {
						record.setModifyFlg(modifyFlg);
					} else {
						record.setModifyFlg(null);
					}
				}
				if (remarks != null && !remarks.trim().isEmpty()) {
					record.setRemarks(remarks);
				}
			}
			if ("Y".equals(resetExecFlags) && (execRole == null || execRole.trim().isEmpty())) {
			    record.setCroVerifyFlg(null);
			    record.setCcoVerifyFlg(null);
			}
			if (remarks != null && !remarks.trim().isEmpty()) {
				record.setRemarks(remarks);
			}

			// CRO/CCO only verify or revert; they never change the maker's attachments
			boolean isExecAction = execRole != null && !execRole.trim().isEmpty();
			List<Integer> keptSlots = (retainedFiles != null) ? retainedFiles : new ArrayList<>();
			for (int i = 1; i <= 10; i++) {
				if (!isExecAction && !keptSlots.contains(i)) {
					Method setNameMethod = RT_MC_DATA_RECORD_ENTITY.class.getMethod("setFileName" + i, String.class);
					Method setDataMethod = RT_MC_DATA_RECORD_ENTITY.class.getMethod("setFileData" + i, byte[].class);
					setNameMethod.invoke(record, (String) null);
					setDataMethod.invoke(record, (byte[]) null);
				}
			}

			if (files != null && files.length > 0) {
				int fileIndex = 1;
				for (MultipartFile file : files) {
					if (!file.isEmpty()) {
						while (fileIndex <= 10) {
							Method getNameMethod = RT_MC_DATA_RECORD_ENTITY.class.getMethod("getFileName" + fileIndex);
							String existingName = (String) getNameMethod.invoke(record);
							if (existingName == null || existingName.trim().isEmpty())
								break;
							fileIndex++;
						}
						if (fileIndex <= 10) {
							Method setNameMethod = RT_MC_DATA_RECORD_ENTITY.class.getMethod("setFileName" + fileIndex,
									String.class);
							Method setDataMethod = RT_MC_DATA_RECORD_ENTITY.class.getMethod("setFileData" + fileIndex,
									byte[].class);
							setNameMethod.invoke(record, file.getOriginalFilename());
							setDataMethod.invoke(record, file.getBytes());
							fileIndex++;
						}
					}
				}
			}
			System.out.println("productValue : " + productValue);
			rT_MC_DATA_RECORD_REPO.saveAndFlush(record);

			String mainTable = rT_MC_TABLE_Service.getMainTableName(formMode, cellName);
			if (mainTable != null && !mainTable.isEmpty() && cellName != null && !cellName.isEmpty()
					&& contextDate != null) {
				String updateSql = "UPDATE " + mainTable + " SET " + cellName
						+ " = :val WHERE REPORT_DATE = :reportDate AND BRANCH_CODE = :timeperiod";

				try {
					int rowsAffected = entityManager.createNativeQuery(updateSql).setParameter("val", dataValue)
							.setParameter("reportDate", new java.sql.Date(contextDate.getTime()))
							.setParameter("timeperiod", timeperiod).executeUpdate();

					System.out.println("DEBUG: Main table update complete. Rows affected: " + rowsAffected);

					if (rowsAffected == 0) {
						System.out.println(
								"WARNING: 0 rows were updated. The REPORT_DATE was not found in the main table!");
					}
				} catch (Exception e) {
					System.out.println("ERROR updating main table: " + e.getMessage());
					e.printStackTrace();
				}
			}
			// Everything except a verification leaves the cell unverified, so the table loses its tick mark
			if (!"Y".equalsIgnoreCase(verifyFlg) && !"Y".equalsIgnoreCase(execAction)) {
				mcMappingEngineService.clearTableTick(formMode, contextDate, timeperiod);
			}
			if (contextDate != null && cellName != null && !cellName.trim().isEmpty()) {
				try {
					mcMappingEngineService.cascadeMappings(formMode, cellName, contextDate, timeperiod);
				} catch (Exception mapEx) {
					if (McMappingEngineService.isDuplicateRecord(mapEx)) {
						throw mapEx;
					}
					logger.warn("Mapping cascade failed for {}:{}: {}", formMode, cellName, mapEx.getMessage());
				}
			}
			if (auditType == "MODIFY" || auditType.equals("MODIFY") || auditType == "SAVE AND PROCEED TO VERIFY"
					|| auditType.equals("SAVE AND PROCEED TO VERIFY")) {
				auditService.compareMCEntitiesmanual(oldcopy, record, reportDateStr, auditType,
						rT_MC_TABLE_Service.screenName(formMode),
						rT_MC_TABLE_Service.getMainTableName(formMode, cellName) + " & RT_MC_DATA_RECORD",
						productValue + " - " + columnHeader, audittext);

			} else if (auditType == "ADD" || auditType.equals("ADD")) {
				auditService.auditAddMCEntitymanual(record, reportDateStr, rT_MC_TABLE_Service.screenName(formMode),
						rT_MC_TABLE_Service.getMainTableName(formMode, cellName) + " & RT_MC_DATA_RECORD",
						productValue + " - " + columnHeader, audittext);

			} else {
				auditService.auditMCEntitymanual(auditType, reportDateStr, rT_MC_TABLE_Service.screenName(formMode),
						rT_MC_TABLE_Service.getMainTableName(formMode, cellName) + " & RT_MC_DATA_RECORD",
						productValue + " - " + columnHeader, audittext, null);
			}

			if (contextDate != null && ("Y".equalsIgnoreCase(execAction) || "Y".equalsIgnoreCase(verifyFlg))) {
				entityManager.flush();
				autoSignOffTableIfAllVerified(formMode, contextDate, timeperiod, reportDateStr);
			}

			ResponseEntity.BodyBuilder saved = ResponseEntity.ok();
			if (autoTotal) {
				saved.header("X-MC-Value", dataValue); // the page shows the total calculated here
			}
			return saved.body("Record Saved Successfully!");

		} catch (Exception e) {
			e.printStackTrace();
			TransactionAspectSupport.currentTransactionStatus().setRollbackOnly(); // never keep a half saved cell
			if (McMappingEngineService.isDuplicateRecord(e)) {
				return ResponseEntity.status(HttpStatus.CONFLICT)
						.body("Another user saved this value at the same moment. Please refresh the page and try again.");
			}
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Error saving record");
		}
	}

	@GetMapping("/fetchdatarecord")
	public ResponseEntity<?> fetchRecord(@RequestParam("formMode") String formMode,
			@RequestParam("reportDate") String reportDateStr, @RequestParam("cellName") String cellName, @RequestParam("timeperiod") String timeperiod,
			HttpServletRequest req) {

		try {
			if (!mcCellAccessService.forSession(req.getSession(), formMode).canView(cellName)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).build();
			}
			SimpleDateFormat dateFormat = new SimpleDateFormat("dd-MM-yyyy");
			Date reportDate = dateFormat.parse(reportDateStr);

			RecordMetadataProjection record = rT_MC_DATA_RECORD_REPO
					.findTopProjectionByFormModeAndReportDateAndCellNameAndTimeperiodOrderByIdDesc(formMode, reportDate, cellName,timeperiod);

			Map<String, Object> response = new HashMap<>();
			response.put("currentRecord", record);
			response.put("signedOff", isCellSignedOff(formMode, reportDate, cellName, timeperiod));
			
			if (record == null && "conductcultureassessment".equalsIgnoreCase(formMode)) {
				RecordMetadataProjection pastRecord = rT_MC_DATA_RECORD_REPO
						.findTopProjectionByFormModeAndCellNameAndTimeperiodAndReportDateLessThanOrderByReportDateDesc(
								formMode, cellName, timeperiod, reportDate);
				
				if (pastRecord != null) {
					response.put("id", pastRecord.getId()); 
					response.put("fileName1", pastRecord.getFileName1());
					response.put("fileName2", pastRecord.getFileName2());
					response.put("fileName3", pastRecord.getFileName3());
					response.put("fileName4", pastRecord.getFileName4());
					response.put("fileName5", pastRecord.getFileName5());
					response.put("fileName6", pastRecord.getFileName6());
					response.put("fileName7", pastRecord.getFileName7());
					response.put("fileName8", pastRecord.getFileName8());
					response.put("fileName9", pastRecord.getFileName9());
					response.put("fileName10", pastRecord.getFileName10());
				}
			}

			String mainTable = rT_MC_TABLE_Service.getMainTableName(formMode,cellName);
			

			if (record == null && mainTable != null && !mainTable.isEmpty()) {
				String fallbackSql = "SELECT " + cellName + " FROM " + mainTable + " WHERE REPORT_DATE = :reportDate AND BRANCH_CODE = :timeperiod";
				try {
				    List<?> fallbackResults = entityManager.createNativeQuery(fallbackSql)
				            .setParameter("reportDate", reportDate)
				            .setParameter("timeperiod", timeperiod)
				            .setMaxResults(1) 
				            .getResultList();
					
					if (!fallbackResults.isEmpty()) {
						Object fallbackValue = fallbackResults.get(0);
						response.put("fallbackValue", fallbackValue != null ? fallbackValue.toString() : "");
					} else {
						response.put("fallbackValue", "");
					}
				} catch (Exception e) {
					System.out.println("Fallback fetch failed: " + e.getMessage());
					response.put("fallbackValue", "");
				}
			}

			List<Map<String, String>> historyData = new ArrayList<>();
			if (mainTable != null && !mainTable.isEmpty()) {
				String histSql = "SELECT REPORT_DATE, " + cellName + " FROM " + mainTable
						+ " WHERE REPORT_DATE < :reportDate AND BRANCH_CODE = :timeperiod ORDER BY REPORT_DATE DESC";
				try {
					@SuppressWarnings("unchecked")
					List<Object[]> histResults = entityManager.createNativeQuery(histSql)
							.setParameter("reportDate", reportDate).setParameter("timeperiod", timeperiod)
							.setMaxResults(4).getResultList();

					for (Object[] row : histResults) {
						Map<String, String> histMap = new HashMap<>();

						if (row[0] != null) {
							Date histDate = (Date) row[0];
							histMap.put("date", dateFormat.format(histDate));
						} else {
							histMap.put("date", "N/A");
						}

						histMap.put("value", row[1] != null ? row[1].toString() : "");
						historyData.add(histMap);
					}
				} catch (Exception e) {
					System.out.println("History fetch skipped or table missing: " + e.getMessage());
				}
			}

			response.put("history", historyData);

			if (mainTable != null && !mainTable.isEmpty()) {
				String deptSql = "SELECT " + cellName + " FROM " + mainTable 
                        + " WHERE BRANCH_CODE = 'DEPT'";
				try {
					Object deptValue = entityManager.createNativeQuery(deptSql)
                            .setMaxResults(1)
                            .getSingleResult();
					
					response.put("accessibleDepartments", deptValue != null ? deptValue.toString() : "");
				} catch (Exception e) {
					response.put("accessibleDepartments", "");
				}
			}

			return ResponseEntity.ok(response);

		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).build();
		}
	}
	@GetMapping("/download-file")
	public ResponseEntity<byte[]> downloadFile(@RequestParam("formMode") String formMode,
	        @RequestParam("cellName") String cellName,
	        @RequestParam("timeperiod") String timeperiod,
	        @RequestParam("reportDate") String reportDateStr,
	        @RequestParam("fileIndex") int fileIndex, HttpServletRequest req) {

		try {
			if (fileIndex < 1 || fileIndex > 10) {
				return ResponseEntity.badRequest().build();
			}
			if (!mcCellAccessService.forSession(req.getSession(), formMode).canView(cellName)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).build();
			}
			java.text.SimpleDateFormat sdf = new java.text.SimpleDateFormat("dd-MM-yyyy");
			java.util.Date parsedReportDate = sdf.parse(reportDateStr);
			String hql = "SELECT r.fileName" + fileIndex + ", r.fileData" + fileIndex
					+ " FROM RT_MC_DATA_RECORD_ENTITY r "
					+ "WHERE r.formMode = :formMode "
					+ "AND r.cellName = :cellName "
					+ "AND r.timeperiod = :timeperiod "
					+ "AND r.reportDate = :reportDate";

			Object[] result;
			try {
				result = (Object[]) entityManager.createQuery(hql)
						.setParameter("formMode", formMode)
						.setParameter("cellName", cellName)
						.setParameter("timeperiod", timeperiod)
						.setParameter("reportDate", parsedReportDate)
						.getSingleResult();
			} catch (NoResultException e) {
				return ResponseEntity.notFound().build();
			}

			if (result == null || result[0] == null || result[1] == null) {
				return ResponseEntity.notFound().build();
			}

			String fileName = (String) result[0];
			byte[] fileData = (byte[]) result[1];

			String contentType = "application/octet-stream";
			String lowerName = fileName.toLowerCase();
			if (lowerName.endsWith(".pdf"))
				contentType = "application/pdf";
			else if (lowerName.endsWith(".png"))
				contentType = "image/png";
			else if (lowerName.endsWith(".jpg") || lowerName.endsWith(".jpeg"))
				contentType = "image/jpeg";
			else if (lowerName.endsWith(".txt") || lowerName.endsWith(".csv"))
				contentType = "text/plain";

			HttpHeaders headers = new HttpHeaders();
			headers.add("Content-Type", contentType);

			return ResponseEntity.ok().headers(headers).body(fileData);

		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).build();
		}
	}

	@GetMapping("/downloadpreview")
	public ResponseEntity<byte[]> downloadPreview(@RequestParam(value = "id", required = false) BigDecimal id,
			@RequestParam(value = "fileIndex", required = false, defaultValue = "1") int fileIndex,
			HttpServletRequest req) {
		try {
			if (id == null || fileIndex < 1 || fileIndex > 10) {
				return ResponseEntity.badRequest().build();
			}

			String hql = "SELECT r.fileName" + fileIndex + ", r.fileData" + fileIndex
					+ ", r.formMode, r.cellName FROM RT_MC_DATA_RECORD_ENTITY r WHERE r.id = :id";

			Object[] result;
			try {
				result = (Object[]) entityManager.createQuery(hql)
						.setParameter("id", id)
						.getSingleResult();
			} catch (NoResultException e) {
				return ResponseEntity.notFound().build();
			}
			if (!mcCellAccessService.forSession(req.getSession(), (String) result[2]).canView((String) result[3])) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).build();
			}

			if (result == null || result[0] == null || result[1] == null) {
				return ResponseEntity.notFound().build();
			}

			String fileName = (String) result[0];
			byte[] fileData = (byte[]) result[1];

			String contentType = "application/octet-stream";
			String lowerName = fileName.toLowerCase();
			if (lowerName.endsWith(".pdf"))
				contentType = "application/pdf";
			else if (lowerName.endsWith(".png"))
				contentType = "image/png";
			else if (lowerName.endsWith(".jpg") || lowerName.endsWith(".jpeg"))
				contentType = "image/jpeg";
			else if (lowerName.endsWith(".txt") || lowerName.endsWith(".csv"))
				contentType = "text/plain";

			HttpHeaders headers = new HttpHeaders();
			headers.add("Content-Type", contentType);
			headers.add("Content-Disposition", "attachment; filename=\"" + fileName + "\"");

			return ResponseEntity.ok().headers(headers).body(fileData);

		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).build();
		}
	}

	@GetMapping("/fetchallverifyflags")
	public ResponseEntity<Map<String, String>> fetchAllVerifyFlags(@RequestParam("formMode") String formMode,
			@RequestParam("reportDate") String reportDateStr, @RequestParam("timeperiod") String timeperiod) {
		try {
			String sql = "SELECT CELL_NAME, VERIFY_FLG, MODIFY_FLG, CRO_VERIFY_FLG, CCO_VERIFY_FLG "
					+ "FROM RT_MC_DATA_RECORD r WHERE r.ID IN ("
					+ " SELECT MAX(r2.ID) FROM RT_MC_DATA_RECORD r2 "
					+ " WHERE UPPER(TRIM(r2.FORM_MODE)) = UPPER(TRIM(:formMode)) "
					+ " AND TRUNC(r2.REPORT_DATE) = TO_DATE(:reportDate, 'DD-MM-YYYY') "
					+ " AND NVL(UPPER(TRIM(r2.TIMEPERIOD)), ' ') = NVL(UPPER(TRIM(:timeperiod)), ' ') "
					+ " GROUP BY r2.CELL_NAME)";

			@SuppressWarnings("unchecked")
			List<Object[]> results = entityManager.createNativeQuery(sql).setParameter("formMode", formMode)
					.setParameter("reportDate", reportDateStr).setParameter("timeperiod", timeperiod).getResultList();

			Map<String, String> flags = new HashMap<>();
			int totalRow = getTotalRowNumber(formMode);

			for (Object[] row : results) {
				if (row[0] != null) {
					String cellName = row[0].toString().trim();
					String verifyFlg = row[1] != null ? row[1].toString().trim().toUpperCase() : "";
					String modifyFlg = row[2] != null ? row[2].toString().trim().toUpperCase() : "";
					String croFlg = row[3] != null ? row[3].toString().trim().toUpperCase() : "";
					String ccoFlg = row[4] != null ? row[4].toString().trim().toUpperCase() : "";

					boolean isTotalCell = totalRow > 0 && cellName.toUpperCase().startsWith("R" + totalRow + "_");

					if (isTotalCell) {
					    if (!croFlg.isEmpty()) flags.put(cellName + "#CRO", croFlg);
					    if (!ccoFlg.isEmpty()) flags.put(cellName + "#CCO", ccoFlg);
					}

					if (isTotalCell) {
						if (!verifyFlg.isEmpty()) flags.put(cellName + "#CHK", verifyFlg);
						if ("N".equals(croFlg) || "N".equals(ccoFlg) || "N".equals(verifyFlg)) {
							flags.put(cellName, "N");
						} else if ("MR".equals(verifyFlg)) {
							flags.put(cellName, "MR");
						} else if ("Y".equals(croFlg) && "Y".equals(ccoFlg)) {
							flags.put(cellName, "Y");
						} else if ("C".equalsIgnoreCase(modifyFlg) || "Y".equals(verifyFlg) || "Y".equals(croFlg)
								|| "Y".equals(ccoFlg)) {
							flags.put(cellName, "C");
						}
					} else {
						if (!verifyFlg.isEmpty()) {
							flags.put(cellName, verifyFlg);
						} else if ("C".equalsIgnoreCase(modifyFlg)) {
							flags.put(cellName, "C");
						}
					}
				}
			}

			return ResponseEntity.ok(flags);

		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).build();
		}
	}
	private int getTotalRowNumber(String formMode) {
	    return McCellAccess.totalRowOf(formMode);
	}
	
	private static final String AUTO_SIGN_OFF_REMARKS = "Auto-verified";
	private static final Set<String> AUTO_CALC_OPS = new HashSet<>(Arrays.asList("SUM", "MAX", "AVG", "MIN"));

	private boolean isNaDeptConfig(String rawVal) {
		if (rawVal == null) return false;
		String lower = rawVal.trim().toLowerCase();
		return lower.contains("not applicable") || "na".equals(lower) || "n/a".equals(lower);
	}

	private boolean isCalcOpOnlyDeptConfig(String rawVal) {
		if (rawVal == null || rawVal.trim().isEmpty()) return true;
		boolean hasToken = false;
		for (String part : rawVal.split(",")) {
			String token = part.trim().toUpperCase();
			if (token.isEmpty()) continue;
			hasToken = true;
			if (!AUTO_CALC_OPS.contains(token)) return false;
		}
		return hasToken;
	}

	private boolean isIgnoredAutoSignOffCol(String colUpper) {
		return !colUpper.matches("R\\d+_.*")
				|| colUpper.endsWith("_BANK")
				|| colUpper.endsWith("_PRODUCT")
				|| colUpper.endsWith("_BNK_EMP_TYPE")
				|| colUpper.endsWith("_SR_NO")
				|| colUpper.endsWith("_ASSES_CLASS")
				|| colUpper.endsWith("_ASES_CLASS")
				|| colUpper.endsWith("_REMARKS");
	}

	/** Rows without any input on the screen, per table. */
	private static final Map<String, String> ROWS_NOT_ON_SCREEN = new HashMap<>();
	/** Columns with an input in only some rows: table -> column -> rows shown on the screen. */
	private static final Map<String, Map<String, String>> ROWS_ON_SCREEN = new HashMap<>();
	static {
		ROWS_NOT_ON_SCREEN.put("bankconsumers", "23");
		ROWS_NOT_ON_SCREEN.put("complaints", "23");
		ROWS_NOT_ON_SCREEN.put("retailproducts", "23");
		ROWS_NOT_ON_SCREEN.put("bankemployee", "13");
		ROWS_NOT_ON_SCREEN.put("trainings", "13");
		ROWS_NOT_ON_SCREEN.put("additionalinformation", "24");
		ROWS_NOT_ON_SCREEN.put("islamicbanking", "25");
		ROWS_NOT_ON_SCREEN.put("conductcultureassessment", "18|19|22|23|32|33|36|37|40|41|45|46|48|49");

		addRowsOnScreen("retailproducts", "22", "TOT_DELAY_TAT", "TOT_FND_TRAN", "NO_CUST_REISS_LIA",
				"NO_INS_CRRATE_CON");
		addRowsOnScreen("retailproducts", "14|19|21|22", "NO_ACC_BLK_FIN");
		addRowsOnScreen("bankemployee", "8|9|10|12", "NO_CON_EMP_SPCD", "NO_EMP_LFI", "NO_DIS_POOR", "NO_CON_AGS",
				"NO_SAL_STF_EMP", "NO_FXD_RENUM", "NO_SAL_REN_50", "AVG_BON_CON", "NO_EMP_DIS_ACT", "NO_COM_SPC_PT");
		addRowsOnScreen("trainings", "12", "NO_CON_FRA", "TOT_TRA_CBUAE");
		addRowsOnScreen("trainings", "8|12", "NO_CONS_VC");
		addRowsOnScreen("trainings", "7|12", "TOT_CON_PRO_CBUAE");
		addRowsOnScreen("additionalinformation", "23", "RET_ASET_LTS", "RET_ASET_LTSME", "RET_ASET_SME_GUR",
				"TOT_REV_RET_CUR", "PROF_LOS_PORT_CUR", "PROF_MARG_PERC_CUR", "TOT_RET_ASET_CUR",
				"NON_PER_RET_PORT_CUR", "NO_CON_LAST_CUR", "TOT_BRANCH_CUR",
				"TOT_REV_T1", "PROF_LOS_T1", "PROF_MARG_T1", "TOT_RET_ASET_T1", "NON_PERF_PORT_T1", "NO_CON_LAST_T1",
				"TOT_BRANCH_T1",
				"TOT_REV_T2", "PROF_LOS_T2", "PROF_MARG_T2", "TOT_RET_ASET_T2", "NON_PERF_PORT_T2", "NO_CON_LAST_T2",
				"TOT_BRANCH_T2",
				"TOT_REV_T3", "PROF_LOS_T3", "PROF_MARG_T3", "TOT_RET_ASET_T3", "NON_PERF_PORT_T3", "NO_CON_LAST_T3",
				"TOT_BRANCH_T3");
		addRowsOnScreen("additionalinformation", "10|11|12|13|14|15|23", "NPL_SPD", "RECO_NPL_SPD");
		addRowsOnScreen("additionalinformation", "7|8|23", "NO_ACCS_AML");
	}

	private static void addRowsOnScreen(String formMode, String rows, String... columns) {
		for (String column : columns) {
			ROWS_ON_SCREEN.computeIfAbsent(formMode, k -> new HashMap<>()).put(column, rows);
		}
	}

	/** Rows in which the column has an input, or null when it has one in every row of the screen. */
	private static String rowsOnScreen(String formMode, String colUpper) {
		return ROWS_ON_SCREEN.getOrDefault(formMode, Collections.emptyMap())
				.get(colUpper.replaceFirst("^R\\d+_", ""));
	}

	/**
	 * Cells that exist in the database table but have no input on the screen. Nobody can fill or verify them, so the
	 * auto sign-off must not wait for them.
	 */
	private static boolean isCellNotOnScreen(String formMode, String colUpper) {
		String hiddenRows = ROWS_NOT_ON_SCREEN.get(formMode);
		if (hiddenRows != null && colUpper.matches("R(" + hiddenRows + ")_.*")) {
			return true;
		}
		String shownRows = rowsOnScreen(formMode, colUpper);
		return shownRows != null && !colUpper.matches("R(" + shownRows + ")_.*");
	}


	/**
	 * Checks whether all required cells in {@code formMode} are verified (Checker 'Y'/'MR'
	 * for regular cells, and both CRO 'Y' and CCO 'Y' for total-row / Bank Information cells;
	 * a total cell allotted to a department also needs Checker 'Y').
	 * If so, performs the same table sign-off steps as {@code VERIFY_ALL}: updates
	 * VERIFY_FLG='Y' & REMARKS on the main table(s), cleans up 'MR' rows in RT_MC_DATA_RECORD,
	 * and writes the grouped VERIFY audit entry.
	 *
	 * @return true only when the table is Not Applicable, i.e. its totals are set as Not Applicable in
	 *         Department Validation and no other cell needs verification. Nothing is saved in that case.
	 */
	private boolean autoSignOffTableIfAllVerified(String formMode, Date reportDate, String timeperiod,
			String reportDateStr) {
		if (formMode == null || reportDate == null || timeperiod == null || timeperiod.trim().isEmpty()) {
			return false;
		}
		String normalizedMode = formMode.trim().toLowerCase();
		String dateStr = (reportDateStr != null && !reportDateStr.trim().isEmpty())
				? reportDateStr.trim()
				: new SimpleDateFormat("dd-MM-yyyy").format(reportDate);

		try {
			Set<String> dbTables = new LinkedHashSet<>();
			String part1 = rT_MC_TABLE_Service.getMainTableName(normalizedMode, "R7_X");
			String part2 = rT_MC_TABLE_Service.getMainTableName(normalizedMode, "R99_X");
			if (part1 != null && part1.matches("RT_MC_TABLE[0-9_]+")) dbTables.add(part1);
			if (part2 != null && part2.matches("RT_MC_TABLE[0-9_]+")) dbTables.add(part2);
			if (dbTables.isEmpty()) return false;

			Map<String, String> deptMap = new HashMap<>();
			Map<String, String> reportMap = new HashMap<>();
			String currentTableVerifyFlg = null;
			boolean foundReportRow = false;

			for (String tableName : dbTables) {
				List<Map<String, Object>> reportRows = jdbcTemplate.queryForList(
						"SELECT * FROM " + tableName
								+ " WHERE REPORT_DATE = TO_DATE(?, 'DD-MM-YYYY') AND BRANCH_CODE = ? FETCH FIRST 1 ROWS ONLY",
						dateStr, timeperiod);
				if (reportRows.isEmpty()) {
					logger.info("Table sign-off pending: {} / {} / {} has no row in {}", normalizedMode, dateStr,
							timeperiod, tableName);
					return false;
				}
				foundReportRow = true;
				Map<String, Object> rRow = reportRows.get(0);
				for (Map.Entry<String, Object> e : rRow.entrySet()) {
					String key = e.getKey().toUpperCase();
					String val = e.getValue() != null ? e.getValue().toString().trim() : "";
					if ("VERIFY_FLG".equals(key) && currentTableVerifyFlg == null) {
						currentTableVerifyFlg = val;
					}
					if (!isIgnoredAutoSignOffCol(key) && !isCellNotOnScreen(normalizedMode, key)) {
						reportMap.put(key, val);
					}
				}

				List<Map<String, Object>> deptRows = jdbcTemplate.queryForList(
						"SELECT * FROM " + tableName + " WHERE BRANCH_CODE = 'DEPT' FETCH FIRST 1 ROWS ONLY");
				if (!deptRows.isEmpty()) {
					for (Map.Entry<String, Object> e : deptRows.get(0).entrySet()) {
						String key = e.getKey().toUpperCase();
						if (!isIgnoredAutoSignOffCol(key)) {
							deptMap.put(key, e.getValue() != null ? e.getValue().toString().trim() : "");
						}
					}
				}
			}

			if (!foundReportRow || "Y".equalsIgnoreCase(currentTableVerifyFlg) || deptMap.isEmpty()) {
				return false;
			}

			String sql = "SELECT CELL_NAME, VERIFY_FLG, CRO_VERIFY_FLG, CCO_VERIFY_FLG "
					+ "FROM RT_MC_DATA_RECORD r WHERE r.ID IN ("
					+ " SELECT MAX(r2.ID) FROM RT_MC_DATA_RECORD r2 "
					+ " WHERE UPPER(TRIM(r2.FORM_MODE)) = UPPER(TRIM(:formMode)) "
					+ " AND TRUNC(r2.REPORT_DATE) = TO_DATE(:reportDate, 'DD-MM-YYYY') "
					+ " AND NVL(UPPER(TRIM(r2.TIMEPERIOD)), ' ') = NVL(UPPER(TRIM(:timeperiod)), ' ') "
					+ " GROUP BY r2.CELL_NAME)";

			@SuppressWarnings("unchecked")
			List<Object[]> records = entityManager.createNativeQuery(sql)
					.setParameter("formMode", normalizedMode)
					.setParameter("reportDate", dateStr)
					.setParameter("timeperiod", timeperiod)
					.getResultList();

			Map<String, String[]> cellFlags = new HashMap<>();
			for (Object[] row : records) {
				if (row[0] == null) continue;
				String cell = row[0].toString().trim().toUpperCase();
				String vFlg = row[1] != null ? row[1].toString().trim().toUpperCase() : "";
				String croFlg = row[2] != null ? row[2].toString().trim().toUpperCase() : "";
				String ccoFlg = row[3] != null ? row[3].toString().trim().toUpperCase() : "";
				cellFlags.put(cell, new String[] { vFlg, croFlg, ccoFlg });
			}

			int totalRow = getTotalRowNumber(normalizedMode);
			String totalPrefix = totalRow > 0 ? "R" + totalRow + "_" : null;
			boolean isBankInfo = "bankinformation".equals(normalizedMode);

			Set<String> colsWithChildValue = new HashSet<>();
			for (Map.Entry<String, String> e : reportMap.entrySet()) {
				String col = e.getKey();
				if (totalPrefix != null && col.startsWith(totalPrefix)) continue;
				if (!e.getValue().isEmpty()) {
					colsWithChildValue.add(col.replaceFirst("^R\\d+_", ""));
				}
			}

			Set<String> mappedCells = mcMappingEngineService.getActiveTargetCellsForFormMode(normalizedMode);
			int requiredCount = 0;
			boolean hasNaCell = false;
			boolean hasApplicableTotal = false;
			Set<String> pendingCells = new TreeSet<>();
			for (Map.Entry<String, String> e : deptMap.entrySet()) {
				String col = e.getKey();
				String deptCfg = "-".equals(e.getValue()) ? "" : e.getValue(); // "-" means no department

				// Bank Information only renders row 22 (R22_*)
				if (isBankInfo && !col.startsWith("R22_")) {
					continue;
				}
				if (isCellNotOnScreen(normalizedMode, col)) {
					continue;
				}
				if (isNaDeptConfig(deptCfg)) {
					hasNaCell = true;
					continue;
				}

				boolean isTotalRowCell = totalPrefix != null && col.startsWith(totalPrefix);
				boolean isDeptAllocated = !deptCfg.isEmpty() && !isCalcOpOnlyDeptConfig(deptCfg);

				if (!isDeptAllocated) {
					if (!isTotalRowCell) {
						continue;
					}
					if (!deptCfg.isEmpty()) {
						hasApplicableTotal = true;
					}
					String suffix = col.replaceFirst("^R\\d+_", "");
					if (!colsWithChildValue.contains(suffix) && !mappedCells.contains(col)) {
						continue;
					}
				}

				requiredCount++;
				String[] f = cellFlags.get(col);
				if (f == null) {
					pendingCells.add(col);
					continue;
				}
				String vFlg = f[0];
				String croFlg = f[1];
				String ccoFlg = f[2];

				if (isTotalRowCell) {
					// CRO and CCO must both verify every total. A total entered by a department needs its checker first;
					// calculated and formula mapped totals have no checker step.
					boolean checkerDone = isDeptAllocated && !mappedCells.contains(col) ? "Y".equals(vFlg)
							: !"N".equals(vFlg);
					if (!checkerDone || !"Y".equals(croFlg) || !"Y".equals(ccoFlg)) {
						pendingCells.add(col);
					}
				} else {
					if (!"Y".equals(vFlg) && !"MR".equals(vFlg)) {
						pendingCells.add(col);
					}
				}
			}
			if (!pendingCells.isEmpty()) {
				logger.info("Table sign-off pending: {} / {} / {} waits for {} cell(s): {}", normalizedMode, dateStr,
						timeperiod, pendingCells.size(), pendingCells);
				return false;
			}

			if (requiredCount == 0) {
				// Nobody has anything to verify: the table counts as done only when that is because it is Not Applicable
				// (a formula mapped cell that is not set as Not Applicable still needs CRO/CCO)
				boolean hasSignedMappedCell = false;
				for (String mapped : mappedCells) {
					if (isCellNotOnScreen(normalizedMode, mapped) || isNaDeptConfig(deptMap.get(mapped))) {
						continue;
					}
					String[] f = cellFlags.get(mapped);
					if (f == null || "N".equals(f[0]) || !"Y".equals(f[1]) || !"Y".equals(f[2])) {
						logger.info("Table sign-off pending: {} / {} / {} waits for CRO and CCO on the mapped cell {}",
								normalizedMode, dateStr, timeperiod, mapped);
						return false;
					}
					hasSignedMappedCell = true;
				}
				if (!hasSignedMappedCell) {
					if (!hasNaCell || hasApplicableTotal) {
						logger.info("Table sign-off pending: {} / {} / {} has no cell to verify, but it is not fully set as Not Applicable",
								normalizedMode, dateStr, timeperiod);
					}
					return hasNaCell && !hasApplicableTotal;
				}
			}

			int rowsUpdated = rT_MC_TABLE_Service.updateVerifyFlgAndRemarks(
					normalizedMode, "Y", AUTO_SIGN_OFF_REMARKS, reportDate, timeperiod);
			System.out.println("Auto Table Sign Off (" + normalizedMode + ") Rows Verified : " + rowsUpdated);

			int mrCleaned = rT_MC_DATA_RECORD_REPO.revertMrCellsToVerified(normalizedMode, reportDate, timeperiod);
			System.out.println("Auto Table Sign Off (" + normalizedMode + ") MR Cells Cleaned to Y : " + mrCleaned);

			auditService.auditManagerVerifyActionGrouped(
					normalizedMode, dateStr, "VERIFY_ALL", AUTO_SIGN_OFF_REMARKS, timeperiod, null, null);

		} catch (Exception ex) {
			logger.warn("Auto table sign-off check failed for " + normalizedMode + " / " + dateStr + " / " + timeperiod
					+ ": " + ex.getMessage());
		}
		return false;
	}

	@PostMapping("/managerVerifyAction")
	@Transactional
	public ResponseEntity<String> managerVerifyAction(@RequestParam("formMode") String formMode,
			@RequestParam("reportDate") String reportDateStr, @RequestParam("actionType") String actionType,
			@RequestParam(value = "remarks", required = false) String remarks,@RequestParam(value = "timeperiod", required = false) String timeperiod,
			@RequestParam(value = "mrCells", required = false) String mrCellsJson) {

		try {
			SimpleDateFormat dateFormat = new SimpleDateFormat("dd-MM-yyyy");
			Date reportDate = dateFormat.parse(reportDateStr);

			if ("VERIFY_ALL".equals(actionType)) {
				int rows_updated = rT_MC_TABLE_Service.updateVerifyFlgAndRemarks(formMode,"Y", remarks, reportDate,timeperiod);
				System.out.println("Main Table Rows Verified : " + rows_updated);

				int mr_cleaned = rT_MC_DATA_RECORD_REPO.revertMrCellsToVerified(formMode, reportDate,timeperiod);
				System.out.println("MR Cells Cleaned to Y : " + mr_cleaned);
				
				auditService.auditManagerVerifyActionGrouped(formMode, reportDateStr, actionType, remarks, timeperiod, null, null);
				return ResponseEntity.ok("Report verified successfully.");

			} else if ("REVERT_MR".equals(actionType)) {
				ObjectMapper mapper = new ObjectMapper();
				List<String> cellsToRevert = mapper.readValue(mrCellsJson, new TypeReference<List<String>>() {});

				List<String> existingMrCells = rT_MC_DATA_RECORD_REPO.findCellNamesByVerifyFlg("MR", formMode, reportDate, timeperiod);

				rT_MC_DATA_RECORD_REPO.revertMrCellsToVerified(formMode, reportDate,timeperiod);
				for (String cellName : cellsToRevert) {
					int rowsAffected = rT_MC_DATA_RECORD_REPO.updateVerifyFlgwithoutremarks("MR", formMode, reportDate, cellName,timeperiod);

					if (rowsAffected == 0) {
						RT_MC_DATA_RECORD_ENTITY newRecord = new RT_MC_DATA_RECORD_ENTITY();
						newRecord.setId(rT_MC_DATA_RECORD_REPO.nextId());
						newRecord.setFormMode(formMode);
						newRecord.setReportDate(reportDate);
						newRecord.setCellName(cellName);
						newRecord.setVerifyFlg("MR");
						newRecord.setModifyFlg("C");
						newRecord.setTimeperiod(timeperiod);
						rT_MC_DATA_RECORD_REPO.save(newRecord);
					}
				}

				int rows_updated = rT_MC_TABLE_Service.updateVerifyFlgAndRemarks(formMode,"N", remarks, reportDate,timeperiod);
				System.out.println("Main Table Rows Reverted : " + rows_updated);
				
				auditService.auditManagerVerifyActionGrouped(formMode, reportDateStr, actionType, remarks, timeperiod, existingMrCells, cellsToRevert);
				return ResponseEntity.ok("Selected cells flagged for revision.");

			} else if ("REVOKE_MGR".equals(actionType)) {
				int rows_updated = rT_MC_TABLE_Service.updateVerifyFlgAndRemarks(formMode,null, remarks, reportDate,timeperiod);
				System.out.println("Main Table Rows Revoked : " + rows_updated);

				int mr_revoked = rT_MC_DATA_RECORD_REPO.revertMrCellsToVerified(formMode, reportDate,timeperiod);
				System.out.println("MR Cells Revoked to Y : " + mr_revoked);
				
				auditService.auditManagerVerifyActionGrouped(formMode, reportDateStr, actionType, remarks, timeperiod, null, null);
				return ResponseEntity.ok("Manager actions successfully revoked.");
			}

			return ResponseEntity.badRequest().body("Unknown action type.");

		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("A database error occurred.");
		}
	}
	@GetMapping("/fetchFieldDescription")
	public ResponseEntity<String> fetchFieldDescription(@RequestParam("formMode") String formMode,
			@RequestParam("fieldName") String fieldName) {

		try {
			//System.out.println("Formmode : " + formMode+" Field Nmae : "+fieldName);
			RT_MC_Description_Entity descEntity = RT_MC_Description_Repo.findTopBySectionAndElementNative(formMode, fieldName);
			String description = (descEntity != null) ? descEntity.getDescription() : null;
			//System.out.println("Descripion : " + description);
			if (description != null && !description.isEmpty()) {
				return ResponseEntity.ok(description);
			} else {
				return ResponseEntity.ok("");
			}

		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Database error");
		}
	}

	@Autowired
	MC_Service_audit_Repo MC_Service_audit_Repo;

	@GetMapping("/MC_Service_Audit/downloadExcel")
	public ResponseEntity<?> downloadExcel(@RequestParam(value = "searchType", required = false) String searchType,
			@RequestParam(value = "entry_date", required = false) String entryDate,
			@RequestParam(value = "fromDate", required = false) String fromDateStr,
			@RequestParam(value = "toDate", required = false) String toDateStr) {

		ResolvedDates dateFilter = McServiceAuditDateHelper.resolveForDownload(searchType, entryDate, fromDateStr,
				toDateStr);
		if (dateFilter.hasError()) {
			return mcAuditDownloadMessage(HttpStatus.BAD_REQUEST, dateFilter.getErrorMessage());
		}
		if (!dateFilter.hasBounds()) {
			return mcAuditDownloadMessage(HttpStatus.BAD_REQUEST, "Please select a date.");
		}

		try {
			SimpleDateFormat sdf = new SimpleDateFormat("dd-MM-yyyy");
			SimpleDateFormat timeFormat = new SimpleDateFormat("hh:mm a");
			Pattern pattern = Pattern.compile("(.*?):\\s*OldValue:\\s*(.*?),\\s*NewValue:\\s*(.*)");

			List<MC_Service_audit_entity> logs;
			if (dateFilter.isExclusiveEnd()) {
				logs = MC_Service_audit_Repo.findByEntryTimeRange(dateFilter.getStartInclusive(),
						dateFilter.getEndBound());
			} else {
				logs = MC_Service_audit_Repo.findByEntryTimeBetween(dateFilter.getStartInclusive(),
						dateFilter.getEndBound());
			}

			if (logs == null || logs.isEmpty()) {
				return mcAuditDownloadMessage(HttpStatus.OK, "No records found");
			}

			Workbook workbook = new XSSFWorkbook();
			Sheet sheet = workbook.createSheet("Service Audit");

			sheet.setColumnWidth(0, 4000);
			sheet.setColumnWidth(1, 3000);
			sheet.setColumnWidth(2, 3500);
			sheet.setColumnWidth(3, 4000);
			sheet.setColumnWidth(4, 4000);
			sheet.setColumnWidth(5, 3000);
			sheet.setColumnWidth(6, 2500);
			sheet.setColumnWidth(7, 2500);
			sheet.setColumnWidth(8, 3000);

			Row headerRow = sheet.createRow(0);
			String[] columns = { "Screen Name", "Function Code", "Field Name", "Old Value", "New Value", "User", "Date",
					"Time", "Quarter"  };

			CellStyle headerStyle = workbook.createCellStyle();
			Font headerFont = workbook.createFont();
			headerFont.setBold(true);
			headerStyle.setFont(headerFont);
			headerStyle.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
			headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
			headerStyle.setBorderBottom(BorderStyle.THIN);
			headerStyle.setBorderTop(BorderStyle.THIN);
			headerStyle.setBorderRight(BorderStyle.THIN);
			headerStyle.setBorderLeft(BorderStyle.THIN);

			for (int i = 0; i < columns.length; i++) {
				Cell cell = headerRow.createCell(i);
				cell.setCellValue(columns[i]);
				cell.setCellStyle(headerStyle);
			}

			CellStyle dataCellStyle = workbook.createCellStyle();
			dataCellStyle.setBorderBottom(BorderStyle.THIN);
			dataCellStyle.setBorderTop(BorderStyle.THIN);
			dataCellStyle.setBorderRight(BorderStyle.THIN);
			dataCellStyle.setBorderLeft(BorderStyle.THIN);
			dataCellStyle.setWrapText(true);
			dataCellStyle.setVerticalAlignment(VerticalAlignment.TOP);

			Font fieldHeaderFont = workbook.createFont();
			fieldHeaderFont.setBold(true);
			CellStyle fieldHeaderStyle = workbook.createCellStyle();
			fieldHeaderStyle.setFont(fieldHeaderFont);
			fieldHeaderStyle.setBorderBottom(BorderStyle.THIN);
			fieldHeaderStyle.setBorderTop(BorderStyle.THIN);
			fieldHeaderStyle.setBorderRight(BorderStyle.THIN);
			fieldHeaderStyle.setBorderLeft(BorderStyle.THIN);
			fieldHeaderStyle.setAlignment(HorizontalAlignment.LEFT);
			fieldHeaderStyle.setWrapText(true);

			int rowNum = 1;

			for (MC_Service_audit_entity log : logs) {
				String currentFuncCode = log.getFunc_code() != null ? log.getFunc_code() : "";
				String funcCodeUpper = currentFuncCode.toUpperCase();
				String modiDetails = log.getModi_details() != null ? log.getModi_details() : "";
				String fieldHeader = log.getFIELD_HEADER();

				String isModifiedFlag = log.getISMODIFIED() != null ? log.getISMODIFIED() : "";

				String dateStr = log.getEntry_time() != null ? sdf.format(log.getEntry_time()) : "";
				String timeStr = log.getEntry_time() != null ? timeFormat.format(log.getEntry_time()) : "";
				String quarterStr = log.getQuarter();
				String screenName = log.getAudit_screen() != null ? log.getAudit_screen() : "";
				String userName = log.getEntry_user() != null ? log.getEntry_user() : "";

				boolean showDetailedRows = "Y".equalsIgnoreCase(isModifiedFlag);
				boolean hasHeader = fieldHeader != null && !fieldHeader.trim().isEmpty() && !fieldHeader.equals("null");

				int startRowForLog = rowNum;

				if (showDetailedRows && !modiDetails.isEmpty()) {

					if (hasHeader) {
						Row fieldHeaderRow = sheet.createRow(rowNum);
						for (int c = 0; c < 9; c++) {
							Cell cell = fieldHeaderRow.createCell(c);
							cell.setCellStyle(fieldHeaderStyle);
						}

						fieldHeaderRow.getCell(0).setCellValue(screenName);
						fieldHeaderRow.getCell(1).setCellValue(currentFuncCode);
						fieldHeaderRow.getCell(5).setCellValue(userName);
						fieldHeaderRow.getCell(6).setCellValue(dateStr);
						fieldHeaderRow.getCell(7).setCellValue(timeStr);
						fieldHeaderRow.getCell(8).setCellValue(quarterStr);

						fieldHeaderRow.getCell(2).setCellValue(fieldHeader);
						sheet.addMergedRegion(new CellRangeAddress(rowNum, rowNum, 2, 4));
						rowNum++;
					}

					String[] changes = modiDetails.split("\\|\\|\\|");
					for (String change : changes) {
						Matcher matcher = pattern.matcher(change);
						Row dataRow = sheet.createRow(rowNum);

						for (int c = 0; c < 9; c++) {
							Cell cell = dataRow.createCell(c);
							cell.setCellStyle(dataCellStyle);
						}

						dataRow.getCell(0).setCellValue(screenName);
						dataRow.getCell(1).setCellValue(currentFuncCode);
						dataRow.getCell(5).setCellValue(userName);
						dataRow.getCell(6).setCellValue(dateStr);
						dataRow.getCell(7).setCellValue(timeStr);
						dataRow.getCell(8).setCellValue(quarterStr);

						if (matcher.find()) {
							String fieldName = matcher.group(1).trim();
							String oldValue = matcher.group(2).trim();
							String newValue = matcher.group(3).trim();

							dataRow.getCell(2).setCellValue(fieldName);
							dataRow.getCell(3).setCellValue(
									"ADD".equals(funcCodeUpper) ? "-" : (oldValue.equals("null") ? "-" : oldValue));
							dataRow.getCell(4).setCellValue(newValue.equals("null") ? "-" : newValue);
						} else {
							dataRow.getCell(2).setCellValue(change);
							dataRow.getCell(3).setCellValue("-");
							dataRow.getCell(4).setCellValue("-");
						}

						dataRow.setHeightInPoints(25);
						rowNum++;
					}
				} else {
					Row singleRow = sheet.createRow(rowNum);

					for (int c = 0; c < 9; c++) {
						Cell cell = singleRow.createCell(c);
						cell.setCellStyle(dataCellStyle);
					}

					singleRow.getCell(0).setCellValue(screenName);
					singleRow.getCell(1).setCellValue(currentFuncCode);
					singleRow.getCell(5).setCellValue(userName);
					singleRow.getCell(6).setCellValue(dateStr);
					singleRow.getCell(7).setCellValue(timeStr);
					singleRow.getCell(8).setCellValue(quarterStr);

					String centerText = "";
					if (hasHeader) {
						centerText = fieldHeader;
					} else if (modiDetails != null && !modiDetails.trim().isEmpty() && !modiDetails.equals("null")) {
						centerText = modiDetails;
					}

					singleRow.getCell(2).setCellValue(centerText);
					sheet.addMergedRegion(new CellRangeAddress(rowNum, rowNum, 2, 4));

					singleRow.setHeightInPoints(25);
					rowNum++;
				}

				if (rowNum - startRowForLog > 1) {
					sheet.addMergedRegion(new CellRangeAddress(startRowForLog, rowNum - 1, 0, 0));
					sheet.addMergedRegion(new CellRangeAddress(startRowForLog, rowNum - 1, 1, 1));
					sheet.addMergedRegion(new CellRangeAddress(startRowForLog, rowNum - 1, 5, 5));
					sheet.addMergedRegion(new CellRangeAddress(startRowForLog, rowNum - 1, 6, 6));
					sheet.addMergedRegion(new CellRangeAddress(startRowForLog, rowNum - 1, 7, 7));
					sheet.addMergedRegion(new CellRangeAddress(startRowForLog, rowNum - 1, 8, 8));

					for (int rowIdx = startRowForLog; rowIdx < rowNum; rowIdx++) {
						Row r = sheet.getRow(rowIdx);
						if (r != null) {
							int[] colsToCenter = { 0, 1, 5, 6, 7, 8};
							for (int c : colsToCenter) {
								if (r.getCell(c) != null) {
									r.getCell(c).getCellStyle().setVerticalAlignment(VerticalAlignment.CENTER);
								}
							}
						}
					}
				}
			}

			for (int i = 0; i < columns.length; i++) {
				sheet.autoSizeColumn(i);
			}

			ByteArrayOutputStream out = new ByteArrayOutputStream();
			workbook.write(out);
			workbook.close();

			HttpHeaders headers = new HttpHeaders();
			headers.setContentType(
					MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"));
			headers.setContentDispositionFormData("attachment", "Service_Audit_Report.xlsx");
			headers.setCacheControl("must-revalidate, post-check=0, pre-check=0");

			return new ResponseEntity<>(out.toByteArray(), headers, HttpStatus.OK);

		} catch (Exception e) {
			logger.error("Market Conduct Service Audit download failed", e);
			return mcAuditDownloadMessage(HttpStatus.INTERNAL_SERVER_ERROR,
					"Unable to download the audit report. Please try again.");
		}
	}

	private ResponseEntity<Map<String, String>> mcAuditDownloadMessage(HttpStatus status, String message) {
		Map<String, String> body = new HashMap<String, String>();
		body.put("message", message);
		return ResponseEntity.status(status).contentType(MediaType.APPLICATION_JSON).body(body);
	}
	@GetMapping("/signofftablestatus")
	@Transactional
	public ResponseEntity<Map<String, Object>> getSystemStatus(
            @RequestParam(required = false) String reportDate,
            @RequestParam(required = false) String timePeriod) {
        Set<String> notApplicableTables = new HashSet<>();
        if (reportDate != null && !reportDate.trim().isEmpty()
                && timePeriod != null && !timePeriod.trim().isEmpty()) {
            try {
                Date parsedDate = new SimpleDateFormat("dd-MM-yyyy").parse(reportDate.trim());
                for (String fm : MCSO_FORM_MODES) {
                    if ("conductcultureassessment".equals(fm) && !"YEARLY".equals(timePeriod)) {
                        continue;
                    }
                    if (autoSignOffTableIfAllVerified(fm, parsedDate, timePeriod, reportDate.trim())) {
                        notApplicableTables.add(fm);
                    }
                }
            } catch (Exception e) {
                logger.warn("Could not parse reportDate '{}' for auto sign-off check: {}", reportDate, e.getMessage());
            }
        }
        List<Map<String, Object>> tableStatuses = new ArrayList<>();

        addTableStatus(tableStatuses, "Bank Information", safeFirstVerifyFlg(RT_MC_TABLE1_REPO.findByReportDateAndBranchCode(reportDate, timePeriod), RT_MC_TABLE1_ENTITY::getVERIFY_FLG));
        addTableStatus(tableStatuses, "Bank Consumers", safeFirstVerifyFlg(RT_MC_TABLE2_1_REPO.findByReportDateAndBranchCode(reportDate, timePeriod), RT_MC_TABLE2_1_ENTITY::getVERIFY_FLG));
        addTableStatus(tableStatuses, "Complaints", safeFirstVerifyFlg(RT_MC_TABLE3_REPO.findByReportDateAndBranchCode(reportDate, timePeriod), RT_MC_TABLE3_ENTITY::getVERIFY_FLG));
        addTableStatus(tableStatuses, "Retail Products", safeFirstVerifyFlg(RT_MC_TABLE4_1_REPO.findByReportDateAndBranchCode(reportDate, timePeriod), RT_MC_TABLE4_1_ENTITY::getVERIFY_FLG));
        addTableStatus(tableStatuses, "Bank Employee", safeFirstVerifyFlg(RT_MC_TABLE5_REPO.findByReportDateAndBranchCode(reportDate, timePeriod), RT_MC_TABLE5_ENTITY::getVERIFY_FLG));
        addTableStatus(tableStatuses, "Trainings", safeFirstVerifyFlg(RT_MC_TABLE6_REPO.findByReportDateAndBranchCode(reportDate, timePeriod), RT_MC_TABLE6_ENTITY::getVERIFY_FLG));
        addTableStatus(tableStatuses, "Additional Informaion", safeFirstVerifyFlg(RT_MC_TABLE7_1_REPO.findByReportDateAndBranchCode(reportDate, timePeriod), RT_MC_TABLE7_1_ENTITY::getVERIFY_FLG));
        addTableStatus(tableStatuses, "Islamic Banking", safeFirstVerifyFlg(RT_MC_TABLE8_REPO.findByReportDateAndBranchCode(reportDate, timePeriod), RT_MC_TABLE8_ENTITY::getVERIFY_FLG));

        System.out.println("Timeperiod : "+timePeriod);
        if ("YEARLY".equals(timePeriod)) {
            addTableStatus(tableStatuses, "Conduct Cultureassessment", safeFirstVerifyFlg(RT_MC_TABLE9_REPO.findByReportDateAndBranchCode(reportDate, timePeriod), RT_MC_TABLE9_ENTITY::getVERIFY_FLG));
        }
        // Not Applicable tables need no verification, so show them as ticked (statuses are in MCSO_FORM_MODES order)
        for (int i = 0; i < tableStatuses.size(); i++) {
            if (notApplicableTables.contains(MCSO_FORM_MODES[i])) {
                tableStatuses.get(i).put("flag", "Y");
            }
        }
        String savedRemarks = RT_MC_TABLE1_REPO.findSignOffRemarks(reportDate,timePeriod);
        if (savedRemarks == null) {
            savedRemarks = ""; 
        }
        
        Map<String, Object> responseData = new HashMap<>();
        responseData.put("statuses", tableStatuses);
        responseData.put("remarks", savedRemarks);
        
        return ResponseEntity.ok(responseData); 
    }

    private <T> String safeFirstVerifyFlg(List<T> rows, java.util.function.Function<T, String> extractor) {
        if (rows == null || rows.isEmpty() || rows.get(0) == null) {
            return null;
        }
        return extractor.apply(rows.get(0));
    }

    private void addTableStatus(List<Map<String, Object>> list, String tableName, String flag) {
        Map<String, Object> statusMap = new HashMap<>();
        statusMap.put("tableName", tableName);
        statusMap.put("flag", flag);
        list.add(statusMap);
    }
    @PostMapping("/signoffsave")
    public ResponseEntity<?> saveSystemStatusRemarks(@RequestBody Map<String, String> payload) {
        
        String reportDate = payload.get("reportDate");
        String timePeriod = payload.get("timePeriod");
        String remarks = payload.get("remarks");

        try {
             rT_MC_TABLE_Service.saveSignOffRemarks(reportDate, timePeriod, remarks);
            
            System.out.println("Received Report Date: " + reportDate);
            System.out.println("Received Time Period: " + timePeriod);
            System.out.println("Received Remarks: " + remarks);
            auditService.auditMCEntitymanual("Final Sign Off", reportDate,
            		"RBS Market Conduct Reports",
					"All Market Conduct Report Tables",null,"Sign Off Successfull",null);
            
            return ResponseEntity.ok().body("{\"message\": \"Saved successfully\"}");
            
		} catch (Exception e) {
			e.printStackTrace();
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
					.body("{\"error\": \"Failed to save remarks\"}");
		}
    }
    @ResponseBody
    @GetMapping("/checkDataAvailability")
    public Map<String, Object> checkDataAvailability(
            @RequestParam("reportDate") String reportDate,
            @RequestParam("timeperiod") String timeperiod) {

        Map<String, Object> response = new HashMap<>();

        try {
            boolean isexistingRecord = verifyDataAvailability(reportDate, timeperiod);
            
            if (isexistingRecord) {
                response.put("exists", true);
                response.put("canGenerate", false);
                response.put("missingMessage", "");
                return response;
            }

            response.put("exists", false);
            
            List<String> missingItems = getMissingPrerequisites(reportDate, timeperiod);
            
            if (missingItems.isEmpty()) {
                response.put("canGenerate", true);
                response.put("missingMessage", "");
            } else {
                response.put("canGenerate", false);
                
                StringBuilder msgBuilder = new StringBuilder("Cannot generate report. The following required periods are missing:<br><ul style='margin-top: 8px; margin-bottom: 0; padding-left: 20px;'>");
                for (String item : missingItems) {
                    msgBuilder.append("<li><strong>").append(item).append("</strong></li>");
                }
                msgBuilder.append("</ul>");
                
                response.put("missingMessage", msgBuilder.toString());
            }

        } catch (Exception e) {
            response.put("exists", false);
            response.put("canGenerate", false);
            response.put("missingMessage", "Server error while verifying report availability.");
            e.printStackTrace();
        }

        return response;
    }
    @ResponseBody
    @PostMapping("/generateReportProcedures")
    public Map<String, Object> generateReportProcedures(
            @RequestParam("reportDate") String reportDate,
            @RequestParam("timeperiod") String timeperiod) {

        Map<String, Object> response = new HashMap<>();

        try {
            String callSql = "{call COMMON_RT_MC_TRIGGERING_PROCEDURE(?, ?,'ALL')}";
            
            jdbcTemplate.update(callSql, reportDate, timeperiod);

            response.put("success", true);
            response.put("errorMessage", "");

        } catch (Exception e) {
            response.put("success", false);
            String errorMsg = e.getMessage() != null ? e.getMessage() : "Unknown database error occurred.";
            response.put("errorMessage", "Procedure execution failed: " + errorMsg);
            
            e.printStackTrace();
        }

        return response;
    }

	private boolean verifyDataAvailability(String reportDate, String timeperiod) {
		if (reportDate == null || reportDate.trim().isEmpty()) {
			return false;
		}

		int count1 = RT_MC_TABLE1_REPO.countByReportDateAndTimeperiod(reportDate, timeperiod);
		int count2 = RT_MC_TABLE2_1_REPO.countByReportDateAndTimeperiod(reportDate, timeperiod);
		int count3 = RT_MC_TABLE3_REPO.countByReportDateAndTimeperiod(reportDate, timeperiod);
		int count4 = RT_MC_TABLE4_1_REPO.countByReportDateAndTimeperiod(reportDate, timeperiod);
		int count5 = RT_MC_TABLE5_REPO.countByReportDateAndTimeperiod(reportDate, timeperiod);
		int count6 = RT_MC_TABLE6_REPO.countByReportDateAndTimeperiod(reportDate, timeperiod);
		int count7 = RT_MC_TABLE7_1_REPO.countByReportDateAndTimeperiod(reportDate, timeperiod);
		int count8 = RT_MC_TABLE8_REPO.countByReportDateAndTimeperiod(reportDate, timeperiod);

		boolean baseDataExists = (count1 > 0) && (count2 > 0) && (count3 > 0) && (count4 > 0) && (count5 > 0)
				&& (count6 > 0) && (count7 > 0) && (count8 > 0);
		if (!baseDataExists) {
			return false;
		}
		if ("YEARLY".equalsIgnoreCase(timeperiod)) {
			int count9 = RT_MC_TABLE9_REPO.countByReportDateAndTimeperiod(reportDate, timeperiod);
			if (count9 == 0) {
				return false;
			}
		}
		return true;

	}

	private List<String> getMissingPrerequisites(String reportDate, String timeperiod) {
		List<String> missing = new ArrayList<>();
		if (reportDate == null || reportDate.trim().isEmpty()) {
			missing.add("Invalid report date provided.");
			return missing;
		}

		DateTimeFormatter formatter = DateTimeFormatter.ofPattern("dd-MM-yyyy");
		LocalDate targetDate = LocalDate.parse(reportDate, formatter);

		if ("QUARTERLY".equalsIgnoreCase(timeperiod)) {
			boolean isQuarterlyTarget = true;
			missing.addAll(getMissingPastQuarters(targetDate, 4, formatter, isQuarterlyTarget));

		} else if ("YEARLY".equalsIgnoreCase(timeperiod)) {
			boolean isQuarterlyTarget = false;
			missing.addAll(getMissingPastQuarters(targetDate, 4, formatter, isQuarterlyTarget));
		}
		return missing;
	}

	private List<String> getMissingPastQuarters(LocalDate targetDate, int quartersToCheck, DateTimeFormatter formatter,
			boolean isQuarterlyTarget) {
		List<String> missingQuarters = new ArrayList<>();
		LocalDate currentDate = targetDate;

		String[] quarterOrdinals = { "1st", "2nd", "3rd", "4th" };

		if (isQuarterlyTarget) {
			currentDate = currentDate.minusMonths(3).with(TemporalAdjusters.lastDayOfMonth());
		}

		for (int i = 0; i < quartersToCheck; i++) {
			String pastQuarterString = currentDate.format(formatter);

			if (!verifyDataAvailability(pastQuarterString, "QUARTERLY")) {
				int month = currentDate.getMonthValue();
				int quarter = (month - 1) / 3 + 1;
				String ordinalString = quarterOrdinals[quarter - 1];
				missingQuarters.add(ordinalString + " Quarter Report for " + currentDate.getYear() + " ("
						+ pastQuarterString + ")");
			}
			currentDate = currentDate.minusMonths(3).with(TemporalAdjusters.lastDayOfMonth());
		}

		return missingQuarters;
	}
	@Autowired
	RT_MC_DEPARTMENT_SIGNOFF_REPO mcSignOffRepo;
	@Autowired
	UserProfileRep userProfileRep;
	private final Iterable<String[]> MCSO_DEPARTMENTS = () -> {
		Map<String, Set<Integer>> deptTables = new LinkedHashMap<>();
		String[] formModes = RT_MC_NavigationController.MCSO_FORM_MODES;           // position + 1 = table number
		for (int i = 0; i < formModes.length; i++) {

			// the DB table(s) of this form: tables 2, 4 and 7 are split in two parts, so ask the service for both
			Set<String> dbTables = new LinkedHashSet<>();
			dbTables.add(rT_MC_TABLE_Service.getMainTableName(formModes[i], "R7_X"));
			dbTables.add(rT_MC_TABLE_Service.getMainTableName(formModes[i], "R99_X"));

			for (String t : dbTables) {
				if (t == null || t.trim().isEmpty()) continue;
				List<Map<String, Object>> rows;
				try {
					rows = jdbcTemplate.queryForList("SELECT * FROM " + t
							+ " WHERE BRANCH_CODE = 'DEPT'");
				} catch (Exception ex) {
					continue;
				}
				if (rows.isEmpty()) continue;

				for (Map.Entry<String, Object> c : rows.get(0).entrySet()) {
					String col = c.getKey().toUpperCase();
					// only the cell columns (R<row>_...); skip label columns and empty cells
					if (!col.matches("R\\d+_.*") || c.getValue() == null) continue;
					if (col.endsWith("_BANK") || col.endsWith("_PRODUCT") || col.endsWith("_EMP_TYPE")
							|| col.endsWith("_SR_NO") || col.endsWith("_ASES_CLASS")) continue;

					for (String d : c.getValue().toString().split(",")) {
						String dept = d.trim();
						if (dept.isEmpty() || "all".equalsIgnoreCase(dept)) continue;   // "all" = every department
						deptTables.computeIfAbsent(dept, x -> new java.util.TreeSet<Integer>()).add(i + 1);
					}
				}
			}
		}

		List<String[]> out = new ArrayList<>();
		for (Map.Entry<String, Set<Integer>> e : deptTables.entrySet()) {
			java.util.StringJoiner nos = new java.util.StringJoiner(", ");
			for (Integer n : e.getValue()) nos.add(String.valueOf(n));
			out.add(new String[] { e.getKey(), nos.toString() });                  // { "CFO", "1, 4, 7, 9" }
		}
		return out.iterator();
	};

		/** Table number (1-9) = position + 1. */
		private static final String[] MCSO_FORM_MODES = { "bankinformation", "bankconsumers", "complaints", "retailproducts",
				"bankemployee", "trainings", "additionalinformation", "islamicbanking", "conductcultureassessment" };

		private static final String[] MCSO_TABLE_NAMES = { "Bank Information", "Bank Consumers", "Complaints",
				"Retail Products", "Bank Employee", "Trainings", "Additional Information", "Islamic Banking",
				"Conduct Culture Assessment" };
         
		/** Audit actions that mean "a maker entered / changed data". */
		private static final List<String> MCSO_MAKER_ACTIONS = Arrays.asList("ADD", "MODIFY",
				"SAVE AND PROCEED TO VERIFY");
		
		/** Only entries made by a login with this role count as the maker. */
		private static final String MCSO_MAKER_ROLE = "USR-M";

		// ---------------------------------------------------------------- helpers

		/** Only USR-C logins get the sign off button. */
		private boolean mcsoIsUsrC(HttpServletRequest req) {
			return "USR-C".equalsIgnoreCase((String) req.getSession().getAttribute("ROLEID"));
		}
		
		private boolean mcsoIsLocked(HttpServletRequest req, String reportDateStr, String timeperiod)
		        throws java.text.ParseException {
		    String role = (String) req.getSession().getAttribute("ROLEID");
		    if (!"USR-C".equalsIgnoreCase(role)) return false;
		    if (reportDateStr == null || reportDateStr.trim().isEmpty() || timeperiod == null) return false;
		    String departments = mcSignOffRepo.findDepartmentByUserId(mcsoUser(req));
		    if (departments == null) return false;
		    String tp = timeperiod.trim().toUpperCase();
		    Date rd = new SimpleDateFormat("dd-MM-yyyy").parse(reportDateStr);
		    for (String dept : departments.split(",")) {
		        if (dept.trim().isEmpty()) continue;
		        // a sign-off exists for this period: stay locked, only open cells are editable
		        if (mcSignOffRepo.findFirstByFormModeAndReportDateAndTimeperiodAndDepartmentIgnoreCaseAndDelFlgOrderByIdDesc(
		                "ALL", rd, tp, dept.trim(), "N") != null) {
		            return true;
		        }
		    }
		    return false;
		}
		/** Admin logins (maker / checker). */
		private boolean mcsoIsAdmin(HttpServletRequest req) {
		    String role = (String) req.getSession().getAttribute("ROLEID");
		    return "ADM-M".equalsIgnoreCase(role) || "ADM-C".equalsIgnoreCase(role);
		}

		/** Cells of every department signed off for this report date + period.
		 *  Admin stays locked on all of them, even a cell a manager reverted (only USR-C can edit those). */
		private Set<String> mcsoSignedOffCells(String reportDateStr, String timeperiod) throws java.text.ParseException {
		    Set<String> locked = new LinkedHashSet<>();
		    if (reportDateStr == null || reportDateStr.trim().isEmpty() || timeperiod == null) return locked;
		    String tp = timeperiod.trim().toUpperCase();
		    Date rd = new SimpleDateFormat("dd-MM-yyyy").parse(reportDateStr);

		    Set<String> depts = new LinkedHashSet<>();
		    for (RT_MC_DEPARTMENT_SIGNOFF_ENTITY s :
		            mcSignOffRepo.findByFormModeAndReportDateAndTimeperiodAndDelFlgOrderBySnoAsc("ALL", rd, tp, "N")) {
		        if (s.getDepartment() != null && !s.getDepartment().trim().isEmpty()) depts.add(s.getDepartment().trim());
		    }
		    for (String dept : depts) {
		        for (Map.Entry<String, Set<String>> e : mcsoDeptCells(dept).entrySet()) {
		            locked.addAll(e.getValue());
		        }
		    }
		    return locked;
		}

		/** Saved cells of the user's department that are not verified = revoked / reverted by Admin / Manager. */
		private Set<String> mcsoOpenCells(HttpServletRequest req, String reportDateStr, String timeperiod) {
		    Set<String> open = new LinkedHashSet<>();
		    String departments = mcSignOffRepo.findDepartmentByUserId(mcsoUser(req));
		    if (departments == null || reportDateStr == null || timeperiod == null) return open;
		    String tp = timeperiod.trim().toUpperCase();
		    for (String dept : departments.split(",")) {
		        if (dept.trim().isEmpty()) continue;
		        for (Map.Entry<String, Set<String>> e : mcsoDeptCells(dept.trim()).entrySet()) {
		            if (e.getValue().isEmpty()) continue;
		            Map<String, String> verify = new HashMap<>();
		            for (Object[] r : mcSignOffRepo.findCellStates(e.getKey(), reportDateStr, tp)) {
		                verify.put(String.valueOf(r[0]), r[2] == null ? "" : String.valueOf(r[2]));
		            }
		            for (String c : e.getValue()) {
		                if (verify.containsKey(c) && !"Y".equals(verify.get(c))) open.add(c);
		            }
		        }
		    }
		    return open;
		}

		private boolean mcsoIsExecAction(HttpServletRequest req, String execRole, String source) {
			String designation = (String) req.getSession().getAttribute("DESIGNATION");
			if (designation == null) return false;
			String d = designation.trim().toUpperCase();
			if (!"CRO".equals(d) && !"CCO".equals(d)) return false;
			return (execRole != null && d.equalsIgnoreCase(execRole.trim())) || "System Auto-Revert".equals(source);
		}

		private String mcsoUser(HttpServletRequest req) {
			return (String) req.getSession().getAttribute("USERID");
		}

		private int mcsoTableIndex(String formMode) {
			return formMode == null ? -1 : Arrays.asList(MCSO_FORM_MODES).indexOf(formMode.trim().toLowerCase());
		}

		/** Departments usually listed for the given table, in list order (used only for the row number). */
		private List<String> mcsoDepartmentsFor(int tableIdx) {
			String no = String.valueOf(tableIdx + 1);
			List<String> out = new ArrayList<>();
			for (String[] d : MCSO_DEPARTMENTS) {
				for (String n : d[1].split(",")) {
					if (n.trim().equals(no)) {
						out.add(d[0]);
						break;
					}
				}
			}
			return out;
		}

		/** The logged-in user's department (from the user profile) as spelled in MCSO_DEPARTMENTS, or null. */
		private String mcsoDepartmentOf(String userId) {
			if (userId == null) return null;
			String dep = mcSignOffRepo.findDepartmentByUserId(userId);
			if (dep == null) return null;
			for (String[] d : MCSO_DEPARTMENTS) {
				if (d[0].trim().equalsIgnoreCase(dep.trim())) return d[0];
			}
			return null;
		}

		/** "Name (ID)", or just the ID when the name is not known. */
		private String mcsoNameAndId(String name, String id) {
			if (id == null || id.trim().isEmpty()) return "";
			return (name == null || name.trim().isEmpty()) ? id : name.trim() + " (" + id + ")";
		}

		/** Name on one line, ID on the line below (used in the PDF). */
		private String mcsoNameNlId(String name, String id) {
			if (id == null || id.trim().isEmpty()) return "";
			return (name == null || name.trim().isEmpty()) ? "(" + id + ")" : name.trim() + "\n(" + id + ")";
		}

		private String mcsoPeriodLabel(Date reportDate, String timeperiod) {
			Calendar c = Calendar.getInstance();
			c.setTime(reportDate);
			int year = c.get(Calendar.YEAR);
			if ("YEARLY".equalsIgnoreCase(timeperiod)) {
				return "Yearly - " + year;
			}
			int q = c.get(Calendar.MONTH) / 3 + 1;
			return "Quarter " + q + " - " + year + " (" + new SimpleDateFormat("dd-MM-yyyy").format(reportDate) + ")";
		}

		private String mcsoFmt(Date d) {
			return d == null ? "" : new SimpleDateFormat("dd.MM.yyyy HH:mm").format(d);
		}

		/** The same time without the milliseconds, so the DB shows 6:27:22 PM and not 6:27:22.326000000 PM. */
		private Date mcsoSec(Date d) {
			return d == null ? null : new Date((d.getTime() / 1000) * 1000);
		}

		private String mcsoYesNo(String flag) {
			return "Y".equalsIgnoreCase(flag) ? "Yes" : "No";
		}

		private String mcsoNorm(String s) {
			return s.replaceAll("\\s+", " ").trim().toLowerCase();
		}

		/**
		 * Last data entry (ADD / MODIFY / SAVE AND PROCEED TO VERIFY) made by a USR-M login (not ADM-M) in the column(s)
		 * this checker sees on the table. An audit row's FIELD_HEADER is "<row> - <column header>", so an entry belongs
		 * to the column when its header ends with that column's header. Returns null when there is no such entry.
		 */
		private MC_Service_audit_entity mcsoLastMakerEntry(String formMode, String reportDateStr, String timeperiod,
				String screen, List<String> cells) {
			List<String> clean = new ArrayList<>();
			if (cells != null) {
				for (String c : cells) {
					if (c != null && !c.trim().isEmpty() && clean.size() < 900) clean.add(c.trim());
				}
			}
			if (clean.isEmpty()) return null;
			Set<String> headers = new LinkedHashSet<>();
			for (String h : mcSignOffRepo.findColumnHeaders(formMode, reportDateStr, timeperiod, clean)) {
				if (h != null && !h.trim().isEmpty()) headers.add(mcsoNorm(h));
			}
			if (headers.isEmpty()) return null;
			Map<String, Boolean> isMaker = new HashMap<>();            // login id -> has the maker role (looked up once)
			for (MC_Service_audit_entity a : mcSignOffRepo.findMakerEntries(screen, reportDateStr, MCSO_MAKER_ACTIONS)) {
				String fh = a.getFIELD_HEADER();
				if (fh == null) continue;
				String t = mcsoNorm(fh);
				boolean inColumn = false;
				for (String h : headers) {
					if (t.endsWith(h)) { inColumn = true; break; }
				}
				if (!inColumn) continue;
				String uid = a.getEntry_user();
				if (uid == null || uid.trim().isEmpty()) continue;
				Boolean ok = isMaker.get(uid);
				if (ok == null) {
					UserProfile up = userProfileRep.getRole(uid);
					String role = up == null ? null : up.getRole_id();
					ok = role != null && MCSO_MAKER_ROLE.equalsIgnoreCase(role.trim());
					isMaker.put(uid, ok);
				}
				if (ok) return a;                       // newest first, so this is the last USR-M entry
			}
			return null;
		}

		/**
		 * Counts the cells the checker had to verify. "cells" are the cells the page sent (only the ones this login can
		 * see and verify). A cell counts only when it has a saved entry; it is done when its verify flag is Y.
		 */
		private Map<String, Object> mcsoCellProgress(String formMode, String reportDateStr, String timeperiod,
				List<String> cells) {
			Map<String, String> verify = new HashMap<>();
			for (Object[] r : mcSignOffRepo.findCellStates(formMode, reportDateStr, timeperiod)) {
				verify.put(String.valueOf(r[0]), r[2] == null ? "" : String.valueOf(r[2]));
			}
			Set<String> unique = new LinkedHashSet<>();
			if (cells != null) {
				for (String c : cells) {
					if (c != null && !c.trim().isEmpty()) unique.add(c.trim());
				}
			}
			int done = 0, total = 0;
			List<String> missing = new ArrayList<>();
			for (String c : unique) {
				total++;
				if ("Y".equals(verify.get(c))) done++;
				else if (missing.size() < 15) missing.add(c);
			}
			Map<String, Object> m = new LinkedHashMap<>();
			m.put("total", total);
			m.put("done", done);
			m.put("missing", missing);
			return m;
		}

		private boolean mcsoAllDone(Map<String, Object> progress) {
			int total = (Integer) progress.get("total");
			return total > 0 && total == (Integer) progress.get("done");
		}

		/** false = count only the columns that name the department; true = also the columns marked "all". */
		private static final boolean MCSO_INCLUDE_ALL_COLUMNS = true;

		/**
		 * Read live from the DEPT row of every table (nothing is hard-coded): for each form mode, the cell columns that
		 * belong to the department. New columns or new department assignments are picked up automatically.
		 */
		private static final long MCSO_CACHE_MS = 60_000L;   // department assignments rarely change; 60 s keeps it dynamic
		private final Map<String, Object[]> mcsoCellCache = new java.util.concurrent.ConcurrentHashMap<>();

		/** Cached for 60 seconds so the popup, the status check and the submit do not each scan every table. */
		@SuppressWarnings("unchecked")
		private Map<String, Set<String>> mcsoDeptCells(String dept) {
			String key = dept.trim().toUpperCase();
			Object[] hit = mcsoCellCache.get(key);
			if (hit != null && System.currentTimeMillis() - (Long) hit[0] < MCSO_CACHE_MS) {
				return (Map<String, Set<String>>) hit[1];
			}
			Map<String, Set<String>> fresh = mcsoDeptCellsLoad(dept);
			mcsoCellCache.put(key, new Object[] { System.currentTimeMillis(), fresh });
			return fresh;
		}

		private Map<String, Set<String>> mcsoDeptCellsLoad(String dept) {
			Map<String, Set<String>> out = new LinkedHashMap<>();
			for (String fm : MCSO_FORM_MODES) {
				Set<String> cells = new LinkedHashSet<>();
				Set<String> dbTables = new LinkedHashSet<>();
				dbTables.add(rT_MC_TABLE_Service.getMainTableName(fm, "R7_X"));
				dbTables.add(rT_MC_TABLE_Service.getMainTableName(fm, "R99_X"));
				for (String t : dbTables) {
					if (t == null || t.trim().isEmpty()) continue;
					List<Map<String, Object>> rows;
					try {
						rows = jdbcTemplate.queryForList("SELECT * FROM " + t + " WHERE BRANCH_CODE = 'DEPT'");
					} catch (Exception ex) {
						continue;
					}
					if (rows.isEmpty()) continue;
					for (Map.Entry<String, Object> c : rows.get(0).entrySet()) {
						String col = c.getKey().toUpperCase();
						if (!col.matches("R\\d+_.*") || c.getValue() == null) continue;
						if (col.endsWith("_BANK") || col.endsWith("_PRODUCT") || col.endsWith("_EMP_TYPE")
								|| col.endsWith("_SR_NO") || col.endsWith("_ASES_CLASS")) continue;
						for (String d : c.getValue().toString().split(",")) {
							String x = d.trim();
							if (x.isEmpty()) continue;
							boolean isAll = "all".equalsIgnoreCase(x);
							if (x.equalsIgnoreCase(dept.trim()) || (isAll && MCSO_INCLUDE_ALL_COLUMNS)) {
								cells.add(col);
								break;
							}
						}
					}
				}
				out.put(fm, cells);
			}
			return out;
		}

		/** Data points = number of columns the department has in all the tables together. */
		private int mcsoDeptDataPoints(String dept) {
			int n = 0;
			for (Set<String> cells : mcsoDeptCells(dept).values()) {
				// a cell name is R<row>_<column>; count each column once per table, not once per row
				Set<String> columns = new LinkedHashSet<>();
				for (String c : cells) columns.add(c.replaceFirst("^R\\d+_", ""));
				n += columns.size();
			}
			return n;
		}

		/**
	 * The department's cells its checker can verify: cells without an input on the screen, formula mapped cells
	 * (verified by CRO/CCO) and label or remarks columns are left out, so the sign off does not wait for them.
	 */
	private List<String> mcsoCellsToVerify(String formMode, Set<String> deptCells) {
		Set<String> mapped = mcMappingEngineService.getActiveTargetCellsForFormMode(formMode);
		List<String> out = new ArrayList<>();
		for (String c : deptCells) {
			boolean shown = !isCellNotOnScreen(formMode, c)
					&& (!"bankinformation".equals(formMode) || c.startsWith("R22_"));
			if (shown && !mapped.contains(c) && !isIgnoredAutoSignOffCol(c)) out.add(c);
		}
		return out;
	}

	/** Verify progress of the department over every table (same rules as the old per-table check). */
		@SuppressWarnings("unchecked")
		private Map<String, Object> mcsoAllTablesProgress(String dept, String reportDateStr, String timeperiod) {
			int done = 0, total = 0;
			List<String> missing = new ArrayList<>();
			for (Map.Entry<String, Set<String>> e : mcsoDeptCells(dept).entrySet()) {
				if (e.getValue().isEmpty()) continue;
				Map<String, Object> p = mcsoCellProgress(e.getKey(), reportDateStr, timeperiod,
						mcsoCellsToVerify(e.getKey(), e.getValue()));
				total += (Integer) p.get("total");
				done += (Integer) p.get("done");
				for (String m : (List<String>) p.get("missing")) {
					if (missing.size() < 15) missing.add(e.getKey() + ":" + m);
				}
			}
			Map<String, Object> m = new LinkedHashMap<>();
			m.put("total", total);
			m.put("done", done);
			m.put("missing", missing);
			return m;
		}

		/**
		 * true = the department has already signed off and nobody has entered or changed data since, so the button stays
		 * hidden. The sign-off row keeps the time of the last data entry it covered (MAKER_DATETIME); a later entry means
		 * the data changed. Revoke / re-verify by the checker is not a data entry, so it does not bring the button back.
		 */
		private boolean mcsoAlreadySigned(String dept, String reportDateStr, String timeperiod) throws java.text.ParseException {
			Date rd = new SimpleDateFormat("dd-MM-yyyy").parse(reportDateStr);
			RT_MC_DEPARTMENT_SIGNOFF_ENTITY last = mcSignOffRepo
					.findFirstByFormModeAndReportDateAndTimeperiodAndDepartmentIgnoreCaseAndDelFlgOrderByIdDesc(
							"ALL", rd, timeperiod, dept.trim(), "N");
			if (last == null) return false;                                   // never signed off
			MC_Service_audit_entity entry = mcsoLastMakerAcrossTables(dept, reportDateStr, timeperiod);
			Date nowEntry = entry == null ? null : mcsoSec(entry.getEntry_time());
			Date signedEntry = last.getMakerDatetime();
			if (nowEntry == null) return true;                                // no data entry at all: nothing changed
			if (signedEntry == null) return false;                            // signed with no entry on record, data exists now
			return !nowEntry.after(signedEntry);
		}

		/** Newest data entry (any maker, including ADM-M) of the department over all the tables. */
		private MC_Service_audit_entity mcsoLastMakerAcrossTables(String dept, String reportDateStr, String timeperiod) {
			MC_Service_audit_entity best = null;
			for (Map.Entry<String, Set<String>> e : mcsoDeptCells(dept).entrySet()) {
				if (e.getValue().isEmpty()) continue;
				String screen = rT_MC_TABLE_Service.screenName(e.getKey());
				MC_Service_audit_entity a = mcsoLastMakerEntry(e.getKey(), reportDateStr, timeperiod, screen,
						new ArrayList<>(e.getValue()));
				if (a != null && a.getEntry_time() != null
						&& (best == null || a.getEntry_time().after(best.getEntry_time()))) {
					best = a;
				}
			}
			return best;
		}

		private volatile Object[] mcsoDeptListCache;   // { loadedAtMillis, List<String[]> }

		/** S.No of the department in the department list (list cached 60 s; MCSO_DEPARTMENTS scans every table on each walk). */
		@SuppressWarnings("unchecked")
		private int mcsoDeptSno(String dept) {
			Object[] c = mcsoDeptListCache;
			if (c == null || System.currentTimeMillis() - (Long) c[0] >= MCSO_CACHE_MS) {
				List<String[]> list = new ArrayList<>();
				for (String[] d : MCSO_DEPARTMENTS) list.add(d);
				c = new Object[] { System.currentTimeMillis(), list };
				mcsoDeptListCache = c;
			}
			int i = 0;
			for (String[] d : (List<String[]>) c[1]) {
				i++;
				if (d[0].trim().equalsIgnoreCase(dept.trim())) return i;
			}
			return 1;
		}

		// -------------------------------------------------------------- endpoints

		/** Should the Sign Off button be shown? Body: formMode, reportDate (dd-MM-yyyy), timeperiod, cells[]. */
		@SuppressWarnings("unchecked")
		@PostMapping("/mcsignoff/status")
		public ResponseEntity<Map<String, Object>> mcsoStatus(@RequestBody Map<String, Object> p, HttpServletRequest req) {
			Map<String, Object> out = new LinkedHashMap<>();
			out.put("show", false);
			try {
				String formMode = (String) p.get("formMode");
				String reportDateStr = (String) p.get("reportDate");
				String timeperiod = String.valueOf(p.get("timeperiod")).trim().toUpperCase();
				int idx = mcsoTableIndex(formMode);
				if (!mcsoIsUsrC(req) || idx < 0 || reportDateStr == null) return ResponseEntity.ok(out);

				String dept = mcsoDepartmentOf(mcsoUser(req));
				out.put("department", dept);
				if (dept == null) {
					out.put("reason", "the user's department on the user profile does not match the department list");
					return ResponseEntity.ok(out);
				}
					Map<String, Object> progress = mcsoAllTablesProgress(dept, reportDateStr, timeperiod);
				boolean allDone = mcsoAllDone(progress);
				boolean signed = allDone && mcsoAlreadySigned(dept, reportDateStr, timeperiod);
				out.put("show", allDone && !signed);
				if (signed) out.put("reason", "already signed off and the data has not changed since");
				out.putAll(progress);
			} catch (Exception e) {
				e.printStackTrace();
			}
			return ResponseEntity.ok(out);
		}
		
		@GetMapping("/mcsignoff/lock")
		public ResponseEntity<Map<String, Object>> mcsoLock(@RequestParam("reportDate") String reportDateStr,
		        @RequestParam("timeperiod") String timeperiod, HttpServletRequest req) throws java.text.ParseException {
		    Map<String, Object> out = new LinkedHashMap<>();
		    if (mcsoIsAdmin(req)) {
		        Set<String> cells = mcsoSignedOffCells(reportDateStr, timeperiod);
		        out.put("locked", !cells.isEmpty());
		        out.put("openCells", new ArrayList<String>());
		        out.put("lockedCells", new ArrayList<String>(cells));
		        return ResponseEntity.ok(out);
		    }
		    boolean locked = mcsoIsLocked(req, reportDateStr, timeperiod);
		    out.put("locked", locked);
		    out.put("openCells", locked ? new ArrayList<String>(mcsoOpenCells(req, reportDateStr, timeperiod)) : new ArrayList<String>());
		    return ResponseEntity.ok(out);
		}

		/** Data for the pop-up: one row, the logged-in checker's own department only. */
		@GetMapping("/mcsignoff/data")
		public ResponseEntity<Map<String, Object>> mcsoData(@RequestParam("formMode") String formMode,
				@RequestParam("reportDate") String reportDateStr, @RequestParam("timeperiod") String timeperiodIn,
				@RequestParam(value = "cells", required = false) String cellsCsv, HttpServletRequest req) {
			try {
				int idx = mcsoTableIndex(formMode);
				String user = mcsoUser(req);
				String dept = mcsoDepartmentOf(user);
				if (!mcsoIsUsrC(req) || idx < 0 || dept == null) {
					return ResponseEntity.status(HttpStatus.FORBIDDEN).build();
				}
				String timeperiod = timeperiodIn.trim().toUpperCase();
				Date reportDate = new SimpleDateFormat("dd-MM-yyyy").parse(reportDateStr);
					// last data entry (any maker, including ADM-M) across ALL tables in this department's columns
					String makerName = "", makerId = "", makerDateTime = "";
					MC_Service_audit_entity last = mcsoLastMakerAcrossTables(dept, reportDateStr, timeperiod);
					if (last != null) {
						makerName = mcsoNz(last.getEntry_user_name());
						makerId = mcsoNz(last.getEntry_user());
						makerDateTime = mcsoFmt(last.getEntry_time());
					}

				Date now = new Date();
				Map<String, Object> r = new LinkedHashMap<>();
				r.put("sno", 1);
				r.put("department", dept);
					r.put("dataPoints", mcsoDeptDataPoints(dept));
				r.put("makerName", makerName);
				r.put("makerId", makerId);
				r.put("makerDateTime", makerDateTime);
				r.put("checkerName", mcsoNz(mcSignOffRepo.findUserNameByUserId(user)));
				r.put("checkerId", user);
				r.put("checkerDateTime", mcsoFmt(now));

				List<Map<String, Object>> rows = new ArrayList<>();
				rows.add(r);

				Map<String, Object> out = new LinkedHashMap<>();
					out.put("department", dept);
				out.put("periodLabel", mcsoPeriodLabel(reportDate, timeperiod));
				out.put("now", mcsoFmt(now));
				out.put("rows", rows);
				return ResponseEntity.ok(out);
			} catch (Exception e) {
				e.printStackTrace();
				return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).build();
			}
		}

		/**
		 * Save the checker's sign-off for the checker's own department and return the PDF.
		 * Body: formMode, reportDate, timeperiod, cells[], isDeptHead (true = the checker is also the department head),
		 * evidence ("Y" / "N", chosen by the checker).
		 */
		@SuppressWarnings("unchecked")
		@Transactional
		@PostMapping("/mcsignoff/submit")
		public ResponseEntity<byte[]> mcsoSubmit(@RequestBody Map<String, Object> p, HttpServletRequest req) {
			try {
				String user = mcsoUser(req);
				String formMode = (String) p.get("formMode");
				String reportDateStr = (String) p.get("reportDate");
				String timeperiod = String.valueOf(p.get("timeperiod")).trim().toUpperCase();
				boolean isDeptHead = Boolean.TRUE.equals(p.get("isDeptHead"));
				int idx = mcsoTableIndex(formMode);
				String dept = mcsoDepartmentOf(user);
				if (!mcsoIsUsrC(req) || user == null || idx < 0 || reportDateStr == null || dept == null) {
					return ResponseEntity.status(HttpStatus.FORBIDDEN).build();
				}
				formMode = formMode.trim().toLowerCase();
				Date reportDate = new SimpleDateFormat("dd-MM-yyyy").parse(reportDateStr);
				List<String> cells = (List<String>) p.get("cells");

				// re-check on the server: the button state in the browser is not trusted
					if (!mcsoAllDone(mcsoAllTablesProgress(dept, reportDateStr, timeperiod))
						|| mcsoAlreadySigned(dept, reportDateStr, timeperiod)) {
					return ResponseEntity.status(HttpStatus.CONFLICT).build();
				}

				// Evidence Uploaded is chosen by the checker (Yes / No)
				String evRaw = String.valueOf(p.get("evidence"));
				if (!"Y".equalsIgnoreCase(evRaw) && !"N".equalsIgnoreCase(evRaw)) {
					return ResponseEntity.status(HttpStatus.BAD_REQUEST).build();
				}
				String evidence = evRaw.toUpperCase();

				Date now = mcsoSec(new Date());                            // time only up to the second (no .326000000)
				String checkerName = mcSignOffRepo.findUserNameByUserId(user);

					// last data entry (any maker, including ADM-M) across ALL tables in this department's columns
					String makerName = null, makerId = null;
					Date makerTime = null;
					MC_Service_audit_entity last = mcsoLastMakerAcrossTables(dept, reportDateStr, timeperiod);
					if (last != null) {
						makerName = last.getEntry_user_name();
						makerId = last.getEntry_user();
						makerTime = mcsoSec(last.getEntry_time());
					}
					int dataPoints = mcsoDeptDataPoints(dept);

				// one row per department, report date and period: a new sign off replaces the earlier values of that row
				RT_MC_DEPARTMENT_SIGNOFF_ENTITY e = mcSignOffRepo
						.findFirstByFormModeAndReportDateAndTimeperiodAndDepartmentIgnoreCaseAndDelFlgOrderByIdDesc(
									"ALL", reportDate, timeperiod, dept.trim(), "N");
				if (e == null) {
					e = new RT_MC_DEPARTMENT_SIGNOFF_ENTITY();
					e.setId(mcSignOffRepo.nextId());
				}
				e.setFormMode("ALL");                                          // single sign-off for all the tables
				e.setReportDate(reportDate);
				e.setTimeperiod(timeperiod);
				e.setDelFlg("N");
					e.setSno(mcsoDeptSno(dept));
				e.setDepartment(dept);
					e.setTablesName("ALL TABLES");                                   // one sign-off for all the tables
					e.setDataPoints(dataPoints);
				e.setMakerName(makerName);
				e.setMakerDatetime(makerTime);
				e.setEntryUser(makerId != null ? makerId : "-");                    // data-entry maker id
				e.setEntryTime(makerTime != null ? makerTime : now);                // data-entry time
				e.setCheckerName(mcsoNameAndId(checkerName, user));
				e.setCheckerDatetime(now);
				e.setDeptHeadName(isDeptHead ? mcsoNameAndId(checkerName, user) : null);
				e.setDeptHeadDatetime(isDeptHead ? now : null);
				e.setEvidenceUploaded(evidence);
				e.setAction("VERIFY");
				e.setEntityFlg("Y");                                       // verified
				mcSignOffRepo.save(e);
				
				for (RT_MC_DEPARTMENT_SIGNOFF_ENTITY other : mcSignOffRepo
						.findByFormModeAndReportDateAndTimeperiodAndDelFlgOrderByDepartmentAscCheckerDatetimeDescIdDesc("ALL", reportDate, timeperiod, "N")) {
					if (other.getDepartment() != null && other.getDepartment().trim().equalsIgnoreCase(dept.trim())
							&& other.getId() != null && !other.getId().equals(e.getId())) {
						other.setDelFlg("Y");
						mcSignOffRepo.save(other);
					}
				}

				return ResponseEntity.ok().build();
			} catch (Exception ex) {
				ex.printStackTrace();
				return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).build();
			}
		}

		/** One department row (all values already formatted as text). */
		public static class McSoPdfRow {
			public String department = "";
			public String dataPoints = "";
			public String maker = "";
			public String makerDateTime = "";
			public String checker = "";
			public String checkerDateTime = "";
			public String deptHead = "";
			public String deptHeadDateTime = "";
			public String evidence = "";
		}

		private static final java.awt.Color MCSO_HEADER_GREY = new java.awt.Color(242, 242, 242);

		private static com.lowagie.text.Font mcsoPdfFont(float size, int style) {
			return com.lowagie.text.FontFactory.getFont(com.lowagie.text.FontFactory.HELVETICA, size, style);
		}
		
		private boolean dsoHasAccess(HttpServletRequest req) {
			if (req == null || req.getSession(false) == null) {
				return false;
			}
			Object domainObj = req.getSession(false).getAttribute("DOMAINID");
			return domainObj != null && String.valueOf(domainObj).contains("MC-MC_DeptSignOff");
		}

		// Builds department -> table numbers map (e.g. "RETAIL/SME" -> "2, 4, 7") using the 60s cache.
		@SuppressWarnings("unchecked")
		private Map<String, String> dsoGetDeptTableMap() {
			Object[] c = mcsoDeptListCache;
			if (c == null || System.currentTimeMillis() - (Long) c[0] >= MCSO_CACHE_MS) {
				List<String[]> list = new ArrayList<String[]>();
				for (String[] d : MCSO_DEPARTMENTS) {
					list.add(d);
				}
				c = new Object[] { System.currentTimeMillis(), list };
				mcsoDeptListCache = c;
			}
			Map<String, String> map = new LinkedHashMap<String, String>();
			List<String[]> entries = (List<String[]>) c[1];
			for (int i = 0; i < entries.size(); i++) {
				String[] item = entries.get(i);
				if (item != null && item.length >= 2 && item[0] != null) {
					map.put(item[0].trim().toUpperCase(), item[1] == null ? "" : item[1].trim());
				}
			}
			return map;
		}

		private ResponseEntity<Map<String, Object>> dsoErrorJson(HttpStatus status, String message) {
			Map<String, Object> err = new LinkedHashMap<String, Object>();
			err.put("success", false);
			err.put("error", message);
			err.put("rows", Collections.emptyList());
			err.put("totalRecords", 0);
			err.put("filteredRecords", 0);
			err.put("page", 1);
			err.put("size", 10);
			err.put("totalPages", 1);
			err.put("startRecord", 0);
			err.put("endRecord", 0);
			return ResponseEntity.status(status).body(err);
		}

		private ResponseEntity<byte[]> dsoDownloadError(HttpStatus status, String message) {
			Map<String, Object> err = new LinkedHashMap<String, Object>();
			err.put("success", false);
			err.put("error", message);
			byte[] body;
			try {
				body = new ObjectMapper().writeValueAsBytes(err);
			} catch (Exception ex) {
				body = ("{\"success\":false,\"error\":\"" + message.replace("\"", "'") + "\"}")
						.getBytes(StandardCharsets.UTF_8);
			}
			HttpHeaders headers = new HttpHeaders();
			headers.setContentType(MediaType.APPLICATION_JSON);
			return new ResponseEntity<byte[]>(body, headers, status);
		}

		private List<Map<String, Object>> dsoLoadPeriodRows(Date reportDate, String timeperiod) {
			String tp = (timeperiod == null || timeperiod.trim().isEmpty())
					? "QUARTERLY"
					: timeperiod.trim().toUpperCase();
			if (!"QUARTERLY".equals(tp) && !"YEARLY".equals(tp) && !"ALL".equals(tp)) {
				throw new IllegalArgumentException("Invalid time period. Expected QUARTERLY, YEARLY, or ALL.");
			}

			List<RT_MC_DEPARTMENT_SIGNOFF_ENTITY> found = new ArrayList<RT_MC_DEPARTMENT_SIGNOFF_ENTITY>();
			if ("ALL".equals(tp)) {
				found.addAll(mcSignOffRepo
						.findByFormModeAndReportDateAndTimeperiodAndDelFlgOrderByDepartmentAscCheckerDatetimeDescIdDesc(
								"ALL", reportDate, "QUARTERLY", "N"));
				found.addAll(mcSignOffRepo
						.findByFormModeAndReportDateAndTimeperiodAndDelFlgOrderByDepartmentAscCheckerDatetimeDescIdDesc(
								"ALL", reportDate, "YEARLY", "N"));
			} else {
				found.addAll(mcSignOffRepo
						.findByFormModeAndReportDateAndTimeperiodAndDelFlgOrderByDepartmentAscCheckerDatetimeDescIdDesc(
								"ALL", reportDate, tp, "N"));
			}

			return DeptSignOffHelper.prepareDepartmentRows(found, dsoGetDeptTableMap());
		}

		@GetMapping("/DeptSignOffStatus")
		public String deptSignOffStatusPage(Model md,
		        @org.springframework.web.bind.annotation.SessionAttribute(name = "DOMAINID", required = false) String domainId) {
		    if (domainId == null || !domainId.contains("MC-MC_DeptSignOff")) {
		        throw new org.springframework.web.server.ResponseStatusException(
		                org.springframework.http.HttpStatus.FORBIDDEN);
		    }
		    String reportDate = null, timeperiod = null;
		    try {
		        Map<String, Object> latest = RT_MC_TABLE1_REPO.findLatestReportDateAndTimeperiod();
		        if (latest != null && !latest.isEmpty()) {
		            reportDate = (String) latest.get("REPORT_DATE_STRING");
		            timeperiod = (String) latest.get("BRANCH_CODE");
		        }
		    } catch (Exception ex) {
		        logger.warn("Unable to read latest report date for DeptSignOffStatus, using fallback", ex);
		    }
		    if (reportDate == null || reportDate.isEmpty()) reportDate = "31-03-2026";   // same fallback as RT_MC_Reports
		    if (timeperiod == null || timeperiod.trim().isEmpty()) timeperiod = "QUARTERLY";
		    md.addAttribute("REPORT_DATE", reportDate);
		    md.addAttribute("timeperiod", timeperiod);
		    return "DeptSignOffStatus";
		}

		@GetMapping("/deptsignoff/list")
		@org.springframework.web.bind.annotation.ResponseBody
		public ResponseEntity<Map<String, Object>> dsoList(
				@RequestParam(value = "reportDate", required = false) String reportDate,
				@RequestParam(value = "timeperiod", required = false, defaultValue = "QUARTERLY") String timeperiod,
				@RequestParam(value = "page", required = false, defaultValue = "1") int page,
				@RequestParam(value = "size", required = false, defaultValue = "10") int size,
				@RequestParam(value = "search", required = false) String search,
				@RequestParam(value = "department", required = false) String department,
				@RequestParam(value = "tables", required = false) String tables,
				@RequestParam(value = "dataPoints", required = false) String dataPoints,
				@RequestParam(value = "makerDisplay", required = false) String makerDisplay,
				@RequestParam(value = "checkerDisplay", required = false) String checkerDisplay,
				@RequestParam(value = "deptHeadDisplay", required = false) String deptHeadDisplay,
				@RequestParam(value = "evidence", required = false) String evidence,
				@RequestParam(value = "sortCol", required = false) String sortCol,
				@RequestParam(value = "sortDir", required = false) String sortDir,
				HttpServletRequest req) {

			if (!dsoHasAccess(req)) {
				return dsoErrorJson(HttpStatus.FORBIDDEN, "Access denied or session expired. Please login again.");
			}

			try {
				Date rd = DeptSignOffHelper.parseStrictDate(reportDate, "dd-MM-yyyy", "Report Date");
				List<Map<String, Object>> allRows = dsoLoadPeriodRows(rd, timeperiod);
				List<Map<String, Object>> filteredRows = DeptSignOffHelper.filterRows(
						allRows, search, department, tables, dataPoints, makerDisplay,
						checkerDisplay, deptHeadDisplay, evidence);
				DeptSignOffHelper.sortRows(filteredRows, sortCol, sortDir);

				Map<String, Object> paged = DeptSignOffHelper.paginateRows(filteredRows, page, size);

				Map<String, Object> out = new LinkedHashMap<String, Object>();
				out.put("success", true);
				out.put("rows", paged.get("rows"));
				out.put("totalRecords", allRows.size());
				out.put("filteredRecords", paged.get("filteredRecords"));
				out.put("page", paged.get("page"));
				out.put("size", paged.get("size"));
				out.put("totalPages", paged.get("totalPages"));
				out.put("startRecord", paged.get("startRecord"));
				out.put("endRecord", paged.get("endRecord"));
				out.put("periodLabel", DeptSignOffHelper.buildQuarterLabel(rd, timeperiod));
				return ResponseEntity.ok(out);
			} catch (ParseException e) {
				return dsoErrorJson(HttpStatus.BAD_REQUEST,
						"Invalid report date. Please select a valid quarter-end date (dd-MM-yyyy).");
			} catch (IllegalArgumentException e) {
				return dsoErrorJson(HttpStatus.BAD_REQUEST, e.getMessage());
			} catch (Exception e) {
				logger.error("Failed to fetch Department Sign Off list for reportDate={} timeperiod={}",
						reportDate, timeperiod, e);
				return dsoErrorJson(HttpStatus.INTERNAL_SERVER_ERROR,
						"Unable to load Department Sign Off records right now. Please try again.");
			}
		}

		// Returns distinct values for a column filter dropdown, respecting all other active filters.
		@GetMapping("/deptsignoff/distinct")
		@org.springframework.web.bind.annotation.ResponseBody
		public ResponseEntity<?> dsoDistinct(
				@RequestParam(value = "targetColumn") String targetColumn,
				@RequestParam(value = "reportDate", required = false) String reportDate,
				@RequestParam(value = "timeperiod", required = false, defaultValue = "QUARTERLY") String timeperiod,
				@RequestParam(value = "search", required = false) String search,
				@RequestParam(value = "department", required = false) String department,
				@RequestParam(value = "tables", required = false) String tables,
				@RequestParam(value = "dataPoints", required = false) String dataPoints,
				@RequestParam(value = "makerDisplay", required = false) String makerDisplay,
				@RequestParam(value = "checkerDisplay", required = false) String checkerDisplay,
				@RequestParam(value = "deptHeadDisplay", required = false) String deptHeadDisplay,
				@RequestParam(value = "evidence", required = false) String evidence,
				HttpServletRequest req) {

			if (!dsoHasAccess(req)) {
				return dsoErrorJson(HttpStatus.FORBIDDEN, "Access denied or session expired.");
			}

			try {
				Date rd = DeptSignOffHelper.parseStrictDate(reportDate, "dd-MM-yyyy", "Report Date");
				List<Map<String, Object>> allRows = dsoLoadPeriodRows(rd, timeperiod);

				// Clear the target column's own filter so the user still sees all choices for that column.
				String fDept = "department".equals(targetColumn) ? null : department;
				String fTables = "tables".equals(targetColumn) ? null : tables;
				String fDp = "dataPoints".equals(targetColumn) ? null : dataPoints;
				String fMaker = "makerDisplay".equals(targetColumn) ? null : makerDisplay;
				String fChecker = "checkerDisplay".equals(targetColumn) ? null : checkerDisplay;
				String fHead = "deptHeadDisplay".equals(targetColumn) ? null : deptHeadDisplay;
				String fEv = "evidence".equals(targetColumn) ? null : evidence;

				List<Map<String, Object>> filtered = DeptSignOffHelper.filterRows(
						allRows, search, fDept, fTables, fDp, fMaker, fChecker, fHead, fEv);
				return ResponseEntity.ok(DeptSignOffHelper.getDistinctColumnValues(filtered, targetColumn));
			} catch (ParseException e) {
				return dsoErrorJson(HttpStatus.BAD_REQUEST, "Invalid report date.");
			} catch (IllegalArgumentException e) {
				return dsoErrorJson(HttpStatus.BAD_REQUEST, e.getMessage());
			} catch (Exception e) {
				logger.error("Failed to fetch distinct values for column {}", targetColumn, e);
				return dsoErrorJson(HttpStatus.INTERNAL_SERVER_ERROR, "Unable to load filter values.");
			}
		}

		@org.springframework.beans.factory.annotation.Value("${output.exportpathtemp}")
		private String dsoTemplateDir;

		/** Every department as {name, table numbers, data points}, reading each table only once. */
		private List<String[]> dsoDepartmentsForExcel() {
			Map<String, String> names = new LinkedHashMap<String, String>();
			Map<String, Set<Integer>> tableNos = new LinkedHashMap<String, Set<Integer>>();
			Map<String, Set<String>> points = new LinkedHashMap<String, Set<String>>(); // "tableNo:column"
			Set<String> allPoints = new LinkedHashSet<String>(); // columns assigned to "all"

			for (int i = 0; i < MCSO_FORM_MODES.length; i++) {
				Set<String> dbTables = new LinkedHashSet<String>();
				dbTables.add(rT_MC_TABLE_Service.getMainTableName(MCSO_FORM_MODES[i], "R7_X"));
				dbTables.add(rT_MC_TABLE_Service.getMainTableName(MCSO_FORM_MODES[i], "R99_X"));

				for (String t : dbTables) {
					if (t == null || t.trim().isEmpty()) continue;
					List<Map<String, Object>> rows;
					try {
						rows = jdbcTemplate.queryForList("SELECT * FROM " + t + " WHERE BRANCH_CODE = 'DEPT'");
					} catch (Exception ex) {
						logger.warn("Unable to read department columns from {}", t, ex);
						continue;
					}
					if (rows.isEmpty()) continue;

					for (Map.Entry<String, Object> c : rows.get(0).entrySet()) {
						String col = c.getKey().toUpperCase();
						if (!col.matches("R\\d+_.*") || c.getValue() == null) continue;
						if (col.endsWith("_BANK") || col.endsWith("_PRODUCT") || col.endsWith("_EMP_TYPE")
								|| col.endsWith("_SR_NO") || col.endsWith("_ASES_CLASS")) continue;

						String point = i + ":" + col.replaceFirst("^R\\d+_", "");
						for (String d : c.getValue().toString().split(",")) {
							String dept = d.trim();
							if (dept.isEmpty()) continue;
							if ("all".equalsIgnoreCase(dept)) {
								if (MCSO_INCLUDE_ALL_COLUMNS) allPoints.add(point);
								continue;
							}
							String key = dept.toUpperCase();
							if (!names.containsKey(key)) {
								names.put(key, dept);
								tableNos.put(key, new java.util.TreeSet<Integer>());
								points.put(key, new LinkedHashSet<String>());
							}
							tableNos.get(key).add(i + 1);
							points.get(key).add(point);
						}
					}
				}
			}

			List<String[]> out = new ArrayList<String[]>();
			for (String key : names.keySet()) {
				java.util.StringJoiner nos = new java.util.StringJoiner(", ");
				for (Integer n : tableNos.get(key)) nos.add(String.valueOf(n));
				Set<String> all = new LinkedHashSet<String>(points.get(key));
				all.addAll(allPoints);
				out.add(new String[] { names.get(key), nos.toString(), String.valueOf(all.size()) });
			}
			return out;
		}

		/**
		 * "Name (ID) dd.MM.yyyy HH:mm" of the last cell verified by the CCO or CRO in the period, or "" when no cell is
		 * verified. Written like the department sign off: name from the user profile, date and time from the audit entry.
		 * An entry counts only while a cell of its table and column is still verified, so a revoked or reverted
		 * verification is not shown.
		 */
		private String dsoLastExecVerification(String role, Date reportDate, String timeperiod) {
			String tp = timeperiod == null || timeperiod.trim().isEmpty() ? "QUARTERLY" : timeperiod.trim().toUpperCase();
			List<String> periods = "ALL".equals(tp) ? Arrays.asList("QUARTERLY", "YEARLY") : Arrays.asList(tp);

			Map<String, Set<String>> verified = new HashMap<String, Set<String>>(); // screen name -> column headers
			for (Object[] cell : "CCO".equals(role) ? mcSignOffRepo.findCcoVerifiedCells(reportDate, periods)
					: mcSignOffRepo.findCroVerifiedCells(reportDate, periods)) {
				if (cell[0] == null || cell[1] == null || mcsoNorm(cell[1].toString()).isEmpty()) continue;
				verified.computeIfAbsent(rT_MC_TABLE_Service.screenName(cell[0].toString()), k -> new HashSet<String>())
						.add(mcsoNorm(cell[1].toString()));
			}
			if (verified.isEmpty()) return "";

			for (MC_Service_audit_entity a : mcSignOffRepo.findExecVerifyEntries(
					new SimpleDateFormat("dd-MM-yyyy").format(reportDate), role, role + " Y")) {
				Set<String> headers = verified.get(a.getAudit_screen());
				if (headers == null || a.getFIELD_HEADER() == null) continue;
				String field = mcsoNorm(a.getFIELD_HEADER()); // "<row> - <column header>"
				for (String header : headers) {
					if (field.endsWith("- " + header)) {
						String id = a.getEntry_user();
						String name = mcSignOffRepo.findUserNameByUserId(id);
						if (name == null || name.trim().isEmpty()) name = a.getEntry_user_name(); // user no longer exists
						return DeptSignOffHelper.joinNameAndDateTime(mcsoNameAndId(name, id), a.getEntry_time());
					}
				}
			}
			return "";
		}

		@GetMapping("/deptsignoff/download")
		public ResponseEntity<byte[]> dsoDownload(
				@RequestParam(value = "reportDate", required = false) String reportDate,
				@RequestParam(value = "timeperiod", required = false, defaultValue = "QUARTERLY") String timeperiod,
				HttpServletRequest req) {

			if (!dsoHasAccess(req)) {
				return dsoDownloadError(HttpStatus.FORBIDDEN,
						"Access denied or session expired. Please login again.");
			}

			try {
				Date rd = DeptSignOffHelper.parseStrictDate(reportDate, "dd-MM-yyyy", "Report Date");

				// read the department tables once, and cache the list so the rows below do not read them again
				List<String[]> departments = dsoDepartmentsForExcel();
				mcsoDeptListCache = new Object[] { System.currentTimeMillis(), departments };

				// only the selected quarter or year: screen search, column filters and sort are not used
				List<Map<String, Object>> signed = dsoLoadPeriodRows(rd, timeperiod);
				if (signed.isEmpty()) {
					return dsoDownloadError(HttpStatus.NOT_FOUND,
							"No Department Sign Off records found for this period.");
				}

				Object userName = req.getSession().getAttribute("USERNAME");
				Object userId = req.getSession().getAttribute("USERID");
				String generatedBy = (userName == null ? "" : userName + ", ") + userId;

				java.nio.file.Path template = java.nio.file.Paths.get(dsoTemplateDir, "Sign Off v1.xlsx");
				byte[] excelBytes = com.bornfire.xbrl.services.DeptSignOffExcel.build(
						template, rd, timeperiod, generatedBy, departments, signed,
						dsoLastExecVerification("CCO", rd, timeperiod), dsoLastExecVerification("CRO", rd, timeperiod));

				HttpHeaders headers = new HttpHeaders();
				headers.add("Content-Type",
						"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
				headers.add("Content-Disposition", "attachment; filename=\"DeptSignOff_"
						+ DeptSignOffHelper.buildQuarterFileTag(rd, timeperiod) + ".xlsx\"");
				return new ResponseEntity<byte[]>(excelBytes, headers, HttpStatus.OK);
			} catch (ParseException e) {
				return dsoDownloadError(HttpStatus.BAD_REQUEST,
						"Invalid report date. Please select a valid quarter-end date (dd-MM-yyyy).");
			} catch (IllegalArgumentException e) {
				return dsoDownloadError(HttpStatus.BAD_REQUEST, e.getMessage());
			} catch (Exception e) {
				logger.error("Failed to download Department Sign Off Excel for reportDate={} timeperiod={}",
						reportDate, timeperiod, e);
				return dsoDownloadError(HttpStatus.INTERNAL_SERVER_ERROR,
						"Unable to generate the Excel download right now.");
			}
		}


		private static byte[] mcsoBuildPdf(String tableName, String periodLabel, boolean withChecker, List<McSoPdfRow> rows)
				throws Exception {

			java.io.ByteArrayOutputStream out = new java.io.ByteArrayOutputStream();
			com.lowagie.text.Document doc = new com.lowagie.text.Document(com.lowagie.text.PageSize.A4.rotate(), 30, 30, 36, 36);
			com.lowagie.text.pdf.PdfWriter.getInstance(doc, out);
			doc.open();

			com.lowagie.text.Paragraph title = new com.lowagie.text.Paragraph("Department: " + mcsoNz(tableName), mcsoPdfFont(12, com.lowagie.text.Font.BOLD));
			title.setSpacingAfter(2);
			doc.add(title);
			com.lowagie.text.Paragraph period = new com.lowagie.text.Paragraph(mcsoNz(periodLabel), mcsoPdfFont(10, com.lowagie.text.Font.NORMAL));
			period.setSpacingAfter(10);
			doc.add(period);

			String[] headings;
			float[] widths;
			if (withChecker) {
				headings = new String[] { "S.No.", "Department", "Data points", "Maker", "Maker date and time", "Checker",
						"Checker date and time", "Department Head Name / Date & Time", "Evidence uploaded" };
				widths = new float[] { 5, 12, 8, 12, 12, 12, 12, 16, 11 };
			} else {
				headings = new String[] { "S.No.", "Department", "Data points", "Maker", "Maker date and time",
						"Department Head", "Department Head date and time", "Evidence uploaded" };
				widths = new float[] { 6, 15, 10, 14, 15, 14, 15, 11 };
			}

			com.lowagie.text.pdf.PdfPTable table = new com.lowagie.text.pdf.PdfPTable(widths);
			table.setWidthPercentage(100);
			table.setHeaderRows(1);

			for (String h : headings) {
				com.lowagie.text.pdf.PdfPCell c = new com.lowagie.text.pdf.PdfPCell(new com.lowagie.text.Phrase(h, mcsoPdfFont(9, com.lowagie.text.Font.BOLD)));
				c.setBackgroundColor(MCSO_HEADER_GREY);
				c.setPadding(5);
				c.setVerticalAlignment(com.lowagie.text.Element.ALIGN_TOP);
				table.addCell(c);
			}

			for (int i = 0; rows != null && i < rows.size(); i++) {
				McSoPdfRow r = rows.get(i);
				table.addCell(mcsoPdfCell(String.valueOf(i + 1)));
				table.addCell(mcsoPdfCell(r.department));
				table.addCell(mcsoPdfCell(r.dataPoints));
				table.addCell(mcsoPdfCell(r.maker));
				table.addCell(mcsoPdfCell(r.makerDateTime));
				if (withChecker) {
					table.addCell(mcsoPdfCell(r.checker));
					table.addCell(mcsoPdfCell(r.checkerDateTime));
				}
				if (withChecker) {
					// one combined cell: Department Head name (id) and its date and time; blank when the checker is not the head
					table.addCell(mcsoPdfCell(mcsoNz(r.deptHead).isEmpty() ? "" : r.deptHead + "\n" + mcsoNz(r.deptHeadDateTime)));
				} else {
					table.addCell(mcsoPdfCell(r.deptHead));
					table.addCell(mcsoPdfCell(r.deptHeadDateTime));
				}
				table.addCell(mcsoPdfCell(r.evidence));
			}

			doc.add(table);
			doc.close();
			return out.toByteArray();
		}

		private static com.lowagie.text.pdf.PdfPCell mcsoPdfCell(String text) {
			com.lowagie.text.pdf.PdfPCell c = new com.lowagie.text.pdf.PdfPCell(new com.lowagie.text.Phrase(mcsoNz(text), mcsoPdfFont(9, com.lowagie.text.Font.NORMAL)));
			c.setPadding(5);
			c.setMinimumHeight(26);
			c.setVerticalAlignment(com.lowagie.text.Element.ALIGN_TOP);
			return c;
		}

		private static String mcsoNz(String s) {
			return s == null ? "" : s;
		}

		@GetMapping("/getSpecialAllocations")
		@ResponseBody
		public ResponseEntity<List<RT_MC_SPECIAL_ALLOCATIONS_ENTITY>> getSpecialAllocations(
				@RequestParam("formMode") String formMode) {
			try {
				if (formMode == null || formMode.trim().isEmpty()) {
					return ResponseEntity.ok(Collections.emptyList());
				}
				return ResponseEntity.ok(rtMcSpecialAllocationsRepo.findByFormMode(formMode.trim()));
			} catch (Exception e) {
				logger.warn("Error fetching special allocations for {}: {}", formMode, e.getMessage());
				return ResponseEntity.ok(Collections.emptyList());
			}
		}

		@PostMapping("/saveSpecialAllocations")
		@ResponseBody
		public ResponseEntity<String> saveSpecialAllocations(
				@RequestBody List<Map<String, String>> rules,
				HttpServletRequest req) {
			try {
				if (rules == null || rules.isEmpty()) {
					return ResponseEntity.ok("No rules to save");
				}
				String userId = (String) req.getSession().getAttribute("USERID");
				if (userId == null) {
					userId = "SYSTEM";
				}
				Date now = new Date();
				List<RT_MC_SPECIAL_ALLOCATIONS_ENTITY> toSave = new ArrayList<>();

				for (Map<String, String> item : rules) {
					String formMode = item.get("formMode");
					String targetType = item.get("targetType");
					String targetKey = item.get("targetKey");
					if (formMode == null || targetType == null || targetKey == null
							|| formMode.trim().isEmpty() || targetType.trim().isEmpty() || targetKey.trim().isEmpty()) {
						continue;
					}
					formMode = formMode.trim();
					targetType = targetType.trim().toUpperCase();
					targetKey = targetKey.trim().toUpperCase();

					String ruleId = formMode + "_" + targetType + "_" + targetKey;
					RT_MC_SPECIAL_ALLOCATIONS_ENTITY entity = rtMcSpecialAllocationsRepo
							.findByFormModeAndTargetTypeAndTargetKey(formMode, targetType, targetKey);
					if (entity == null) {
						entity = new RT_MC_SPECIAL_ALLOCATIONS_ENTITY();
						entity.setRuleId(ruleId);
						entity.setFormMode(formMode);
						entity.setTargetType(targetType);
						entity.setTargetKey(targetKey);
						entity.setEntryUser(userId);
						entity.setEntryTime(now);
					} else {
						entity.setModifyUser(userId);
						entity.setModifyTime(now);
					}

					String allocMode = item.get("allocMode");
					entity.setAllocMode((allocMode != null && !allocMode.trim().isEmpty()) ? allocMode.trim().toUpperCase() : "BOTH");

					String popupEnabled = item.get("popupEnabled");
					entity.setPopupEnabled("Y".equalsIgnoreCase(popupEnabled) ? "Y" : "N");

					String popupType = item.get("popupType");
					entity.setPopupType((popupType != null && !popupType.trim().isEmpty()) ? popupType.trim().toUpperCase() : "CUSTOM");

					String popupTitle = item.get("popupTitle");
					entity.setPopupTitle((popupTitle != null && !popupTitle.trim().isEmpty()) ? popupTitle.trim() : "Field Instruction");

					String popupMessage = item.get("popupMessage");
					entity.setPopupMessage(popupMessage != null ? popupMessage.trim() : "");

					toSave.add(entity);
				}

				if (!toSave.isEmpty()) {
					rtMcSpecialAllocationsRepo.saveAll(toSave);
				}
				return ResponseEntity.ok("Special allocations saved successfully");
			} catch (Exception e) {
				logger.error("Error saving special allocations", e);
				return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
						.body("Error saving special allocations: " + e.getMessage());
			}
		}

		@GetMapping("/fetchMappedValues")
		@ResponseBody
		public ResponseEntity<Map<String, String>> fetchMappedValues(
				@RequestParam("formMode") String formMode,
				@RequestParam("reportDate") String reportDateStr,
				@RequestParam("timeperiod") String timeperiod, HttpServletRequest req) {
			try {
				if (reportDateStr == null || reportDateStr.trim().isEmpty()) {
					return ResponseEntity.ok(Collections.emptyMap());
				}
				Date reportDate = new SimpleDateFormat("dd-MM-yyyy").parse(reportDateStr.trim());
				McCellAccess access = mcCellAccessService.forSession(req.getSession(), formMode);
				Map<String, String> values = new HashMap<>(
						mcMappingEngineService.getTargetCellValuesForFormMode(formMode, reportDate, timeperiod));
				values.keySet().removeIf(cell -> !access.canView(cell));
				return ResponseEntity.ok(values);
			} catch (Exception e) {
				logger.warn("Error fetching mapped values for {}: {}", formMode, e.getMessage());
				return ResponseEntity.ok(Collections.emptyMap());
			}
		}

		private boolean hasMappingAdminAccess(HttpServletRequest req) {
			if (req == null || req.getSession(false) == null) {
				return false;
			}
			Object roleObj = req.getSession(false).getAttribute("ROLEID");
			if (roleObj == null) {
				return false;
			}
			String role = roleObj.toString().trim().toUpperCase();
			return "ADM-M".equals(role) || "ADM-C".equals(role) || "MGR".equals(role) || "SUP-ADM".equals(role);
		}

		private String getSessionUserId(HttpServletRequest req) {
			if (req == null || req.getSession(false) == null) {
				return "SYSTEM";
			}
			Object u = req.getSession(false).getAttribute("USERID");
			return (u != null && !u.toString().trim().isEmpty()) ? u.toString().trim() : "SYSTEM";
		}

		@GetMapping("/McMappingStudio")
		public String mcMappingStudioPage(
				@RequestParam(value = "returnFormMode", required = false) String returnFormMode,
				@RequestParam(value = "targetFormMode", required = false) String targetFormMode,
				@RequestParam(value = "targetCell", required = false) String targetCell,
				@RequestParam(value = "reportDate", required = false) String reportDate,
				@RequestParam(value = "timeperiod", required = false) String timeperiod,
				Model md, HttpServletRequest req) {

			if (!hasMappingAdminAccess(req)) {
				return "redirect:/MenuLanding";
			}

			if (reportDate == null || reportDate.trim().isEmpty()) {
				Map<String, Object> latest = RT_MC_TABLE1_REPO.findLatestReportDateAndTimeperiod();
				if (latest != null && !latest.isEmpty()) {
					reportDate = (String) latest.get("REPORT_DATE_STRING");
					if (timeperiod == null || timeperiod.trim().isEmpty()) {
						timeperiod = (String) latest.get("BRANCH_CODE");
					}
				}
			}
			if (reportDate == null || reportDate.trim().isEmpty()) {
				reportDate = "31-03-2026";
			}
			if (timeperiod == null || timeperiod.trim().isEmpty()) {
				timeperiod = "QUARTERLY";
			}

			String cleanReturnMode = (returnFormMode != null && !returnFormMode.trim().isEmpty())
					? returnFormMode.trim().toLowerCase()
					: "bankinformation";
			String cleanTargetMode = (targetFormMode != null && !targetFormMode.trim().isEmpty())
					? targetFormMode.trim().toLowerCase()
					: cleanReturnMode;

			md.addAttribute("formModes", mcMappingEngineService.getFormModeLabels());
			md.addAttribute("returnFormMode", cleanReturnMode);
			md.addAttribute("targetFormMode", cleanTargetMode);
			md.addAttribute("targetCell", targetCell != null ? targetCell.trim().toUpperCase() : "");
			md.addAttribute("REPORT_DATE", reportDate.trim());
			md.addAttribute("timeperiod", timeperiod.trim().toUpperCase());
			md.addAttribute("ROLEID", req.getSession().getAttribute("ROLEID"));
			md.addAttribute("DEPARTMENT", req.getSession().getAttribute("DEPARTMENT"));
			return "McMappingStudio";
		}

		@GetMapping("/api/mc-mappings/rules")
		@ResponseBody
		public ResponseEntity<?> listMappingRules(HttpServletRequest req) {
			if (!hasMappingAdminAccess(req)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).body(Collections.singletonMap("error", "Access denied"));
			}
			return ResponseEntity.ok(mcMappingEngineService.listAllRulesEnriched());
		}

		@GetMapping("/api/mc-mappings/catalog")
		@ResponseBody
		public ResponseEntity<?> getMappingFieldCatalog(
				@RequestParam("formMode") String formMode,
				HttpServletRequest req) {
			if (!hasMappingAdminAccess(req)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).body(Collections.singletonMap("error", "Access denied"));
			}
			return ResponseEntity.ok(mcMappingEngineService.getFieldCatalog(formMode));
		}

		@GetMapping("/api/mc-mappings/target-info")
		@ResponseBody
		public ResponseEntity<?> getMappingTargetInfo(
				@RequestParam("formMode") String formMode,
				@RequestParam("cellName") String cellName,
				@RequestParam(value = "excludeRuleId", required = false) String excludeRuleId,
				HttpServletRequest req) {
			if (!hasMappingAdminAccess(req)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).body(Collections.singletonMap("error", "Access denied"));
			}
			return ResponseEntity.ok(mcMappingEngineService.getTargetCellInfo(formMode, cellName, excludeRuleId));
		}

		@PostMapping("/api/mc-mappings/dry-run")
		@ResponseBody
		public ResponseEntity<?> dryRunMappingRule(@RequestBody Map<String, Object> payload, HttpServletRequest req) {
			if (!hasMappingAdminAccess(req)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).body(Collections.singletonMap("error", "Access denied"));
			}
			try {
				String ruleId = payload.get("ruleId") != null ? String.valueOf(payload.get("ruleId")) : null;
				String targetFormMode = payload.get("targetFormMode") != null ? String.valueOf(payload.get("targetFormMode")) : "";
				String targetCell = payload.get("targetCell") != null ? String.valueOf(payload.get("targetCell")) : "";
				String formulaExpr = payload.get("formulaExpr") != null ? String.valueOf(payload.get("formulaExpr")) : "";
				Integer roundScale = payload.get("roundScale") != null
						? Integer.valueOf(String.valueOf(payload.get("roundScale")))
						: 2;
				String reportDateStr = payload.get("reportDate") != null ? String.valueOf(payload.get("reportDate")) : "";
				String timeperiod = payload.get("timeperiod") != null ? String.valueOf(payload.get("timeperiod")) : "QUARTERLY";
				Date reportDate = (reportDateStr != null && !reportDateStr.trim().isEmpty())
						? new SimpleDateFormat("dd-MM-yyyy").parse(reportDateStr.trim())
						: null;

				return ResponseEntity.ok(mcMappingEngineService.dryRunFormula(ruleId, targetFormMode, targetCell,
						formulaExpr, roundScale, reportDate, timeperiod));
			} catch (Exception e) {
				return ResponseEntity.badRequest().body(Collections.singletonMap("error", e.getMessage()));
			}
		}

		@PostMapping("/api/mc-mappings/rules")
		@ResponseBody
		public ResponseEntity<?> saveMappingRule(@RequestBody Map<String, Object> payload, HttpServletRequest req) {
			if (!hasMappingAdminAccess(req)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).body(Collections.singletonMap("error", "Access denied"));
			}
			try {
				return ResponseEntity.ok(mcMappingEngineService.saveRule(payload, getSessionUserId(req)));
			} catch (IllegalArgumentException e) {
				return ResponseEntity.badRequest().body(Collections.singletonMap("error", e.getMessage()));
			} catch (Exception e) {
				logger.error("Error saving mapping rule", e);
				return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
						.body(Collections.singletonMap("error", "Failed to save rule: " + e.getMessage()));
			}
		}

		@PostMapping("/api/mc-mappings/rules/{ruleId}/toggle")
		@ResponseBody
		public ResponseEntity<?> toggleMappingRule(
				@PathVariable("ruleId") String ruleId,
				@RequestBody Map<String, Object> payload,
				HttpServletRequest req) {
			if (!hasMappingAdminAccess(req)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).body(Collections.singletonMap("error", "Access denied"));
			}
			try {
				String activeFlg = payload.get("activeFlg") != null ? String.valueOf(payload.get("activeFlg")) : "N";
				return ResponseEntity.ok(mcMappingEngineService.toggleRule(ruleId, activeFlg, getSessionUserId(req)));
			} catch (IllegalArgumentException e) {
				return ResponseEntity.badRequest().body(Collections.singletonMap("error", e.getMessage()));
			} catch (Exception e) {
				logger.error("Error toggling mapping rule {}", ruleId, e);
				return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
						.body(Collections.singletonMap("error", "Failed to update rule status: " + e.getMessage()));
			}
		}

		@DeleteMapping("/api/mc-mappings/rules/{ruleId}")
		@ResponseBody
		public ResponseEntity<?> deleteMappingRule(@PathVariable("ruleId") String ruleId, HttpServletRequest req) {
			if (!hasMappingAdminAccess(req)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).body(Collections.singletonMap("error", "Access denied"));
			}
			try {
				return ResponseEntity.ok(mcMappingEngineService.deleteRule(ruleId, getSessionUserId(req)));
			} catch (IllegalStateException e) {
				return ResponseEntity.status(HttpStatus.CONFLICT).body(Collections.singletonMap("error", e.getMessage()));
			} catch (IllegalArgumentException e) {
				return ResponseEntity.badRequest().body(Collections.singletonMap("error", e.getMessage()));
			} catch (Exception e) {
				logger.error("Error deleting mapping rule {}", ruleId, e);
				return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
						.body(Collections.singletonMap("error", "Failed to delete rule: " + e.getMessage()));
			}
		}

		@PostMapping("/api/mc-mappings/rules/{ruleId}/apply")
		@ResponseBody
		public ResponseEntity<?> applyMappingRuleForPeriod(
				@PathVariable("ruleId") String ruleId,
				@RequestBody Map<String, Object> payload,
				HttpServletRequest req) {
			if (!hasMappingAdminAccess(req)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).body(Collections.singletonMap("error", "Access denied"));
			}
			try {
				String reportDateStr = payload.get("reportDate") != null ? String.valueOf(payload.get("reportDate")) : "";
				String timeperiod = payload.get("timeperiod") != null ? String.valueOf(payload.get("timeperiod")) : "QUARTERLY";
				Date reportDate = new SimpleDateFormat("dd-MM-yyyy").parse(reportDateStr.trim());
				return ResponseEntity.ok(mcMappingEngineService.applyRuleForPeriod(ruleId, reportDate, timeperiod,
						getSessionUserId(req)));
			} catch (IllegalArgumentException e) {
				return ResponseEntity.badRequest().body(Collections.singletonMap("error", e.getMessage()));
			} catch (Exception e) {
				logger.error("Error applying mapping rule {}", ruleId, e);
				return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
						.body(Collections.singletonMap("error", "Failed to apply rule: " + e.getMessage()));
			}
		}

		/** "Recalculate Totals" button: recalculates the function totals of this table and all mapped cells from the DB. */
		@PostMapping("/recalculateMcTotals")
		@ResponseBody
		@SuppressWarnings("unchecked")
		public ResponseEntity<?> recalculateMcTotals(@RequestBody Map<String, Object> payload, HttpServletRequest req) {
			String role = String.valueOf(req.getSession().getAttribute("ROLEID")).trim().toUpperCase();
			if (!"ADM-M".equals(role)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).body(Collections.singletonMap("error", "Access denied"));
			}
			try {
				String formMode = String.valueOf(payload.get("formMode"));
				String reportDateStr = String.valueOf(payload.get("reportDate")).trim();
				String timeperiod = String.valueOf(payload.get("timeperiod")).trim();
				Date reportDate = new SimpleDateFormat("dd-MM-yyyy").parse(reportDateStr);

				List<String> signedOff = jdbcTemplate.queryForList(
						"SELECT ENTITY_FLG FROM RT_MC_TABLE1 WHERE REPORT_DATE = TO_DATE(?, 'DD-MM-YYYY') AND BRANCH_CODE = ?",
						String.class, reportDateStr, timeperiod);
				if (signedOff.contains("Y")) {
					return ResponseEntity.status(HttpStatus.CONFLICT).body(Collections.singletonMap("error",
							"The final sign off is already done for this period, so the values cannot be recalculated."));
				}

				Map<String, Object> result = mcMappingEngineService.recalculateTable(formMode,
						(List<Map<String, Object>>) payload.get("totals"), reportDate, timeperiod);
				Map<String, String> updated = (Map<String, String>) result.get("updated");
				if (!updated.isEmpty()) {
					String details = updated.toString();
					auditService.auditMCEntitymanual("RECALCULATE", reportDateStr, rT_MC_TABLE_Service.screenName(formMode),
							"RT_MC_DATA_RECORD", "Total and Mapped Cells",
							"Recalculated " + updated.size() + " cell(s) Successfully",
							details.length() > 1000 ? details.substring(0, 1000) : details);
				}
				if (!hasMappingAdminAccess(req)) {
					updated.replaceAll((cell, value) -> ""); // the page only needs the count
				}
				return ResponseEntity.ok(result);
			} catch (IllegalArgumentException e) {
				return ResponseEntity.badRequest().body(Collections.singletonMap("error", e.getMessage()));
			} catch (Exception e) {
				logger.error("Error recalculating totals", e);
				return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
						.body(Collections.singletonMap("error", "Failed to recalculate the totals."));
			}
		}

		/**
		 * true when both CRO and CCO verified the cell, or verified the auto-calculated total of its column. Nobody can
		 * change, verify, revert or revoke such a cell until a manager unlocks it (see managerSignOffUnlock).
		 */
		private boolean isCellSignedOff(String formMode, Date reportDate, String cellName, String timeperiod) {
			if (formMode == null || reportDate == null || cellName == null || timeperiod == null) {
				return false;
			}
			String cell = cellName.trim().toUpperCase();
			if (hasBothExecApprovals(formMode, reportDate, cell, timeperiod)) {
				return true;
			}
			int totalRow = getTotalRowNumber(formMode.trim());
			if (totalRow <= 0 || !cell.matches("R\\d+_\\w+") || cell.startsWith("R" + totalRow + "_")) {
				return false;
			}
			String totalCell = "R" + totalRow + "_" + cell.replaceFirst("^R\\d+_", "");
			return hasBothExecApprovals(formMode, reportDate, totalCell, timeperiod) && isAutoTotalCell(formMode, totalCell);
		}

		private boolean hasBothExecApprovals(String formMode, Date reportDate, String cell, String timeperiod) {
			List<?> rows = entityManager
					.createQuery("SELECT r.croVerifyFlg, r.ccoVerifyFlg FROM RT_MC_DATA_RECORD_ENTITY r"
							+ " WHERE r.formMode = :formMode AND r.reportDate = :reportDate AND r.timeperiod = :timeperiod"
							+ " AND UPPER(r.cellName) = :cell ORDER BY r.id DESC")
					.setParameter("formMode", formMode).setParameter("reportDate", reportDate)
					.setParameter("timeperiod", timeperiod).setParameter("cell", cell).setMaxResults(1).getResultList();
			if (rows.isEmpty()) {
				return false;
			}
			Object[] flags = (Object[]) rows.get(0);
			return "Y".equals(flags[0]) && "Y".equals(flags[1]);
		}

		/** A total that is calculated from the cells above it: not allotted to a department and not formula mapped. */
		private boolean isAutoTotalCell(String formMode, String totalCell) {
			String mode = formMode.trim().toLowerCase();
			String table = rT_MC_TABLE_Service.getMainTableName(mode, totalCell);
			if ("bankinformation".equals(mode) || !totalCell.matches("R\\d+_\\w+") || table == null
					|| !table.matches("RT_MC_TABLE[0-9_]+")
					|| mcMappingEngineService.getActiveTargetCellsForFormMode(mode).contains(totalCell)) {
				return false;
			}
			List<String> config = jdbcTemplate.queryForList(
					"SELECT " + totalCell + " FROM " + table + " WHERE BRANCH_CODE = 'DEPT'", String.class);
			String value = config.isEmpty() || config.get(0) == null ? "" : config.get(0).trim();
			return "-".equals(value) || isNaDeptConfig(value) || isCalcOpOnlyDeptConfig(value);
		}

		/**
		 * Manager unlocks a value that CRO and CCO signed off. REVOKE removes both approvals, so CRO and CCO must verify
		 * again. REVERT also sends the value (for a calculated total: the cells above it) back to the maker.
		 */
		@PostMapping("/managerSignOffUnlock")
		@Transactional
		public ResponseEntity<String> managerSignOffUnlock(@RequestParam("formMode") String formMode,
				@RequestParam("reportDate") String reportDateStr, @RequestParam("timeperiod") String timeperiod,
				@RequestParam("cellName") String cellName, @RequestParam("action") String action,
				@RequestParam("remarks") String remarks, HttpServletRequest req) throws java.text.ParseException {

			String role = String.valueOf(req.getSession().getAttribute("ROLEID")).trim().toUpperCase();
			if (!"MGR".equals(role) && !"SUP-ADM".equals(role)) {
				return ResponseEntity.status(HttpStatus.FORBIDDEN).body("Only a Manager can revoke or revert a signed off value.");
			}
			boolean revert = "REVERT".equals(action);
			if ((!revert && !"REVOKE".equals(action)) || remarks.trim().isEmpty()) {
				return ResponseEntity.badRequest().body("Action and remarks are required.");
			}
			Date reportDate = new SimpleDateFormat("dd-MM-yyyy").parse(reportDateStr.trim());
			String cell = cellName.trim().toUpperCase();
			if (!hasBothExecApprovals(formMode, reportDate, cell, timeperiod)) {
				return ResponseEntity.status(HttpStatus.CONFLICT)
						.body("This value is not signed off by both CRO and CCO. Please refresh the page.");
			}
			if (revert && mcMappingEngineService.getActiveTargetCellsForFormMode(formMode).contains(cell)) {
				return ResponseEntity.badRequest().body("A formula mapped value has no maker to revert to. Use Revoke.");
			}
			List<String> finalSignOff = jdbcTemplate.queryForList(
					"SELECT ENTITY_FLG FROM RT_MC_TABLE1 WHERE REPORT_DATE = TO_DATE(?, 'DD-MM-YYYY') AND BRANCH_CODE = ?",
					String.class, reportDateStr.trim(), timeperiod);
			if (finalSignOff.contains("Y")) {
				return ResponseEntity.status(HttpStatus.CONFLICT).body("The final sign off is already done for this period.");
			}

			List<String> revertCells = new ArrayList<>();
			revertCells.add(cell);
			if (revert && isAutoTotalCell(formMode, cell)) {
				String suffix = cell.replaceFirst("^R\\d+_", "");
				List<?> names = entityManager
						.createQuery("SELECT DISTINCT UPPER(r.cellName) FROM RT_MC_DATA_RECORD_ENTITY r"
								+ " WHERE r.formMode = :formMode AND r.reportDate = :reportDate"
								+ " AND r.timeperiod = :timeperiod AND r.verifyFlg = 'Y'")
						.setParameter("formMode", formMode).setParameter("reportDate", reportDate)
						.setParameter("timeperiod", timeperiod).getResultList();
				for (Object n : names) {
					if (!cell.equals(n) && String.valueOf(n).replaceFirst("^R\\d+_", "").equals(suffix)) {
						revertCells.add(String.valueOf(n));
					}
				}
			}

			entityManager
					.createQuery("UPDATE RT_MC_DATA_RECORD_ENTITY r SET r.croVerifyFlg = null, r.ccoVerifyFlg = null"
							+ " WHERE r.formMode = :formMode AND r.reportDate = :reportDate AND r.timeperiod = :timeperiod"
							+ " AND UPPER(r.cellName) = :cell")
					.setParameter("formMode", formMode).setParameter("reportDate", reportDate)
					.setParameter("timeperiod", timeperiod).setParameter("cell", cell).executeUpdate();
			if (revert) {
				entityManager
						.createQuery("UPDATE RT_MC_DATA_RECORD_ENTITY r SET r.verifyFlg = 'N', r.remarks = :remarks"
								+ " WHERE r.formMode = :formMode AND r.reportDate = :reportDate"
								+ " AND r.timeperiod = :timeperiod AND UPPER(r.cellName) IN (:cells)")
						.setParameter("remarks", "Reverted by Manager: " + remarks.trim())
						.setParameter("formMode", formMode).setParameter("reportDate", reportDate)
						.setParameter("timeperiod", timeperiod).setParameter("cells", revertCells).executeUpdate();
			}

			// The table is no longer fully verified, so its tick mark is removed
			Set<String> tables = new LinkedHashSet<>(Arrays.asList(rT_MC_TABLE_Service.getMainTableName(formMode, "R7_X"),
					rT_MC_TABLE_Service.getMainTableName(formMode, "R99_X")));
			for (String table : tables) {
				entityManager
						.createNativeQuery("UPDATE " + table + " SET VERIFY_FLG = NULL WHERE REPORT_DATE = :reportDate"
								+ " AND BRANCH_CODE = :timeperiod AND VERIFY_FLG = 'Y'")
						.setParameter("reportDate", new java.sql.Date(reportDate.getTime()))
						.setParameter("timeperiod", timeperiod).executeUpdate();
			}

			auditService.auditMCEntitymanual("MANAGER " + action, reportDateStr, rT_MC_TABLE_Service.screenName(formMode),
					rT_MC_TABLE_Service.getMainTableName(formMode, cell) + " & RT_MC_DATA_RECORD", cell,
					"Manager " + (revert ? "Reverted" : "Revoked") + " the CRO/CCO Sign Off Successfully", remarks.trim());
			return ResponseEntity.ok(revert ? "Value reverted." : "Sign off revoked.");
		}
}