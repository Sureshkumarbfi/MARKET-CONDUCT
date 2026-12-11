package com.bornfire.xbrl.controllers;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.lang.reflect.Field;
import java.lang.reflect.Method;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.sql.SQLException;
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
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Objects;
import java.util.Optional;
import java.util.StringJoiner;
import java.util.UUID;
import java.util.concurrent.ConcurrentHashMap;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.stream.Stream;

import javax.persistence.EntityManager;
import javax.persistence.NoResultException;
import javax.persistence.ParameterMode;
import javax.persistence.PersistenceContext;
import javax.persistence.StoredProcedureQuery;
import javax.servlet.http.HttpServletRequest;
import javax.servlet.http.HttpServletResponse;
import javax.servlet.http.HttpSession;
import javax.transaction.Transactional;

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
import org.apache.poi.xssf.streaming.SXSSFSheet;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xwpf.extractor.XWPFWordExtractor;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import java.io.InputStream;
import java.io.UnsupportedEncodingException;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.ss.util.CellRangeAddress;
import org.springframework.http.HttpStatus;
import org.hibernate.SessionFactory;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.BeanUtils;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.beans.propertyeditors.CustomDateEditor;
import org.springframework.boot.context.properties.ConfigurationProperties;
import org.springframework.core.io.ByteArrayResource;
import org.springframework.format.annotation.DateTimeFormat;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.jdbc.core.JdbcTemplate;
import org.springframework.stereotype.Controller;
import org.springframework.ui.Model;
import org.springframework.web.bind.WebDataBinder;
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
import org.springframework.web.servlet.mvc.support.RedirectAttributes;
import org.apache.poi.hssf.util.HSSFColor;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.hssf.usermodel.HSSFFont;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import com.bornfire.xbrl.entities.*;
import com.bornfire.xbrl.entities.RT_MC_DATA_RECORD_REPO.RecordMetadataProjection;
import com.bornfire.xbrl.dto.EodAcctBalExcepUpdateDto;
import com.bornfire.xbrl.services.ASL_Excel_Services;
import com.bornfire.xbrl.services.AccessAndRolesServices;
import com.bornfire.xbrl.services.AuditService;
import com.bornfire.xbrl.services.McServiceAuditDateHelper;
import com.bornfire.xbrl.services.McServiceAuditDateHelper.ResolvedDates;
import com.bornfire.xbrl.services.Bloomberg_services;
import com.bornfire.xbrl.services.BankingBookBillDataService;
import com.bornfire.xbrl.services.Excel_Services;
import com.bornfire.xbrl.services.LoginServices;
import com.bornfire.xbrl.services.ProvisioningFileUploadService;
import com.bornfire.xbrl.services.RT_ACPR_SERVICE;
import com.bornfire.xbrl.services.RT_CCR_DATA_Service;
import com.bornfire.xbrl.services.RT_DataControlService;
import com.bornfire.xbrl.services.RT_ForeignCurrencyDepositService;

import com.bornfire.xbrl.services.RT_MC_TABLE_ALL_Service;

import com.bornfire.xbrl.services.IrsSensReportService;
import com.bornfire.xbrl.dto.SlsSensScenarioDto;
import com.bornfire.xbrl.util.UploadMessageHelper;

import com.bornfire.xbrl.services.DaylightDataUploadService;
import com.bornfire.xbrl.services.ECLDataUploadService;

import com.bornfire.xbrl.services.OvernightForeignCcyUploadService;

import com.bornfire.xbrl.services.counter_services;
import com.fasterxml.jackson.core.type.TypeReference;
import com.fasterxml.jackson.databind.ObjectMapper;

@Controller
@ConfigurationProperties("default")
public class XBRLNavigationController {

	private static final Logger logger = LoggerFactory.getLogger(XBRLNavigationController.class);
	/*
	 * @PersistenceContext private EntityManager entityManager;
	 * 
	 */
	@Autowired
	Bloomberg_services bloombergService;
	
	@Autowired
	DaylightDataUploadService daylightDataUploadService;

	@Autowired
	OvernightForeignCcyUploadService overnightForeignCcyUploadService;
	
	@Autowired
	ECLDataUploadService ecldatauploadservice;
	
	@Autowired
	RtBloombergData_Rep rtBloombergdata_rep;

	@Autowired
	IrsSensReportService irsSensReportService;

	@Autowired
	AuditService auditService;
	
	@Autowired
	UserProfileRep UserProfileReps;

	@Autowired
	ASL_Excel_Services ASL_Excel_Servicess;

	@Autowired
	Excel_Services Excel_Servicess;
	
	@Autowired
	Counterparty_Rep Counterparty_Reps;
	
	@Autowired
	counter_services counter_servicess;
	
	@Autowired
	LoginServices loginServices;
	
	@Autowired
	SessionFactory sessionFactory;

	@Autowired
	AccessAndRolesServices AccessRoleService;

	@Autowired
	AccessandRolesRepository accessandrolesrepository;

	@Autowired
	RT_DataControlService RT_DataControlService;

	@Autowired
	RT_DatacontrolRepository RT_DatacontrolRepository;

	@Autowired
	RT_BankNameMasterRepository bankRepo;

	@Autowired
	RT_CountryRiskDropdownRepo countryRepo;

	@Autowired
	private BankingBookBillDataService bankingBookBillDataService;

	@Autowired
	private BankingBookBillDataRepo bankingBookBillDataRepo;

	@Autowired
	RT_ForeignCurrencyDepositService foreigncurrencydepositService;

	@Autowired
	RT_Matrix_monitoring_rep RT_Matrix_monitoring_rep;

	@Autowired
	RT_RWA_Fund_base_data_rep RT_RWA_Fund_base_data_rep;

	@Autowired
	Groupexp_cust_maintain_rep Groupexp_cust_maintain_rep;

	@Autowired
	ProvisioningFileUploadService ProvisioningFileUploadService;

	@Autowired
	RT_Report_Master_Repo Rpt_Master_Repo;

	@Autowired
	Eod_Acct_Bal_Excep_Table_Repo eodAcctBalExcepTableRepo;
	
	private String pagesize;

	public String getPagesize() {
		return pagesize;
	}

	public void setPagesize(String pagesize) {
		this.pagesize = pagesize;
	}

	@RequestMapping(value = "MenuLanding", method = { RequestMethod.GET, RequestMethod.POST })
	public String menuLanding(HttpServletRequest req) {
		Boolean otpPending = (Boolean) req.getSession().getAttribute("LOGIN_OTP_PENDING");
		Boolean otpVerified = (Boolean) req.getSession().getAttribute("LOGIN_OTP_VERIFIED");
		if (Boolean.TRUE.equals(otpPending) || !Boolean.TRUE.equals(otpVerified)) {
			return "redirect:/login-otp";
		}
		return "XBRLMenuLanding";
	}

	@RequestMapping(value = "Dashboard", method = { RequestMethod.GET, RequestMethod.POST })
	public String dashboard(Model md, HttpServletRequest req) {
		Boolean otpPending = (Boolean) req.getSession().getAttribute("LOGIN_OTP_PENDING");
		Boolean otpVerified = (Boolean) req.getSession().getAttribute("LOGIN_OTP_VERIFIED");
		if (Boolean.TRUE.equals(otpPending) || !Boolean.TRUE.equals(otpVerified)) {
			return "redirect:/login-otp";
		}

		String domainid = (String) req.getSession().getAttribute("DOMAINID");
		String userid = (String) req.getSession().getAttribute("USERID");
		String ROLEID = (String) req.getSession().getAttribute("ROLEID");
		String BRANCH_NAME = (String) req.getSession().getAttribute("BRANCHNAME");

		LocalDate today = LocalDate.now(); // Get today's date
		Date Todaydate = java.sql.Date.valueOf(today.minusDays(0));

		md.addAttribute("changepassword", loginServices.checkPasswordChangeReq(userid));
		md.addAttribute("checkpassExpiry", loginServices.checkpassexpirty(userid));
		md.addAttribute("checkAcctExpiry", loginServices.checkAcctexpirty(userid));
		int completed = 0;
		int uncompleted = 0;

		// Retrive Current date Matrix data
		List<RT_Matrix_monitoring_entity> Matrixdata = RT_Matrix_monitoring_rep.Getcurrentdatematrixcal();

		md.addAttribute("completed", completed);
		md.addAttribute("uncompleted", uncompleted);
		md.addAttribute("Matrixlistdata", Matrixdata);
		md.addAttribute("menu", "Dashboard");
		return "XBRLDashboard";
	}

	@RequestMapping(value = "matrix-analytics", method = { RequestMethod.GET, RequestMethod.POST })
	public String matrixAnalytics(@RequestParam("sno") String sno,
			@RequestParam("reportDate") String reportDate,
			@RequestParam("label") String label,
			HttpServletRequest req) {
		Boolean otpPending = (Boolean) req.getSession().getAttribute("LOGIN_OTP_PENDING");
		Boolean otpVerified = (Boolean) req.getSession().getAttribute("LOGIN_OTP_VERIFIED");
		if (Boolean.TRUE.equals(otpPending) || !Boolean.TRUE.equals(otpVerified)) {
			return "redirect:/login-otp";
		}

		return "redirect:Dashboard?sno=" + encodeQueryParam(sno)
				+ "&reportDate=" + encodeQueryParam(reportDate)
				+ "&label=" + encodeQueryParam(label);
	}

	private static String encodeQueryParam(String value) {
		try {
			return URLEncoder.encode(value != null ? value : "", StandardCharsets.UTF_8.name());
		} catch (UnsupportedEncodingException e) {
			return value != null ? value : "";
		}
	}

	@RequestMapping(value = "AccessandRoles", method = { RequestMethod.GET, RequestMethod.POST })
	public String IPSAccessandRoles(@RequestParam(required = false) String formmode,
			@RequestParam(required = false) String userid, @RequestParam(required = false) Optional<Integer> page,
			@RequestParam(value = "size", required = false) Optional<Integer> size, Model md, HttpServletRequest req) {

		String roleId = (String) req.getSession().getAttribute("ROLEID");
		// System.out.println("role id is : " + roleId);
		md.addAttribute("IPSRoleMenu", AccessRoleService.getRoleMenu(roleId));

		if (formmode == null || formmode.equals("list")) {
			md.addAttribute("menu", "ACCESS AND ROLES");
			md.addAttribute("menuname", "ACCESS AND ROLES");
			md.addAttribute("formmode", "list");
			md.addAttribute("AccessandRoles", accessandrolesrepository.rulelist());

		}/* else if (formmode.equals("add")) {

		} *//*
			 * else if (formmode.equals("add")) { md.addAttribute("menuname",
			 * "ACCESS AND ROLES - ADD"); md.addAttribute("formmode", "add"); }
			 */
		else if (formmode.equals("add")) {

		    md.addAttribute("menuname", "ACCESS AND ROLES - ADD");
		    md.addAttribute("formmode", "add");

		    // Create a new empty AccessAndRoles object
		    AccessAndRoles newRole = new AccessAndRoles();
		    md.addAttribute("IPSAccessRole", newRole);
		}else if (formmode.equals("edit")) {
			md.addAttribute("menuname", "ACCESS AND ROLES - EDIT");
			md.addAttribute("formmode", formmode);
			md.addAttribute("IPSAccessRole", AccessRoleService.getRoleId(userid));
		} else if (formmode.equals("view")) {
			md.addAttribute("menuname", "ACCESS AND ROLES - INQUIRY");
			md.addAttribute("formmode", formmode);
			md.addAttribute("IPSAccessRole", AccessRoleService.getRoleId(userid));

		} else if (formmode.equals("verify")) {
			md.addAttribute("menuname", "ACCESS AND ROLES - VERIFY");
			md.addAttribute("formmode", formmode);
			md.addAttribute("IPSAccessRole", AccessRoleService.getRoleId(userid));

		} else if (formmode.equals("delete")) {
			md.addAttribute("menuname", "ACCESS AND ROLES - DELETE");
			md.addAttribute("formmode", formmode);
			md.addAttribute("IPSAccessRole", AccessRoleService.getRoleId(userid));
		}

		md.addAttribute("adminflag", "adminflag");
		md.addAttribute("userprofileflag", "userprofileflag");

		return "AccessandRoles";
	}
	
	
	@RequestMapping(value = "BloombergData", method = { RequestMethod.GET, RequestMethod.POST })
	public String BloombergData(@RequestParam(required = false) String formmode,
			@RequestParam(required = false) String userid, @RequestParam(required = false) String isin,
			 Model md, HttpServletRequest req) {

		String roleId = (String) req.getSession().getAttribute("ROLEID");
		// System.out.println("role id is : " + roleId);
		md.addAttribute("roleId", roleId);

		if (formmode == null || formmode.equals("list")) {
			md.addAttribute("menu", "Bloomberg Data");
			md.addAttribute("menuname", "Bloomberg Data");
			md.addAttribute("formmode", "list");
			md.addAttribute("BloombergDatalist", rtBloombergdata_rep.getrtbloombergdatalist());
			

		} else if (formmode.equals("add")) {
			md.addAttribute("menu", "Bloomberg Data");
			md.addAttribute("menuname", "Bloomberg Data");
			md.addAttribute("formmode", "add");
			md.addAttribute("BloombergData", new RtBloombergData());
		}
		
		else if (formmode.equals("edit")) {
			md.addAttribute("menu", "Bloomberg Data");
			md.addAttribute("menuname", "Bloomberg Data");
			md.addAttribute("formmode", "edit");
			md.addAttribute("BloombergData",rtBloombergdata_rep.getrtbloombergdatabyisin(isin));
		}
		

		return "BloombergData";
	}
	
	@PostMapping("/saveBloomberg")
	@ResponseBody
	public String saveBloomberg(
	        @ModelAttribute RtBloombergData data,
	        @RequestParam("formmode") String formmode,
	        HttpServletRequest rq) {

	    String userid = (String) rq.getSession().getAttribute("USERID");

	    if (userid == null) {
	        return "Session Expired. Please login again.";
	    }

	    String msg = bloombergService.addData(data, formmode, userid);

	    System.out.println("msg=" + msg);

	    return msg;
	}
	
	

	@RequestMapping(value = "createAccessRole", method = RequestMethod.POST)
	@ResponseBody
	public String createAccessRoleEn(@RequestParam("formmode") String formmode,
			@RequestParam(value = "adminValue", required = false) String adminValue,
			@RequestParam(value = "RT_ReportsValue", required = false) String RT_ReportsValue,
			@RequestParam(value = "aslValue", required = false) String aslValue,
			@RequestParam(value = "aslUploadValue", required = false) String aslUploadValue,
			@RequestParam(value = "auditUsValue", required = false) String auditUsValue,
			@RequestParam(value = "finalString", required = false) String finalString,
			@ModelAttribute AccessAndRoles alertparam, Model md, HttpServletRequest rq) {

		String userid = (String) rq.getSession().getAttribute("USERID");
		String roleId = (String) rq.getSession().getAttribute("ROLEID");
		md.addAttribute("IPSRoleMenu", AccessRoleService.getRoleMenu(roleId));

		String msg = AccessRoleService.addPARAMETER(alertparam, formmode, adminValue, RT_ReportsValue, aslValue,
				aslUploadValue, auditUsValue, finalString, userid);

		return msg;
	}

	@PostMapping("verifyRole")
	@ResponseBody
	public String verifyRole(@RequestParam("roleId") String roleId, HttpServletRequest rq) {
		String userId = (String) rq.getSession().getAttribute("USERID");

		Optional<AccessAndRoles> optionalRole = accessandrolesrepository.findById(roleId);

		if (!optionalRole.isPresent()) {
			return "Role not found. Cannot verify.";
		}

		AccessAndRoles role = optionalRole.get();

		if ("Y".equalsIgnoreCase(role.getEntityFlg())) {
			return "Role already verified.";
		}

		role.setEntityFlg("Y");
		role.setAuthUser(userId);
		role.setAuthTime(new Date());

		accessandrolesrepository.save(role);

		return "Role verified successfully.";
	}

	@GetMapping("/checkRoleExists")
	@ResponseBody
	public String checkRoleExists(@RequestParam("roleId") String roleId) {
		boolean exists = accessandrolesrepository.findById(roleId).isPresent();
		return exists ? "exists" : "not_exists";
	}

	@RequestMapping(value = "UserProfile", method = { RequestMethod.GET, RequestMethod.POST })
	public String userprofile(@RequestParam(required = false) String formmode,
			@RequestParam(required = false) String userid, Model md, HttpServletRequest req) {

		String loginuserid = (String) req.getSession().getAttribute("USERID");
		String WORKCLASSAC = (String) req.getSession().getAttribute("WORKCLASS");
		String ROLEIDAC = (String) req.getSession().getAttribute("ROLEID");

		// Always provide these for dropdowns/logic
		md.addAttribute("RuleIDType", accessandrolesrepository.roleidtype());
		md.addAttribute("WORKCLASSAC", WORKCLASSAC);
		md.addAttribute("ROLEIDAC", ROLEIDAC);
		md.addAttribute("loginuserid", loginuserid);

		List<String> dropdownOptions = Arrays.asList("IT", "Risk", "HR", "Operations","CFO","CED","Digital","FRM","Retail-CASA","ISO","Retail/SME","Recovery","Marketing","IA","Compliance");
		md.addAttribute("md", dropdownOptions);
		
		if (formmode == null || formmode.equals("list")) {
			md.addAttribute("formmode", "list");
			md.addAttribute("userProfiles", loginServices.getUsersList());
		} else {
			md.addAttribute("formmode", formmode);
			UserProfile user;
			if (formmode.equals("add")) {
				user = new UserProfile();
				user.setLogin_low("00:00");
				user.setLogin_high("23:59");
			} else {
				user = loginServices.getUser(userid);
			}
			md.addAttribute("userProfile", user);
		}
		return "XBRLUserprofile";
	}

	@RequestMapping(value = "verifyUser", method = RequestMethod.POST)
	@ResponseBody
	public String verifyUser(@ModelAttribute UserProfile userprofile, Model md, HttpServletRequest rq) {
		String userid = (String) rq.getSession().getAttribute("USERID");
		String msg = loginServices.verifyUser(userprofile, userid);

		return msg;

	}

	@GetMapping("/getRoleDetails")
	@ResponseBody
	public AccessAndRoles getRoleDetails(@RequestParam String roleId) {
		// System.out.println("role id for fetching is : " + roleId);
		AccessAndRoles access = accessandrolesrepository.findById(roleId).orElse(null);

		/*
		 * if (access != null) { System.out.println("roleDesc = " +
		 * access.getRoleDesc()); // <== ADD THIS System.out.println("workClass = " +
		 * access.getWorkClass()); // <== ADD THIS System.out.println("permission = " +
		 * access.getPermissions()); // <== ADD THIS System.out.println("module = " +
		 * access.getDomainId()); // <== ADD THIS }
		 */

		return access;
	}

	@RequestMapping(value = "createUser", method = RequestMethod.POST)
	@ResponseBody
	public String createUser(@RequestParam("formmode") String formmode, @ModelAttribute UserProfile userprofile,
			Model md, HttpServletRequest rq) {

		String mob = (String) rq.getSession().getAttribute("MOBILENUMBER");
		String role = (String) rq.getSession().getAttribute("ROLEDESC");
		String userId = (String) rq.getSession().getAttribute("USERID");
		String userName = (String) rq.getSession().getAttribute("USERNAME");
		String msg = loginServices.addUser(userprofile, formmode, userId, userName, mob, role);

		return msg;
	}

	@RequestMapping(value = "deleteuser", method = RequestMethod.POST)
	@ResponseBody
	public String deleteuser(@RequestParam("formmode") String userid, Model md, HttpServletRequest rq) {

		String msg = loginServices.deleteuser(userid);

		return msg;

	}

	// In Reports
	// In Modify section If we select the Bank name other details are fetching code
	@RequestMapping(value = "getBankDetails", method = RequestMethod.GET)
	public ResponseEntity<Map<String, String>> getBankDetails(@RequestParam String bankName) {

		RT_BankNameMaster bank = bankRepo.findByBankName(bankName);
		if (bank == null) {
			return ResponseEntity.notFound().build();
		}

		Map<String, String> bankDetails = new HashMap<>();
		bankDetails.put("bankSymbol", bank.getBankSymbol());
		bankDetails.put("conventionalIslamic", bank.getConventionalIslamic());
		bankDetails.put("localForeign", bank.getLocalForeign());
		bankDetails.put("cbuaeTiering", bank.getCbuaeTiering());

		return ResponseEntity.ok(bankDetails);
	}

	// In Modify section If we select the Country of Risk, cbuaeGeographicalZone
	// fetching code
	@RequestMapping(value = "getCountryDetails", method = RequestMethod.GET)
	public ResponseEntity<Map<String, String>> getCountryDetails(@RequestParam String countryName) {
		RT_CountryRiskDropdown country = countryRepo.findByCountryOfRisk(countryName);
		System.out.println("Fetched country details for: " + countryName);

		if (country == null) {
			return ResponseEntity.notFound().build();
		}

		Map<String, String> response = new HashMap<>();
		response.put("cbuaeGeographicalZone", country.getCbuaeGeographicalZone());

		return ResponseEntity.ok(response);
	}

	// Creating Data Control
	@PostMapping("/createDataControl")
	@ResponseBody
	public String createDataControl(
			@RequestParam(name = "formmode", required = false, defaultValue = "add") String formmode,
			@RequestParam(name = "report_name", required = false, defaultValue = "add") String report_name,
			@ModelAttribute RT_DataControl dto, HttpServletRequest req) {
		System.out.println("Controller: createOrUpdateNostro() called");
		System.out.println("report name is: " + report_name);

		String userid = (String) req.getSession().getAttribute("USERID");
		//auditService.createBusinessAudit(userid, "ADD", "DATACONTROL", null, "BCBUAE_DATACONTROL");  -- call in service

		return RT_DataControlService.createOrUpdate(dto, formmode, report_name,userid);
	}






	@InitBinder
	public void initBinder(WebDataBinder binder) {
		SimpleDateFormat sdf = new SimpleDateFormat("yyyy-MM-dd");
		sdf.setLenient(false);
		binder.registerCustomEditor(Date.class, new CustomDateEditor(sdf, true));
	}

	@RequestMapping(value = "Bill_Details", method = RequestMethod.GET)
	public String billDetails(@RequestParam(required = false) String formmode, Model md,
			@DateTimeFormat(iso = DateTimeFormat.ISO.DATE) Date Report_date) {
		DateTimeFormatter formatter = DateTimeFormatter.ofPattern("dd-MM-yyyy");

		if ("list".equalsIgnoreCase(formmode) && Report_date != null) {
			md.addAttribute("branchList", bankingBookBillDataService.getBillDetailsByReportDate(Report_date));
			md.addAttribute("formmode", "list");
			md.addAttribute("lastDate", LocalDate.parse(new SimpleDateFormat("dd-MM-yyyy").format(Report_date), formatter));
		} else {
			Timestamp lastdatetimestamp = bankingBookBillDataRepo.findLastReportDate();
			LocalDate lastDate = null;
			if (lastdatetimestamp != null) {
				lastDate = lastdatetimestamp.toLocalDateTime().toLocalDate();
			}
			md.addAttribute("lastDate", lastDate);
			md.addAttribute("formmode", "list");
			if (lastDate != null) {
				md.addAttribute("branchList",
						bankingBookBillDataService.getBillDetailsByReportDate(java.sql.Date.valueOf(lastDate)));
			}
		}
		return "RT/Bill_Details";
	}

	@RequestMapping(value = "/downloadBillDetailsExcel", method = RequestMethod.GET)
	public ResponseEntity<ByteArrayResource> downloadBillDetailsExcel(HttpServletRequest req,
			@DateTimeFormat(iso = DateTimeFormat.ISO.DATE) Date Report_date) {
		logger.info("Controller: Received request for Bill Details Excel download.");
		try {
			byte[] excelData = bankingBookBillDataService.generateBillDetailsExcel(Report_date);
			if (excelData.length == 0) {
				return ResponseEntity.noContent().build();
			}
			ByteArrayResource resource = new ByteArrayResource(excelData);
			HttpHeaders headers = new HttpHeaders();
			headers.add(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=Bill_Details.xlsx");

			String userid = (String) req.getSession().getAttribute("USERID");
			auditService.createBusinessAudit(userid, "DOWNLOAD", "BILL_DETAILS_EXCEL", null, "BANKING_BOOK_BILL_DATA");

			return ResponseEntity.ok().headers(headers).contentLength(excelData.length)
					.contentType(MediaType.parseMediaType("application/vnd.ms-excel")).body(resource);
		} catch (Exception e) {
			logger.error("Controller ERROR: Error generating Bill Details Excel file.", e);
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).build();
		}
	}

	@RequestMapping(value = "Addcounter", method = { RequestMethod.GET, RequestMethod.POST })
	@ResponseBody
	public String Addcounter(@ModelAttribute Counterparty_Entity Counterparty_Entity,
			@RequestParam(required = false) String formmode,
			@RequestParam(required = false) String remarks, Model md, HttpServletRequest rq) {
		logger.info("Add counter party...");
		String userid = (String) rq.getSession().getAttribute("USERID");
		String roleId = (String) rq.getSession().getAttribute("ROLEID");
		String msg = counter_servicess.addcunter(Counterparty_Entity, userid, formmode, roleId, remarks);
		return msg;

	}

	@RequestMapping(value = "counterpartyDeleteDetails", method = RequestMethod.GET)
	@ResponseBody
	public Map<String, Object> counterpartyDeleteDetails(@RequestParam Long id) {
		return counter_servicess.getDeleteRequestDetails(id);
	}


	@RequestMapping(value = "/CallmanualReconprocedurerun", method = { RequestMethod.GET, RequestMethod.POST })
	public ResponseEntity<?> CallmanualReconprocedurerun(
			@RequestParam("report_date") @DateTimeFormat(pattern = "yyyy-MM-dd") Date reportDate) {

		System.out.println("Reconciliation Started");

		// What: The report date passed into the final risk procedure.
		// Why: The procedure checks this date and stops when Exposure Data still has a bank name issue.
		// How: Send the date as DD-MMM-YYYY, the same format the procedure already expects.
		SimpleDateFormat sdf = new SimpleDateFormat("dd-MMM-yyyy", Locale.ENGLISH);
		String formattedDate = sdf.format(reportDate).toUpperCase();

		try {
			StoredProcedureQuery query = entityManager
					.createStoredProcedureQuery("RT_ASL_FINAL_STATEMENT_GENERATE_PROCEDURE");
			query.registerStoredProcedureParameter(1, String.class, ParameterMode.IN);
			query.setParameter(1, formattedDate);
			query.execute();
			return ResponseEntity.ok("Reconciliation completed for " + formattedDate);
		} catch (Exception ex) {
			// What: The short sentence shown on the Calculate button.
			// Why: Oracle wraps the procedure message inside a long server error, and the screen was showing that whole error.
			// How: Read the raised procedure text and return only the sentence the user should see.
			String screenMessage = readFinalRiskProcedureMessage(ex, formattedDate);
			logger.error("Final risk calculate stopped for {}: {}", formattedDate, screenMessage);
			return ResponseEntity.status(HttpStatus.BAD_REQUEST).body(screenMessage);
		}
	}

	// What: The one line that Calculate should show when the procedure stops.
	// Why: Raise_application_error puts the real reason in ORA-20001, and the rest of the error is technical.
	// How: Walk down to the database error, keep the text after ORA-20001, and use a clear Exposure Data sentence for the bank name check.
	private String readFinalRiskProcedureMessage(Throwable error, String reportDate) {
		Throwable current = error;
		while (current != null) {
			if (current instanceof SQLException && current.getMessage() != null) {
				String text = current.getMessage();
				String marker = "ORA-20001:";
				int start = text.indexOf(marker);
				if (start >= 0) {
					String raisedMessage = text.substring(start + marker.length()).trim();
					int nextCode = raisedMessage.indexOf("ORA-");
					if (nextCode >= 0) {
						raisedMessage = raisedMessage.substring(0, nextCode).trim();
					}
					if (raisedMessage.toLowerCase().indexOf("bank name") >= 0) {
						return "Clear the issues in Exposure Data for " + reportDate + ".";
					}
					return raisedMessage;
				}
			}
			current = current.getCause();
		}
		return "Calculate could not be completed. Please try again.";
	}


	@RequestMapping(value = "/getcounterpartylist", method = RequestMethod.GET)
	@ResponseBody
	public List<Map<String, Object>> getcounterpartylist(HttpServletRequest req) {
		logger.info("Entered /getcounterpartylist ");

		List<Map<String, Object>> list = counter_servicess.getcounterpartylist();
		return list;
	}

	private String getCurrentYear() {
		return String.valueOf(Calendar.getInstance().get(Calendar.YEAR));
	}

	@RequestMapping(value = "getbranch", method = { RequestMethod.GET, RequestMethod.POST })
	@ResponseBody
	public String getbranch(@RequestParam(required = false) String selected_branch) {
		return counter_servicess.getbranch(selected_branch);
	}


	/*
	 * CCR_Data_Templates CREATED BY : SANJEEVI S
	 * 
	 */
	@PersistenceContext
	private EntityManager entityManager;

	@Autowired
	private RT_CCR_DATA_Service rtCCRDataService;



	/* iquidity risk Dashboard template */
	 @Autowired
	    private JdbcTemplate jdbcTemplate;
	private static final Map<String, byte[]> backgroundFileStore = new java.util.concurrent.ConcurrentHashMap<>();


	@GetMapping("/startBackgroundJob")
	@ResponseBody
	public String startBackgroundJob(@RequestParam String report_date, @RequestParam String rowid, @RequestParam String tablename) {
	    String jobId = UUID.randomUUID().toString();
	    new Thread(() -> {
	        try {
	        	System.out.println("rowid : " + rowid);

	        	String labelColumn = "BRF8_MAPPING_TABLE".equals(tablename) ? "REPORT_LABEL_1" : "REPORT_LABLE_1";
	        	String balanceColumn = "BRF8_MAPPING_TABLE".equals(tablename) ? "ACT_BALANCE_AMT_LC AS ACCT_BALANCE_LC" : "ACCT_BALANCE_LC";

	        	String sql = "SELECT CUST_ID, FORACID, ACCT_NAME, " + balanceColumn + ", "
	        	           + "ROWIDTOCHAR(ROWID) AS RID, REPORT_DATE "
	        	           + "FROM " + tablename
	        	           + " WHERE TO_CHAR(REPORT_DATE, 'DD-MM-YYYY') = ?";

	        	List<Map<String, Object>> allData = new ArrayList<>();

	        	if ("ALL".equalsIgnoreCase(rowid)) {
	        	    allData = jdbcTemplate.queryForList(sql, new Object[]{report_date});
	        	} else {
	        	    sql += " AND " + labelColumn + " = ?";
	        	    String[] rowidarray = rowid.replace(" ", "").split(",");
	        	    for (String singlerowid : rowidarray) {
	        	        Object[] args = new Object[]{report_date, singlerowid.trim()};
	        	        List<Map<String, Object>> data = jdbcTemplate.queryForList(sql, args);
	        	        allData.addAll(data);
	        	    }
	        	}

	        	if (allData.isEmpty()) {
	        	    backgroundFileStore.put(jobId, "NODATA".getBytes());
	        	    return;
	        	}

	            SXSSFWorkbook workbook = new SXSSFWorkbook(100);
	            Sheet sheet = workbook.createSheet("Detail");
	            ((SXSSFSheet) sheet).trackAllColumnsForAutoSizing();

	            /* --- STYLES --- */
	            Font headFont = workbook.createFont(); headFont.setBold(true);
	            CellStyle headStyle = workbook.createCellStyle(); headStyle.setFont(headFont);
	            setBorders(headStyle);

	            CellStyle dataStyle = workbook.createCellStyle(); setBorders(dataStyle);
	            
	            CellStyle dateStyle = workbook.createCellStyle(); setBorders(dateStyle);
	            dateStyle.setDataFormat(workbook.getCreationHelper().createDataFormat().getFormat("dd-MM-yyyy"));

	            /* --- HEADER --- */
	            String[] h = {"CUST ID", "ACCOUNT NO", "NAME", "BALANCE (AED)", "DATE"};
	            Row hr = sheet.createRow(0);
	            for(int i=0; i<h.length; i++) { Cell c = hr.createCell(i); c.setCellValue(h[i]); c.setCellStyle(headStyle); }

	            /* --- DATA --- */
				int rx = 1;
				for (Map<String, Object> m : allData) {
					Row r = sheet.createRow(rx++);
					Object custId = m.get("CUST_ID");
					fillCell(r, 0, custId != null ? custId.toString() : "", dataStyle);
					Object foracid = m.get("FORACID");
					fillCell(r, 1, foracid != null ? foracid.toString() : "", dataStyle);
					Object acctName = m.get("ACCT_NAME");
					fillCell(r, 2, acctName != null ? acctName.toString() : "", dataStyle);
					Cell c3 = r.createCell(3);
					Object balance = m.get("ACCT_BALANCE_LC");
					if (balance != null) {
						c3.setCellValue(Double.parseDouble(balance.toString()));
					}
					c3.setCellStyle(dataStyle);

					Cell c4 = r.createCell(4);
					Object reportDate = m.get("REPORT_DATE");
					if (reportDate instanceof Date) {
						c4.setCellValue((Date) reportDate);
					}
					c4.setCellStyle(dateStyle);
				}

	            for(int i=0; i<h.length; i++) sheet.autoSizeColumn(i);

	            ByteArrayOutputStream bos = new ByteArrayOutputStream();
	            workbook.write(bos);
	            backgroundFileStore.put(jobId, bos.toByteArray());
	            workbook.dispose();
	        } catch (Exception e) { e.printStackTrace(); }
	    }).start();
	    return jobId;
	}

	private void setBorders(CellStyle s) {
	    s.setBorderTop(BorderStyle.THIN); s.setBorderBottom(BorderStyle.THIN);
	    s.setBorderLeft(BorderStyle.THIN); s.setBorderRight(BorderStyle.THIN);
	}
	private void fillCell(Row r, int i, String v, CellStyle s) { Cell c = r.createCell(i); c.setCellValue(v); c.setCellStyle(s); }

	@GetMapping("/checkJobStatus")
	@ResponseBody
	public String checkJobStatus(@RequestParam String jobId) {
	    if (!backgroundFileStore.containsKey(jobId)) return "PROCESSING";
	    return new String(backgroundFileStore.get(jobId)).equals("NODATA") ? "ERROR" : "READY";
	}

	@GetMapping("/getBackgroundFile")
	public ResponseEntity<byte[]> getFile(@RequestParam String jobId) {
	    byte[] data = backgroundFileStore.remove(jobId);
	    return ResponseEntity.ok().header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=Detail_Report.xlsx").body(data);
	}



	private Date parseSlsAnalyticalReportDate(String reportdate) throws ParseException {
		if (reportdate == null || reportdate.trim().isEmpty()) {
			throw new ParseException("Report date is required", 0);
		}
		String trimmed = reportdate.trim();
		if (trimmed.contains("-")) {
			return new SimpleDateFormat("yyyy-MM-dd").parse(trimmed);
		}
		return new SimpleDateFormat("dd/MM/yyyy").parse(trimmed);
	}



	@RequestMapping(value = "Credit_risk", method = { RequestMethod.GET, RequestMethod.POST })
	public String Credit_risk_analysis(@RequestParam(required = false) String formmode, Model md,
			@RequestParam(value = "Report_date", required = false) @DateTimeFormat(iso = DateTimeFormat.ISO.DATE) Date Report_date,
			HttpServletRequest req) {

		System.out.println("Initial Report date : " + Report_date);

		LocalDate today = LocalDate.now(); // Get today's date

		if (Report_date != null) {
			Report_date = java.sql.Date.valueOf(normalizeDate(Report_date.toString()));
		} else {
			Report_date = java.sql.Date.valueOf(today.minusDays(1));
		}

		System.out.println("After validation Todaydate : " + Report_date);

		if (formmode.equals("Portfolio_analysis")) {
			List<Object[]> portfolioData = RT_RWA_Fund_base_data_rep.Getbranchwiseportfolio(Report_date);
			List<RT_Chart_pojo> chartList = new ArrayList<>();

			for (Object[] row : portfolioData) {

				RT_Chart_pojo chart = new RT_Chart_pojo();

				chart.setClassification(row[0] != null ? row[0].toString() : "Un Mapped Accounts");

				chart.setExposurebal(row[1] != null ? new BigDecimal(row[1].toString()) : BigDecimal.ZERO);

				chart.setExposureperc(row[2] != null ? new BigDecimal(row[2].toString()) : BigDecimal.ZERO);

				System.out.println("Classification > " + row[0] + " and Exposure Balance > " + row[1]
						+ " Exposure Perc > " + row[2]);
				chartList.add(chart); // ✔ IMPORTANT
			}

			md.addAttribute("Report_date", Report_date);
			md.addAttribute("Analysistabledata", chartList);
			md.addAttribute("formmode", "Portfolio_analysis");
			md.addAttribute("menuname", "Total Portfolio Exposure");

		}

		return "RT/RT_Credit_Risk_analysis.html";
	}

	@RequestMapping(value = "CustomerGrp_Maintenance", method = { RequestMethod.GET, RequestMethod.POST })
	public String CustomerGrp_Maintenance(@RequestParam(required = false) String formmode, Model md,
			@RequestParam(value = "Group_id", required = false) String Group_id, HttpServletRequest req) {

		if (formmode.equals("list")) {

			List<Groupexp_cust_maintain_entity> Groupdetails = Groupexp_cust_maintain_rep.Getactivegroupdetails();
			md.addAttribute("Groupdetails", Groupdetails);
			md.addAttribute("formmode", "list");
			md.addAttribute("menuname", "Group Exposure - list");
		} else if (formmode.equals("add")) {
			md.addAttribute("Groupdetail", new Groupexp_cust_maintain_entity());
			md.addAttribute("formmode", "add");
			md.addAttribute("menuname", "Group Exposure - Add");
			md.addAttribute("customerList", RT_RWA_Fund_base_data_rep.getcustomerdetail());
		} else if (formmode.equals("edit")) {
			md.addAttribute("formmode", formmode);
			md.addAttribute("Groupdetail", Groupexp_cust_maintain_rep.Getgroupdetails(Group_id));
			md.addAttribute("customerList", RT_RWA_Fund_base_data_rep.getcustomerdetail());
			md.addAttribute("menuname", "Group Exposure - Modify");
		}

		return "RT/RT_Cust_group_exposure.html";
	}

	private static java.sql.Date toReportSqlDate(Date reportDate) {
		if (reportDate == null) {
			return null;
		}
		if (reportDate instanceof java.sql.Date) {
			return (java.sql.Date) reportDate;
		}
		return java.sql.Date.valueOf(normalizeDate(reportDate.toString()));
	}

	public static String normalizeDate(String input) {
		DateTimeFormatter targetFormat = DateTimeFormatter.ofPattern("yyyy-MM-dd");

		// already in correct format?
		try {
			LocalDate.parse(input, targetFormat);
			return input; // return as-is
		} catch (Exception ignore) {
		}

		// try other known formats (dd-MM-yyyy before MM-dd-yyyy — dashboard uses day-first dates)
		DateTimeFormatter[] formats = { DateTimeFormatter.ofPattern("dd/MM/yyyy"),
				DateTimeFormatter.ofPattern("dd-MM-yyyy"), DateTimeFormatter.ofPattern("MM-dd-yyyy"),
				DateTimeFormatter.ofPattern("EEE MMM dd HH:mm:ss z yyyy", Locale.ENGLISH) // Tue Sep 30 00:00:00 GST
																							// 2025
		};

		for (DateTimeFormatter f : formats) {
			try {
				LocalDate date = LocalDate.parse(input, f);
				return date.format(targetFormat); // convert to yyyy-MM-dd
			} catch (Exception ignore) {
			}
		}

		throw new IllegalArgumentException("Invalid date format: " + input);
	}



	@Autowired
	private RT_ACPR_SERVICE acprService;

	

	// Page for FX
	@RequestMapping(value = "FXUPLOAD", method = { RequestMethod.GET, RequestMethod.POST })
	public String getFxPage(Model model) {
		return "RT_FX_Upload";
	}

	@RequestMapping(value = "SLSUPLOAD", method = { RequestMethod.GET, RequestMethod.POST })
	public String getSlsUploadPage(Model model) {
		return "RT_SLS_Upload";
	}

	/**
	 * Runs RT_ASL_MONEY_MARKET_EXPOSURE_PROCEDURE for the given report date after Treasury Placement upload.
	 */
	// What: Executes the Oracle stored procedure RT_ASL_MONEY_MARKET_EXPOSURE_PROCEDURE for one report date.
	// Why: Treasury Placement rows uploaded in File Upload must immediately update money market exposure.
	// How: Format reportDate as dd-MMM-yyyy in uppercase, bind parameter 1 as IN String, and run query.execute().
	private void runTreasuryPlacementExposureProcedure(Date reportDate) {
	    if (reportDate == null) {
	        throw new RuntimeException("Report date is required to run RT_ASL_MONEY_MARKET_EXPOSURE_PROCEDURE.");
	    }

	    SimpleDateFormat dateFormat = new SimpleDateFormat("dd-MMM-yyyy", Locale.ENGLISH);
	    String formattedDate = dateFormat.format(reportDate).toUpperCase(Locale.ENGLISH);

	    try {
	        logger.info("Running RT_ASL_MONEY_MARKET_EXPOSURE_PROCEDURE for report date: {}", formattedDate);
	        StoredProcedureQuery query = entityManager
	                .createStoredProcedureQuery("RT_ASL_MONEY_MARKET_EXPOSURE_PROCEDURE");
	        query.registerStoredProcedureParameter(1, String.class, ParameterMode.IN);
	        query.setParameter(1, formattedDate);
	        query.execute();
	        logger.info("Finished RT_ASL_MONEY_MARKET_EXPOSURE_PROCEDURE for report date: {}", formattedDate);
	    } catch (Exception ex) {
	        String errorReason = ex.getMessage();
	        Throwable current = ex;
	        while (current != null) {
	            if (current instanceof SQLException && current.getMessage() != null) {
	                errorReason = current.getMessage();
	                break;
	            }
	            current = current.getCause();
	        }
	        logger.error("Failed RT_ASL_MONEY_MARKET_EXPOSURE_PROCEDURE for {}: {}", formattedDate, errorReason, ex);
	        throw new RuntimeException("Treasury Placement uploaded, but RT_ASL_MONEY_MARKET_EXPOSURE_PROCEDURE failed for "
	                + formattedDate + ": " + errorReason);
	    }
	}

	private Date parseDdMmYyyyDate(String value) throws ParseException {
	    if (value == null || value.trim().isEmpty()) {
	        return null;
	    }
	    return new SimpleDateFormat("dd-MM-yyyy").parse(value.trim());
	}

	private Map<String, Long> extractUploadMetrics(String message) {
	    Map<String, Long> metrics = new HashMap<String, Long>();
	    metrics.put("total", 0L);
	    metrics.put("loaded", 0L);
	    metrics.put("failed", 0L);
	    if (message == null || message.trim().isEmpty()) {
	        return metrics;
	    }

	    Long total = extractMetricValue(message,
	            "(?i)(total\\s*rows\\s*processed|data\\s*rows\\s*processed|total\\s*(records|rows)?|records\\s*total)\\D*(\\d+)");
	    Long loaded = extractMetricValue(message,
	            "(?i)(inserted\\s*rows|loaded|inserted|processed\\s*success|success\\s*count|record\\s*count)\\D*(\\d+)");
	    Long failed = extractMetricValue(message, "(?i)(failed\\s*rows|failed|rejected|error\\s*count)\\D*(\\d+)");

	    if (total != null) {
	        metrics.put("total", total);
	    }
	    if (loaded != null) {
	        metrics.put("loaded", loaded);
	    }
	    if (failed != null) {
	        metrics.put("failed", failed);
	    }
	    if (metrics.get("total") == 0L && (metrics.get("loaded") > 0 || metrics.get("failed") > 0)) {
	        metrics.put("total", metrics.get("loaded") + metrics.get("failed"));
	    }
	    return metrics;
	}

	private Long extractMetricValue(String message, String regex) {
	    Pattern pattern = Pattern.compile(regex);
	    Matcher matcher = pattern.matcher(message);
	    if (!matcher.find()) {
	        return null;
	    }

	    for (int i = matcher.groupCount(); i >= 1; i--) {
	        String group = matcher.group(i);
	        if (group != null && group.matches("\\d+")) {
	            return Long.parseLong(group);
	        }
	    }
	    return null;
	}


	@RequestMapping(value = "LRDT_loansAdvancesConvertedAed", method = RequestMethod.GET)
	public String Liquidity_Risk_Dashboard_Template_loansAdvancesConvertedAed(
	        @RequestParam(required = false) String report_date, @RequestParam(required = false) String formmode, 
	        @RequestParam(required = false) String rowcurrency, 
	        Model model) {

	    List<Map<String, Object>> allData = new ArrayList<>();

	    boolean filterByCurrency = rowcurrency != null && !"ALL".equalsIgnoreCase(rowcurrency.trim());

	    String tablename1 = "BRF7_MAPPING_TABLE";
	    String rowid1 = "ROW101,ROW102";
	    
	    String sql1 = "SELECT CUST_ID, FORACID, ACCT_NAME, ACT_BALANCE_AMT_LC AS ACCT_BALANCE_LC, "
	            + "ROWIDTOCHAR(ROWID) AS RID, REPORT_DATE FROM " + tablename1
	            + " WHERE TO_CHAR(REPORT_DATE, 'DD-MM-YYYY') = ? AND REPORT_LABEL_1 = ? ";

	    if (filterByCurrency) {
	        sql1 += " AND ACCT_CRNCY_CODE = ?";
	    }

	    String[] rowidarray1 = rowid1.replace(" ", "").split(",");
	    for (String singlerowid : rowidarray1) {
	        Object[] args = filterByCurrency 
	            ? new Object[] { report_date, singlerowid.trim(), rowcurrency.trim() }
	            : new Object[] { report_date, singlerowid.trim() };
	            
	        allData.addAll(jdbcTemplate.queryForList(sql1, args));
	    }


	    String tablename2 = "brf9_detailtable";
	    String rowid2 = "ROW108";
	    String report_crit2 = "ROW108G,ROW108H,ROW108I,ROW108J";
	    
	    String sql2 = "SELECT CUST_ID, FORACID, ACCT_NAME, ACT_BALANCE_AMT_LC AS ACCT_BALANCE_LC, "
	            + "ROWIDTOCHAR(ROWID) AS RID, REPORT_DATE FROM " + tablename2
	            + " WHERE TO_CHAR(REPORT_DATE, 'DD-MM-YYYY') = ? AND REPORT_LABEL_1 = ? AND report_addl_criteria_1 = ? ";
	    
	    if (filterByCurrency) {
	        sql2 += " AND ACCT_CRNCY_CODE = ?";
	    }

	    String[] report_critarray2 = report_crit2.replace(" ", "").split(",");
	    for (String singlereport_crit : report_critarray2) {
	        Object[] args = filterByCurrency
	            ? new Object[] { report_date, rowid2, singlereport_crit.trim(), rowcurrency.trim() }
	            : new Object[] { report_date, rowid2, singlereport_crit.trim() };
	            
	        allData.addAll(jdbcTemplate.queryForList(sql2, args));
	    }

	    String tablename3 = "brf9_detailtable";
	    String rowid3 = "ROW106";
	    String report_crit3 = "ROW106G,ROW106H,ROW106I,ROW106J";

	    String sql3 = "SELECT CUST_ID, FORACID, ACCT_NAME, ACT_BALANCE_AMT_LC AS ACCT_BALANCE_LC, "
	            + "ROWIDTOCHAR(ROWID) AS RID, REPORT_DATE FROM " + tablename3
	            + " WHERE TO_CHAR(REPORT_DATE, 'DD-MM-YYYY') = ? AND REPORT_LABEL_1 = ? AND report_addl_criteria_1 = ? ";
	    
	    if (filterByCurrency) {
	        sql3 += " AND ACCT_CRNCY_CODE = ?";
	    }

	    String[] report_critarray3 = report_crit3.replace(" ", "").split(",");
	    for (String singlereport_crit : report_critarray3) {
	        Object[] args = filterByCurrency
	            ? new Object[] { report_date, rowid3, singlereport_crit.trim(), rowcurrency.trim() }
	            : new Object[] { report_date, rowid3, singlereport_crit.trim() };
	            
	        allData.addAll(jdbcTemplate.queryForList(sql3, args));
	    }


	    model.addAttribute("reportdetails", allData);
	    model.addAttribute("formmode", formmode);

	    return "RT/Liquidity_Risk_Dashboard_Template";
	}

	@RequestMapping(value = "LRDT_stableResourcesConvertedAed", method = RequestMethod.GET)
	public String Liquidity_Risk_Dashboard_Template_stableResourcesConvertedAed(
			@RequestParam(required = false) String report_date, @RequestParam(required = false) String formmode,
			@RequestParam(required = false) String rowcurrency, Model model) {

		List<Map<String, Object>> allData = new ArrayList<>();

		boolean filterByCurrency = rowcurrency != null && !"ALL".equalsIgnoreCase(rowcurrency.trim());

		String tablename1 = "brf2_detailtable";
		String rowid1 = "ROW151";

		String sql1 = "SELECT CUST_ID, FORACID, ACCT_NAME, ACT_BALANCE_AMT_LC AS ACCT_BALANCE_LC, "
				+ "ROWIDTOCHAR(ROWID) AS RID, REPORT_DATE FROM " + tablename1
				+ " WHERE TO_CHAR(REPORT_DATE, 'DD-MM-YYYY') = ? AND REPORT_LABEL_1 = ? ";

		if (filterByCurrency) {
			sql1 += " AND ACCT_CRNCY_CODE = ?";
		}

		String[] rowidarray1 = rowid1.replace(" ", "").split(",");
		for (String singlerowid : rowidarray1) {
			Object[] args = filterByCurrency ? new Object[] { report_date, singlerowid.trim(), rowcurrency.trim() }
					: new Object[] { report_date, singlerowid.trim() };

			allData.addAll(jdbcTemplate.queryForList(sql1, args));
		}

		String tablename2 = "BRF7_MAPPING_TABLE";
		String rowid2 = "ROW111";

		String sql2 = "SELECT CUST_ID, FORACID, ACCT_NAME, ACT_BALANCE_AMT_LC AS ACCT_BALANCE_LC, "
				+ "ROWIDTOCHAR(ROWID) AS RID, REPORT_DATE FROM " + tablename2
				+ " WHERE TO_CHAR(REPORT_DATE, 'DD-MM-YYYY') = ? AND REPORT_LABEL_1 = ? ";

		if (filterByCurrency) {
			sql2 += " AND ACCT_CRNCY_CODE = ?";
		}

		String[] rowidarray2 = rowid2.replace(" ", "").split(",");
		for (String singlerowid : rowidarray2) {
			Object[] args = filterByCurrency ? new Object[] { report_date, singlerowid.trim(), rowcurrency.trim() }
					: new Object[] { report_date, singlerowid.trim() };

			allData.addAll(jdbcTemplate.queryForList(sql2, args));
		}

		String tablename3 = "brf9_detailtable";
		String rowid3 = "ROW143";
		String report_crit3 = "ROW143H,ROW143I,ROW143J";

		String sql3 = "SELECT CUST_ID, FORACID, ACCT_NAME, ACT_BALANCE_AMT_LC AS ACCT_BALANCE_LC, "
				+ "ROWIDTOCHAR(ROWID) AS RID, REPORT_DATE FROM " + tablename3
				+ " WHERE TO_CHAR(REPORT_DATE, 'DD-MM-YYYY') = ? AND REPORT_LABEL_1 = ? AND report_addl_criteria_1 = ? ";

		if (filterByCurrency) {
			sql3 += " AND ACCT_CRNCY_CODE = ?";
		}

		String[] report_critarray3 = report_crit3.replace(" ", "").split(",");
		for (String singlereport_crit : report_critarray3) {
			Object[] args = filterByCurrency
					? new Object[] { report_date, rowid3, singlereport_crit.trim(), rowcurrency.trim() }
					: new Object[] { report_date, rowid3, singlereport_crit.trim() };

			allData.addAll(jdbcTemplate.queryForList(sql3, args));
		}

		rowid3 = "ROW149";
		report_crit3 = "ROW149H,ROW149I,ROW149J";

		report_critarray3 = report_crit3.replace(" ", "").split(",");
		for (String singlereport_crit : report_critarray3) {
			Object[] args = filterByCurrency
					? new Object[] { report_date, rowid3, singlereport_crit.trim(), rowcurrency.trim() }
					: new Object[] { report_date, rowid3, singlereport_crit.trim() };

			allData.addAll(jdbcTemplate.queryForList(sql3, args));
		}
		rowid3 = "ROW150";
		report_crit3 = "ROW150H";

		report_critarray3 = report_crit3.replace(" ", "").split(",");
		for (String singlereport_crit : report_critarray3) {
			Object[] args = filterByCurrency
					? new Object[] { report_date, rowid3, singlereport_crit.trim(), rowcurrency.trim() }
					: new Object[] { report_date, rowid3, singlereport_crit.trim() };

			allData.addAll(jdbcTemplate.queryForList(sql3, args));
		}

		rowid3 = "ROW151";
		report_crit3 = "ROW151H,ROW151I,ROW151J";

		report_critarray3 = report_crit3.replace(" ", "").split(",");
		for (String singlereport_crit : report_critarray3) {
			Object[] args = filterByCurrency
					? new Object[] { report_date, rowid3, singlereport_crit.trim(), rowcurrency.trim() }
					: new Object[] { report_date, rowid3, singlereport_crit.trim() };

			allData.addAll(jdbcTemplate.queryForList(sql3, args));
		}

		rowid3 = "ROW152";
		report_crit3 = "ROW152H,ROW152I,ROW152J";

		report_critarray3 = report_crit3.replace(" ", "").split(",");
		for (String singlereport_crit : report_critarray3) {
			Object[] args = filterByCurrency
					? new Object[] { report_date, rowid3, singlereport_crit.trim(), rowcurrency.trim() }
					: new Object[] { report_date, rowid3, singlereport_crit.trim() };

			allData.addAll(jdbcTemplate.queryForList(sql3, args));
		}

		String tablename4 = "brf9_laa_cash_flow";
		String rowid4 = "ROW131";

		String[] columns = { "SIX_MON_12_MON", "ZERO_7_DAYS", "EIGHT_14_DAYS", "FIFTEEN_DAYS_1_MON", "ONE_MON_3_MON",
				"THREE_MON_6_MON" };

		String[] rowidarray4 = rowid4.replace(" ", "").split(",");

		for (String column : columns) {

			String sql = "SELECT CUST_ID, ACCT_NUMBER AS FORACID, ACCT_NAME, " + column + " AS ACCT_BALANCE_LC, "
					+ "ROWIDTOCHAR(ROWID) AS RID, REPORT_DATE FROM " + tablename4
					+ " WHERE TO_CHAR(REPORT_DATE, 'DD-MM-YYYY') = ? AND REPORT_LABEL = ?";

			if (filterByCurrency) {
				sql += " AND ACCT_CRNCY_CODE = ?";
			}

			for (String singlerowid : rowidarray4) {

				Object[] args = filterByCurrency ? new Object[] { report_date, singlerowid.trim(), rowcurrency.trim() }
						: new Object[] { report_date, singlerowid.trim() };

				allData.addAll(jdbcTemplate.queryForList(sql, args));
			}
		}

		model.addAttribute("reportdetails", allData);
		model.addAttribute("formmode", formmode);

		return "RT/Liquidity_Risk_Dashboard_Template";
	}
	
	
	


	@RequestMapping(value = "Analytical_Pivot", method = { RequestMethod.GET, RequestMethod.POST })
	public String analyticalPivot(Model md, HttpServletRequest req) {
		String domainid = (String) req.getSession().getAttribute("DOMAINID");
		String userid = (String) req.getSession().getAttribute("USERID");
		String roleId = (String) req.getSession().getAttribute("ROLEID");
		String branchName = (String) req.getSession().getAttribute("BRANCHNAME");
		md.addAttribute("menu", "Analytical_Pivot");
		md.addAttribute("domainid", domainid);
		md.addAttribute("userid", userid);
		md.addAttribute("roleId", roleId);
		md.addAttribute("branchName", branchName);
		md.addAttribute("menuname", "Analytical Pivot");
		return "RT/Analytical_Pivot";
	}
	
	private static Date defaultReportDateTMinusOne() {
		return java.sql.Date.valueOf(LocalDate.now().minusDays(1));
	}

	@RequestMapping(value = "Data_inventory_dashboard", method = { RequestMethod.GET, RequestMethod.POST })
	public String dataInventoryDashboard(Model md, HttpServletRequest req) {
		md.addAttribute("menu", "Data_inventory_dashboard");
		md.addAttribute("menuname", "Data Control Center — Data Inventory");
		return "Data_inventory_dashboard";
	}

	@RequestMapping(value = "Report_control_center", method = { RequestMethod.GET, RequestMethod.POST })
	public String Report_control_center(
			@RequestParam(value = "reportDate", required = false) String reportDateStr,
			Model md,
			HttpServletRequest req) {

		String domainid = (String) req.getSession().getAttribute("DOMAINID");
		String userid = (String) req.getSession().getAttribute("USERID");
		String ROLEID = (String) req.getSession().getAttribute("ROLEID");
		String BRANCH_NAME = (String) req.getSession().getAttribute("BRANCHNAME");

		SimpleDateFormat dayFmt = new SimpleDateFormat("yyyy-MM-dd");
		Date reportDay;
		try {
			if (reportDateStr != null && !reportDateStr.trim().isEmpty()) {
				reportDay = dayFmt.parse(reportDateStr.trim());
			} else {
				reportDay = defaultReportDateTMinusOne();
			}
		} catch (ParseException e) {
			logger.warn("Report_control_center: invalid reportDate '{}', using T-1", reportDateStr);
			reportDay = defaultReportDateTMinusOne();
		}

		// Full list: TOTAL_STEPS from RT_REPORT_STEP; COMPLETED/FAILED from RT_REPORT_STEP_EXEC for reportDay; REPORT_STATUS derived.
		List<RT_Report_Master_Entity> Rpt_master_data = Rpt_Master_Repo.Get_Report_master(reportDay);

		md.addAttribute("Report_master_data", Rpt_master_data);
		md.addAttribute("selected_report_date", dayFmt.format(reportDay));
		md.addAttribute("menuname", "Report control Center");

		return "Report_control_center";
	}

	@RequestMapping(value = "Eab_acct_Excep_mnmt", method = { RequestMethod.GET, RequestMethod.POST })
	public String eabAcctExcepMnmt(@RequestParam(value = "reportDate", required = false) String reportDateStr, Model md,
			HttpServletRequest req) {
		String domainid = (String) req.getSession().getAttribute("DOMAINID");
		String userid = (String) req.getSession().getAttribute("USERID");
		String roleId = (String) req.getSession().getAttribute("ROLEID");
		String branchName = (String) req.getSession().getAttribute("BRANCHNAME");
		SimpleDateFormat dayFmt = new SimpleDateFormat("yyyy-MM-dd");
		Date reportDate;

		try {
			if (reportDateStr != null && !reportDateStr.trim().isEmpty()) {
				reportDate = dayFmt.parse(reportDateStr.trim());
			} else {
				reportDate = defaultReportDateTMinusOne();
			}
		} catch (Exception e) {
			logger.warn("Eab_acct_Excep_mnmt: invalid reportDate '{}', using T-1", reportDateStr);
			reportDate = defaultReportDateTMinusOne();
		}

		List<Eod_Acct_Bal_Excep_Table_Entity> list = eodAcctBalExcepTableRepo.findByReportDate(reportDate);
		md.addAttribute("menu", "Eab_acct_Excep_mnmt");
		md.addAttribute("domainid", domainid);
		md.addAttribute("userid", userid);
		md.addAttribute("roleId", roleId);
		md.addAttribute("branchName", branchName);
		md.addAttribute("selected_report_date", dayFmt.format(reportDate));
		md.addAttribute("records", list);
		md.addAttribute("menuname", "Eab Account Exception Mnmt");
		return "RT/Eab_acct_Excep_mnmt";
	}

	private static String trimToNull(String s) {
		if (s == null) {
			return null;
		}
		String t = s.trim();
		return t.isEmpty() ? null : t;
	}

	@PostMapping("Eab_acct_Excep_mnmt/save")
	@ResponseBody
	public ResponseEntity<String> saveEabAcctExcepMnmt(
			@RequestParam(value = "reportDate", required = false) String reportDateQueryParam,
			@RequestBody List<EodAcctBalExcepUpdateDto> updates) {
		try {
			if (updates == null || updates.isEmpty()) {
				return ResponseEntity.badRequest().body("No rows provided");
			}

			int updated = 0;
			for (EodAcctBalExcepUpdateDto row : updates) {
				String dateStr = trimToNull(row.getRowReportDate());
				if (dateStr == null) {
					dateStr = trimToNull(reportDateQueryParam);
				}
				if (dateStr == null) {
					logger.warn("EAB exception save: missing report date for acid={}", row.getAcid());
					continue;
				}
				String acid = trimToNull(row.getAcid());
				String tranId = trimToNull(row.getTranId());
				String partTranSrl = trimToNull(row.getPartTranSrlNum());
				if (acid == null || tranId == null || partTranSrl == null) {
					logger.warn("EAB exception save: missing key acid/tranId/partTranSrlNum");
					continue;
				}
				List<Eod_Acct_Bal_Excep_Table_Entity> matches = eodAcctBalExcepTableRepo.findByReportDateStrAndKeys(dateStr,
						acid, tranId, partTranSrl);
				if (matches.isEmpty()) {
					logger.warn(
							"EAB exception save: no row for reportDateStr={}, acid=[{}], tranId=[{}], partTranSrlNum=[{}]",
							dateStr, acid, tranId, partTranSrl);
					continue;
				}
				Eod_Acct_Bal_Excep_Table_Entity entity = matches.get(0);
				entity.setSchm_type(row.getSchmType() == null ? null : row.getSchmType().toUpperCase(Locale.ROOT));
				entity.setSchm_code(row.getSchmCode() == null ? null : row.getSchmCode().toUpperCase(Locale.ROOT));
				entity.setAcct_number(row.getAcctNumber());
				eodAcctBalExcepTableRepo.save(entity);
				updated++;
			}
			if (updated == 0) {
				return ResponseEntity.badRequest().body("No matching rows found for the given keys and report date");
			}
			return ResponseEntity.ok("Saved successfully (" + updated + " row(s))");
		} catch (Exception e) {
			logger.error("Failed to save EAB Account Exception updates", e);
			return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Failed to save data");
		}
	}
	
	@Autowired
	RT_MATRIX_MONITOR_BULK_RUN_GROUPS_REPO RT_MATRIX_MONITOR_BULK_RUN_GROUPS_REPO;
	
	@RequestMapping(value = "BulkRun", method = { RequestMethod.GET, RequestMethod.POST })
	public String bulk_run(Model md, HttpServletRequest req) {
		
		List<RT_Matrix_monitoring_entity> Matrixdata = RT_Matrix_monitoring_rep.Getcurrentdatematrixcal();
		md.addAttribute("dbRecords", Matrixdata);
		
		List<RT_MATRIX_MONITOR_BULK_RUN_GROUPS_ENTITY> groupRecords = RT_MATRIX_MONITOR_BULK_RUN_GROUPS_REPO.findAllActiveGroups();
        md.addAttribute("dbGroupRecords", groupRecords);
		
		return "BulkRun";
	}
	@PostMapping("/saveBulkGroup")
    @ResponseBody
    public ResponseEntity<String> saveBulkGroup(@RequestBody GroupSaveRequest request) {
        try {
            RT_MATRIX_MONITOR_BULK_RUN_GROUPS_REPO.softDeleteByGroupName(request.getGroupName());
            
            Long currentMaxId = RT_MATRIX_MONITOR_BULK_RUN_GROUPS_REPO.getMaxId();
            if(currentMaxId == null) currentMaxId = 0L;
            
            List<RT_MATRIX_MONITOR_BULK_RUN_GROUPS_ENTITY> recordsToSave = new ArrayList<>();
            
            if (request.getSnos() == null || request.getSnos().isEmpty()) {
                currentMaxId++; 
                recordsToSave.add(new RT_MATRIX_MONITOR_BULK_RUN_GROUPS_ENTITY(currentMaxId, request.getGroupName(), "EMPTY", "N"));
            } else {
                for (String sno : request.getSnos()) {
                    currentMaxId++; 
                    recordsToSave.add(new RT_MATRIX_MONITOR_BULK_RUN_GROUPS_ENTITY(currentMaxId, request.getGroupName(), sno, "N"));
                }
            }
            
            RT_MATRIX_MONITOR_BULK_RUN_GROUPS_REPO.saveAll(recordsToSave);
            return ResponseEntity.ok("{\"status\":\"success\"}");
        } catch (Exception e) {
            e.printStackTrace();
            return ResponseEntity.status(500).body("{\"status\":\"error\", \"message\":\"" + e.getMessage() + "\"}");
        }
    }

    @PostMapping("/deleteBulkGroup")
    @ResponseBody
    public ResponseEntity<String> deleteBulkGroup(@RequestParam String groupName) {
        try {
            RT_MATRIX_MONITOR_BULK_RUN_GROUPS_REPO.softDeleteByGroupName(groupName);
            return ResponseEntity.ok("{\"status\":\"success\"}");
        } catch (Exception e) {
            return ResponseEntity.status(500).body("{\"status\":\"error\", \"message\":\"" + e.getMessage() + "\"}");
        }
    }

    public static class GroupSaveRequest {
        private String groupName;
        private List<String> snos;
        
        public String getGroupName() { return groupName; }
        public void setGroupName(String groupName) { this.groupName = groupName; }
        public List<String> getSnos() { return snos; }
        public void setSnos(List<String> snos) { this.snos = snos; }
    }
}
