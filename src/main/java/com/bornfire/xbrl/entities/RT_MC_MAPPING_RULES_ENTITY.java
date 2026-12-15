package com.bornfire.xbrl.entities;

import java.io.Serializable;
import java.util.Date;
import javax.persistence.Column;
import javax.persistence.Entity;
import javax.persistence.Id;
import javax.persistence.Table;
import javax.persistence.Temporal;
import javax.persistence.TemporalType;

@Entity
@Table(name = "RT_MC_MAPPING_RULES")
public class RT_MC_MAPPING_RULES_ENTITY implements Serializable {
	private static final long serialVersionUID = 1L;

	@Id
	@Column(name = "RULE_ID", length = 50)
	private String ruleId;

	@Column(name = "TARGET_FORM_MODE", length = 50, nullable = false)
	private String targetFormMode;

	@Column(name = "TARGET_CELL", length = 100, nullable = false)
	private String targetCell;

	@Column(name = "FORMULA_EXPR", length = 500, nullable = false)
	private String formulaExpr;

	@Column(name = "IS_PERCENTAGE", length = 1)
	private String isPercentage;

	@Column(name = "ROUND_SCALE")
	private Integer roundScale;

	@Column(name = "EXEC_ORDER")
	private Integer execOrder;

	@Column(name = "ACTIVE_FLG", length = 1)
	private String activeFlg;

	@Column(name = "RULE_NAME", length = 120)
	private String ruleName;

	@Column(name = "RULE_DESC", length = 300)
	private String ruleDesc;

	@Column(name = "CREATED_BY", length = 50)
	private String createdBy;

	@Temporal(TemporalType.TIMESTAMP)
	@Column(name = "CREATED_TIME")
	private Date createdTime;

	@Column(name = "UPDATED_BY", length = 50)
	private String updatedBy;

	@Temporal(TemporalType.TIMESTAMP)
	@Column(name = "UPDATED_TIME")
	private Date updatedTime;

	public RT_MC_MAPPING_RULES_ENTITY() {
		super();
	}

	public String getRuleId() {
		return ruleId;
	}

	public void setRuleId(String ruleId) {
		this.ruleId = ruleId;
	}

	public String getTargetFormMode() {
		return targetFormMode;
	}

	public void setTargetFormMode(String targetFormMode) {
		this.targetFormMode = targetFormMode;
	}

	public String getTargetCell() {
		return targetCell;
	}

	public void setTargetCell(String targetCell) {
		this.targetCell = targetCell;
	}

	public String getFormulaExpr() {
		return formulaExpr;
	}

	public void setFormulaExpr(String formulaExpr) {
		this.formulaExpr = formulaExpr;
	}

	public String getIsPercentage() {
		return isPercentage;
	}

	public void setIsPercentage(String isPercentage) {
		this.isPercentage = isPercentage;
	}

	public Integer getRoundScale() {
		return roundScale;
	}

	public void setRoundScale(Integer roundScale) {
		this.roundScale = roundScale;
	}

	public Integer getExecOrder() {
		return execOrder;
	}

	public void setExecOrder(Integer execOrder) {
		this.execOrder = execOrder;
	}

	public String getActiveFlg() {
		return activeFlg;
	}

	public void setActiveFlg(String activeFlg) {
		this.activeFlg = activeFlg;
	}

	public String getRuleName() {
		return ruleName;
	}

	public void setRuleName(String ruleName) {
		this.ruleName = ruleName;
	}

	public String getRuleDesc() {
		return ruleDesc;
	}

	public void setRuleDesc(String ruleDesc) {
		this.ruleDesc = ruleDesc;
	}

	public String getCreatedBy() {
		return createdBy;
	}

	public void setCreatedBy(String createdBy) {
		this.createdBy = createdBy;
	}

	public Date getCreatedTime() {
		return createdTime;
	}

	public void setCreatedTime(Date createdTime) {
		this.createdTime = createdTime;
	}

	public String getUpdatedBy() {
		return updatedBy;
	}

	public void setUpdatedBy(String updatedBy) {
		this.updatedBy = updatedBy;
	}

	public Date getUpdatedTime() {
		return updatedTime;
	}

	public void setUpdatedTime(Date updatedTime) {
		this.updatedTime = updatedTime;
	}
}
