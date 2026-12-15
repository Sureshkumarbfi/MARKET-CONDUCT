package com.bornfire.xbrl.entities;

import java.util.List;
import org.springframework.data.jpa.repository.JpaRepository;
import org.springframework.stereotype.Repository;

@Repository
public interface RT_MC_MAPPING_RULES_REPO extends JpaRepository<RT_MC_MAPPING_RULES_ENTITY, String> {

	List<RT_MC_MAPPING_RULES_ENTITY> findByActiveFlgOrderByExecOrderAsc(String activeFlg);

	List<RT_MC_MAPPING_RULES_ENTITY> findByTargetFormModeAndActiveFlgOrderByExecOrderAsc(String targetFormMode,
			String activeFlg);

	List<RT_MC_MAPPING_RULES_ENTITY> findAllByOrderByExecOrderAscRuleIdAsc();

	List<RT_MC_MAPPING_RULES_ENTITY> findByTargetFormModeIgnoreCaseAndTargetCellIgnoreCaseAndActiveFlg(
			String targetFormMode, String targetCell, String activeFlg);
}
