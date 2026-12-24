#!/bin/sh
# 측정용 공공 문서를 rhwp 저장소에서 내려받는다. 이용 조건이 분명하지 않으니 이 저장소에 커밋하지 말 것.
# sh scripts/measure/get-docs.sh <저장소 밖 폴더>
mkdir -p "$1" && cd "$1" || exit 1
base=https://raw.githubusercontent.com/edwardkim/rhwp/HEAD/mydocs/pr/assets
while read -r n p; do curl -sfL --max-time 60 -o "$n" "$base/$p" && echo "$n" || echo "FAIL $n"; done <<'L'
plan.hwpx government-plans/rda-2025-work-plan/rda-2025-work-plan.hwpx
press.hwpx issue7445/press_release_split_cell_nested_table.hwpx
rules.hwpx issue7445/3249937_asset_management_rules.hwpx
decree.hwpx issue7445/78494-virtual-convergence-industry-decree.hwpx
reg.hwpx issue7445/80250_regulatory_analysis.hwpx
recommend.hwp issue7445/30269_reform_recommendation.hwp
chem.hwp issue7445/1480000-201900042-chemical-labeling-standards.hwp
policy.hwp issue7922/trailing-tab-regressions-20261015/1192000-202100017-policy-research-report.hwp
deleg.hwp issue7700/delegation-rules/10857_delegation_rules.hwp
elec.hwp issue7445/70833-electrical-safety-rule-regulatory-analysis.hwp
L
