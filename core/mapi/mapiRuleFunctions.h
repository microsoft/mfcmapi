// MAPI rule functions
#pragma once

namespace mapi
{
	_Check_return_ HRESULT
	CopyFolderRules(_In_ LPMAPIFOLDER lpSrcFolder, _In_ LPMAPIFOLDER lpDestFolder, bool bReplace);
	struct RuleReportValue
	{
		HRESULT status{MAPI_E_NOT_FOUND};
		std::wstring raw;
		std::wstring decoded;
	};

	struct RuleReportRow
	{
		RuleReportValue id;
		RuleReportValue name;
		RuleReportValue provider;
		RuleReportValue sequence;
		RuleReportValue state;
	};

	_Check_return_ RuleReportRow DescribeRuleReportRow(const SRow& row);
	_Check_return_ HRESULT ReadRuleReportRows(_In_ LPMAPITABLE table, _Out_ std::vector<RuleReportRow>& rows);
	_Check_return_ LPSRestriction CreateExtendedRuleRestriction();
	_Check_return_ HRESULT
	CopyRuleRow(const SRow& row, ULONG rowFlags, bool includeOther, _In_ const void* parent, _Out_ ROWENTRY& entry);
	_Check_return_ HRESULT ReadRuleLong(const SRow& row, ULONG tag, _Out_ ULONG& value);
	_Check_return_ HRESULT WriteRuleLong(_In_ LPEXCHANGEMODIFYTABLE table, LONGLONG ruleId, ULONG tag, ULONG newValue);
	_Check_return_ HRESULT FindDuplicateRuleSequences(
		const std::vector<SRow>& rows,
		_Out_ std::vector<std::pair<ULONG, ULONG>>& duplicates,
		_Out_ ULONG& missing);
} // namespace mapi
