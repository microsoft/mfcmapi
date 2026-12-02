// Displays the rules table for a folder
#include <StdAfx.h>
#include <UI/Dialogs/ContentsTable/RulesDlg.h>
#include <UI/Controls/SortList/ContentsTableListCtrl.h>
#include <core/mapi/cache/mapiObjects.h>
#include <core/mapi/columnTags.h>
#include <UI/Controls/SortList/SingleMAPIPropListCtrl.h>
#include <UI/Dialogs/Editors/Editor.h>
#include <core/mapi/mapiFunctions.h>
#include <core/mapi/mapiRuleFunctions.h>
#include <core/mapi/mapiMemory.h>
#include <UI/addinui.h>
#include <core/utility/output.h>
#include <core/utility/strings.h>

namespace dialog
{
	static std::wstring CLASS = L"CRulesDlg";

#define RULE_INCLUDE_ID 0x00000001
#define RULE_INCLUDE_OTHER 0x00000002

	CRulesDlg::CRulesDlg(_In_ std::shared_ptr<cache::CMapiObjects> lpMapiObjects, _In_ LPEXCHANGEMODIFYTABLE lpExchTbl)
		: CContentsTableDlg(
			  lpMapiObjects,
			  IDS_RULESTABLE,
			  createDialogType::DO_NOT_CALL_CREATE_DIALOG,
			  nullptr,
			  nullptr,
			  &columns::sptRULECols.tags,
			  columns::RULEColumns,
			  IDR_MENU_RULES_POPUP,
			  MENU_CONTEXT_RULES_TABLE)
	{
		TRACE_CONSTRUCTOR(CLASS);
		m_lpExchTbl = lpExchTbl;
		if (m_lpExchTbl) m_lpExchTbl->AddRef();
		m_bIsAB = false;

		CContentsTableDlg::CreateDialogAndMenu(IDR_MENU_RULES);

		CRulesDlg::OnRefreshView();
	}

	CRulesDlg::~CRulesDlg()
	{
		TRACE_DESTRUCTOR(CLASS);

		if (m_lpExchTbl) m_lpExchTbl->Release();
	}

	BEGIN_MESSAGE_MAP(CRulesDlg, CContentsTableDlg)
	ON_COMMAND(ID_DELETESELECTEDITEM, OnDeleteSelectedItem)
	ON_COMMAND(ID_MODIFYSELECTEDITEM, OnModifySelectedItem)
	ON_COMMAND(ID_ENABLERULE, OnEnableRule)
	ON_COMMAND(ID_DISABLERULE, OnDisableRule)
	ON_COMMAND(ID_SETRULESEQUENCE, OnSetRuleSequence)
	ON_COMMAND(ID_CHECKRULESEQUENCES, OnCheckRuleSequences)
	END_MESSAGE_MAP()

	void CRulesDlg::OnInitMenu(_In_opt_ CMenu* pMenu)
	{
		if (pMenu)
		{
			if (m_lpContentsTableListCtrl)
			{
				const int iNumSel = m_lpContentsTableListCtrl->GetSelectedCount();
				pMenu->EnableMenuItem(ID_DELETESELECTEDITEM, DIMMSOK(iNumSel));
				pMenu->EnableMenuItem(ID_MODIFYSELECTEDITEM, DIMMSOK(iNumSel));
				pMenu->EnableMenuItem(ID_ENABLERULE, DIM(iNumSel == 1));
				pMenu->EnableMenuItem(ID_DISABLERULE, DIM(iNumSel == 1));
				pMenu->EnableMenuItem(ID_SETRULESEQUENCE, DIM(iNumSel == 1));
				pMenu->EnableMenuItem(ID_CHECKRULESEQUENCES, DIM(!m_lpContentsTableListCtrl->IsLoading()));
			}
		}

		CContentsTableDlg::OnInitMenu(pMenu);
	}

	// Clear the current list and get a new one with whatever code we've got in LoadMAPIPropList
	void CRulesDlg::OnRefreshView()
	{
		if (!m_lpExchTbl || !m_lpContentsTableListCtrl) return;

		if (m_lpContentsTableListCtrl->IsLoading()) m_lpContentsTableListCtrl->OnCancelTableLoad();
		output::DebugPrintEx(output::dbgLevel::Generic, CLASS, L"OnRefreshView", L"\n");

		if (m_lpExchTbl)
		{
			LPMAPITABLE lpMAPITable = nullptr;
			// Open a MAPI table on the Exchange table property. This table can be
			// read to determine what the Exchange table looks like.
			EC_MAPI_S(m_lpExchTbl->GetTable(0, &lpMAPITable));
			if (lpMAPITable)
			{
				m_lpContentsTableListCtrl->SetContentsTable(lpMAPITable, tableDisplayFlags::dfDeleted, NULL);

				lpMAPITable->Release();
			}
		}
	}

	void CRulesDlg::OnDeleteSelectedItem()
	{
		CWaitCursor Wait; // Change the mouse to an hourglass while we work.

		LPROWLIST lpSelectedItems = nullptr;

		EC_H_S(GetSelectedItems(RULE_INCLUDE_ID, ROW_REMOVE, &lpSelectedItems));
		if (lpSelectedItems)
		{
			const auto hRes = EC_MAPI(m_lpExchTbl->ModifyTable(0, lpSelectedItems));
			MAPIFreeBuffer(lpSelectedItems);
			if (hRes == S_OK) OnRefreshView();
		}
	}

	void CRulesDlg::OnModifySelectedItem()
	{
		CWaitCursor Wait; // Change the mouse to an hourglass while we work.

		LPROWLIST lpSelectedItems = nullptr;

		EC_H_S(GetSelectedItems(RULE_INCLUDE_ID | RULE_INCLUDE_OTHER, ROW_MODIFY, &lpSelectedItems));
		if (lpSelectedItems)
		{
			const auto hRes = EC_MAPI(m_lpExchTbl->ModifyTable(0, lpSelectedItems));
			MAPIFreeBuffer(lpSelectedItems);
			if (hRes == S_OK) OnRefreshView();
		}
	}

	void CRulesDlg::OnEnableRule() { WriteRuleState(true); }
	void CRulesDlg::OnDisableRule() { WriteRuleState(false); }

	_Check_return_ HRESULT CRulesDlg::ReadSelectedRuleId(_Out_ SPropValue& ruleId, _Out_ SRow& selectedRow) const
	{
		if (!m_lpContentsTableListCtrl || m_lpContentsTableListCtrl->GetSelectedCount() != 1)
			return MAPI_E_INVALID_PARAMETER;

		const auto item = m_lpContentsTableListCtrl->GetNextItem(-1, LVNI_SELECTED);
		const auto data = item >= 0 ? m_lpContentsTableListCtrl->GetSortListData(item) : nullptr;
		if (!data) return MAPI_E_NOT_FOUND;

		const auto row = data->getRow();
		if (!row.lpProps) return MAPI_E_NOT_FOUND;

		auto selectedId = mapi::FindProp(row.lpProps, row.cValues, PR_RULE_ID);
		if (!selectedId) selectedId = mapi::FindProp(row.lpProps, row.cValues, CHANGE_PROP_TYPE(PR_RULE_ID, PT_ERROR));
		if (!selectedId || selectedId->ulPropTag != PR_RULE_ID)
		{
			return selectedId && PROP_TYPE(selectedId->ulPropTag) == PT_ERROR && FAILED(selectedId->Value.err)
					   ? selectedId->Value.err
					   : MAPI_E_NOT_FOUND;
		}

		ruleId = *selectedId;
		selectedRow = row;
		return S_OK;
	}

	void CRulesDlg::WriteRuleState(bool enable)
	{
		SPropValue ruleId = {};
		SRow row = {};
		auto hRes = EC_H(ReadSelectedRuleId(ruleId, row));
		if (FAILED(hRes)) return;

		ULONG state = 0;
		hRes = EC_H(mapi::ReadRuleLong(row, PR_RULE_STATE, state));
		if (FAILED(hRes)) return;

		// https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxorule/c7f9ba37-e0b7-4782-a80b-719832ca9608
		const auto newState = enable ? state | ST_ENABLED : state & ~ST_ENABLED;
		hRes = EC_H(mapi::WriteRuleLong(m_lpExchTbl, ruleId.Value.li.QuadPart, PR_RULE_STATE, newState));
		if (SUCCEEDED(hRes)) OnRefreshView();
	}

	void CRulesDlg::OnSetRuleSequence()
	{
		SPropValue ruleId = {};
		SRow row = {};
		auto hRes = EC_H(ReadSelectedRuleId(ruleId, row));
		if (FAILED(hRes)) return;

		ULONG sequence = 0;
		hRes = EC_H(mapi::ReadRuleLong(row, PR_RULE_SEQUENCE, sequence));
		if (FAILED(hRes)) return;

		editor::CEditor input(
			this, IDS_RULESEQUENCE, IDS_RULESEQUENCEPROMPT, CEDITOR_BUTTON_OK | CEDITOR_BUTTON_CANCEL);
		input.AddPane(viewpane::TextPane::CreateSingleLinePane(0, IDS_RULESEQUENCEVALUE, false));
		input.SetHex(0, sequence);
		if (!input.DisplayDialog()) return;

		ULONG newSequence = 0;
		if (!input.TryReadHex(0, newSequence))
		{
			EC_H_S(MAPI_E_INVALID_PARAMETER);
			return;
		}

		// https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxorule/0f04b9ec-59ad-431d-820f-d4be9bff0cc8
		hRes = EC_H(mapi::WriteRuleLong(m_lpExchTbl, ruleId.Value.li.QuadPart, PR_RULE_SEQUENCE, newSequence));
		if (SUCCEEDED(hRes)) OnRefreshView();
	}

	void CRulesDlg::OnCheckRuleSequences()
	{
		if (!m_lpContentsTableListCtrl || m_lpContentsTableListCtrl->IsLoading())
		{
			EC_H_S(MAPI_E_BUSY);
			return;
		}

		std::vector<SRow> rows;
		const auto count = m_lpContentsTableListCtrl->GetItemCount();
		rows.reserve(count);
		for (int item = 0; item < count; ++item)
		{
			const auto data = m_lpContentsTableListCtrl->GetSortListData(item);
			if (!data)
			{
				EC_H_S(MAPI_E_NOT_FOUND);
				return;
			}

			rows.push_back(data->getRow());
		}

		std::vector<std::pair<ULONG, ULONG>> duplicates;
		ULONG missing = 0;
		const auto hRes = EC_H(mapi::FindDuplicateRuleSequences(rows, duplicates, missing));
		if (FAILED(hRes)) return;

		auto details = strings::formatmessage(
			strings::loadstring(IDS_RULESEQUENCECHECKSUMMARY).c_str(),
			static_cast<ULONG>(count),
			missing,
			static_cast<ULONG>(duplicates.size()));
		for (const auto& [sequence, occurrences] : duplicates)
		{
			details +=
				strings::formatmessage(strings::loadstring(IDS_RULESEQUENCECHECKITEM).c_str(), sequence, occurrences);
		}

		editor::CEditor report(this, IDS_RULESEQUENCECHECK, IDS_RULESEQUENCECHECKPROMPT, CEDITOR_BUTTON_OK);
		report.SetPromptPostFix(details);
		if (!report.DisplayDialog()) return;
	}

	_Check_return_ HRESULT
	CRulesDlg::GetSelectedItems(ULONG ulFlags, ULONG ulRowFlags, _In_ LPROWLIST* lppRowList) const
	{
		if (!lppRowList || !m_lpContentsTableListCtrl) return MAPI_E_INVALID_PARAMETER;
		*lppRowList = nullptr;
		const int iNumItems = m_lpContentsTableListCtrl->GetSelectedCount();

		if (!iNumItems) return S_OK;
		if (iNumItems > MAXNewROWLIST) return MAPI_E_INVALID_PARAMETER;

		auto hRes = S_OK;
		auto lpTempList = mapi::allocate<LPROWLIST>(CbNewROWLIST(iNumItems));
		if (lpTempList)
		{
			lpTempList->cEntries = iNumItems;
			auto iSelectedItem = -1;

			for (auto iArrayPos = 0; iArrayPos < iNumItems; iArrayPos++)
			{
				iSelectedItem = m_lpContentsTableListCtrl->GetNextItem(iSelectedItem, LVNI_SELECTED);
				if (-1 != iSelectedItem)
				{
					const auto lpData = m_lpContentsTableListCtrl->GetSortListData(iSelectedItem);
					if (lpData)
					{
						hRes = mapi::CopyRuleRow(
							lpData->getRow(),
							ulRowFlags,
							ulFlags & RULE_INCLUDE_OTHER,
							lpTempList,
							lpTempList->aEntries[iArrayPos]);
					}
					else
					{
						hRes = MAPI_E_NOT_FOUND;
					}
				}
				else
				{
					hRes = MAPI_E_NOT_FOUND;
				}

				if (FAILED(hRes)) break;
			}
		}
		else
		{
			return MAPI_E_NOT_ENOUGH_MEMORY;
		}

		if (FAILED(hRes))
		{
			MAPIFreeBuffer(lpTempList);
			return hRes;
		}

		*lppRowList = lpTempList;
		return hRes;
	}

	void CRulesDlg::HandleAddInMenuSingle(
		_In_ LPADDINMENUPARAMS lpParams,
		_In_ LPMAPIPROP /*lpMAPIProp*/,
		_In_ LPMAPICONTAINER /*lpContainer*/)
	{
		if (lpParams)
		{
			lpParams->lpExchTbl = m_lpExchTbl;
		}

		ui::addinui::InvokeAddInMenu(lpParams);
	}
} // namespace dialog
