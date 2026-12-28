#include <StdAfx.h>
#include <UnitTest/UnitTest.h>
#include <UI/Controls/SortList/TableLoad.h>
#include <UI/Controls/SortList/SortListCtrl.h>
#include <UI/UIFunctions.h>
#include <core/utility/error.h>
#include <CommCtrl.h>

namespace ui
{
	HFONT GetUIFont() noexcept
	{
		Assert::IsTrue(false, L"List helper test attempted to access the application font.");
		return nullptr;
	}

	HBRUSH GetSysBrush(uiColor) noexcept
	{
		Assert::IsTrue(false, L"List helper test attempted to access an application brush.");
		return nullptr;
	}

	COLORREF MyGetSysColor(uiColor) noexcept
	{
		Assert::IsTrue(false, L"List helper test attempted to access an application color.");
		return CLR_INVALID;
	}

	void DrawUITextW(HDC, const std::wstring&, COLORREF, const RECT&, bool, UINT)
	{
		Assert::IsTrue(false, L"List helper test attempted to draw application text.");
	}

	void DrawTrackingBar(HWND, HWND, int, int, bool) noexcept
	{
		Assert::IsTrue(false, L"List helper test attempted to draw a tracking bar.");
	}

	SCALE GetDPIScale() noexcept
	{
		Assert::IsTrue(false, L"List helper test attempted to access application DPI.");
		return {};
	}

	void PaintScrollCorner(HWND) noexcept
	{
		Assert::IsTrue(false, L"List helper test attempted to paint a scroll corner.");
	}

	HIMAGELIST CreateThemedImageList(HBITMAP, int, const SIZE&)
	{
		Assert::IsTrue(false, L"List helper test attempted to create application images.");
		return nullptr;
	}

	void ApplyTheme(HWND) noexcept
	{
		Assert::IsTrue(false, L"List helper test attempted to apply an application theme.");
	}

	void CustomDrawHeader(NMHDR*, LRESULT*) { Assert::IsTrue(false, L"List helper test attempted to draw a header."); }
} // namespace ui

namespace sortlisttest
{
	LRESULT CALLBACK FailInsert(HWND window, UINT message, WPARAM wParam, LPARAM lParam, UINT_PTR, DWORD_PTR)
	{
		if (message == LVM_INSERTITEMW) return -1;
		return DefSubclassProc(window, message, wParam, lParam);
	}

	LRESULT CALLBACK CountTooltipPops(HWND window, UINT message, WPARAM wParam, LPARAM lParam, UINT_PTR, DWORD_PTR data)
	{
		if (message == TTM_POP) ++*reinterpret_cast<int*>(data);
		return DefSubclassProc(window, message, wParam, lParam);
	}

	TEST_CLASS(sortlisttest)
	{
	public:
		static const bool dummy_var = true;
		TEST_CLASS_INITIALIZE(initialize) { unittest::init(); }

		TEST_METHOD(ListTooltipIsDismissedOnlyWhenTheHoveredCellChanges)
		{
			INITCOMMONCONTROLSEX commonControls{sizeof(commonControls), ICC_LISTVIEW_CLASSES};
			Assert::AreEqual(S_OK, WC_BOOL(InitCommonControlsEx(&commonControls)));
			const auto instance = WC_D(HMODULE, GetModuleHandleW(nullptr));
			Assert::IsNotNull(instance);
			const auto list = WC_D(
				HWND,
				CreateWindowExW(
					0, WC_LISTVIEWW, L"", WS_POPUP | LVS_REPORT, 0, 0, 100, 100, nullptr, nullptr, instance, nullptr));
			Assert::IsNotNull(list);
			auto pops = 0;
			struct Cleanup
			{
				HWND list;
				HWND tooltip{};
				~Cleanup()
				{
					if (tooltip) WC_BOOL_S(RemoveWindowSubclass(tooltip, CountTooltipPops, 1));
					WC_B_S(DestroyWindow(list));
				}
			} cleanup{list};

			const auto tooltip = ListView_GetToolTips(list);
			Assert::IsNotNull(tooltip);
			Assert::AreEqual(
				S_OK, WC_BOOL(SetWindowSubclass(tooltip, CountTooltipPops, 1, reinterpret_cast<DWORD_PTR>(&pops))));
			cleanup.tooltip = tooltip;
			controls::sortlistctrl::DismissStaleListTooltip(list, 1, 0, 1, 0);
			Assert::AreEqual(0, pops);
			controls::sortlistctrl::DismissStaleListTooltip(list, 1, 0, 1, 1);
			controls::sortlistctrl::DismissStaleListTooltip(list, 1, 1, 2, 1);
			controls::sortlistctrl::DismissStaleListTooltip(list, 2, 1, -1, -1);
			Assert::AreEqual(3, pops);

			auto column = LVCOLUMNW{};
			column.mask = LVCF_WIDTH;
			column.cx = 100;
			Assert::AreEqual(0, ListView_InsertColumn(list, 0, &column));
			auto item = LVITEMW{};
			item.mask = LVIF_TEXT;
			item.pszText = const_cast<LPWSTR>(L"synthetic");
			Assert::AreEqual(0, ListView_InsertItem(list, &item));
			auto row = RECT{};
			Assert::AreEqual(S_OK, WC_BOOL(ListView_GetItemRect(list, 0, &row, LVIR_BOUNDS)));
			Assert::IsTrue(row.bottom > row.top);
			pops = 0;
			Assert::IsFalse(controls::sortlistctrl::DismissListTooltipOutsideRow(list, -1, POINT{0, row.top - 1}));
			Assert::IsFalse(controls::sortlistctrl::DismissListTooltipOutsideRow(list, 0, POINT{0, row.top}));
			Assert::IsFalse(controls::sortlistctrl::DismissListTooltipOutsideRow(list, 0, POINT{0, row.bottom - 1}));
			Assert::AreEqual(0, pops);
			Assert::IsTrue(controls::sortlistctrl::DismissListTooltipOutsideRow(list, 0, POINT{0, row.top - 1}));
			Assert::IsTrue(controls::sortlistctrl::DismissListTooltipOutsideRow(list, 0, POINT{0, row.bottom}));
			Assert::AreEqual(2, pops);
			Assert::AreEqual(S_OK, WC_BOOL(RemoveWindowSubclass(tooltip, CountTooltipPops, 1)));
			cleanup.tooltip = nullptr;
		}

		TEST_METHOD(LongListTextRetainsItsVisiblePrefix)
		{
			const auto dc = WC_D(HDC, CreateCompatibleDC(nullptr));
			Assert::IsNotNull(dc);
			struct Cleanup
			{
				HDC dc;
				HBITMAP bitmap{};
				HGDIOBJ oldBitmap{};
				~Cleanup()
				{
					if (oldBitmap) WC_D_S(SelectObject(dc, oldBitmap));
					if (bitmap) WC_BOOL_S(DeleteObject(bitmap));
					WC_BOOL_S(DeleteDC(dc));
				}
			} cleanup{dc};
			cleanup.bitmap = WC_D(HBITMAP, CreateBitmap(160, 30, 1, 32, nullptr));
			Assert::IsNotNull(cleanup.bitmap);
			cleanup.oldBitmap = WC_D(HGDIOBJ, SelectObject(dc, cleanup.bitmap));
			Assert::IsNotNull(cleanup.oldBitmap);

			auto visible = std::wstring_view{};
			const auto shortText = std::wstring{L"short"};
			Assert::IsTrue(controls::sortlistctrl::GetVisibleListText(dc, shortText, 500, visible));
			Assert::IsTrue(visible == shortText);

			const auto longText = std::wstring{L"cb: 64000 lpb: "} + std::wstring(128000, L'A');
			Assert::IsTrue(controls::sortlistctrl::GetVisibleListText(dc, longText, 160, visible));
			Assert::IsTrue(visible.starts_with(L"cb: 64000 lpb: "));
			Assert::IsTrue(visible.size() < longText.size());

			Assert::AreEqual(S_OK, WC_BOOL(PatBlt(dc, 0, 0, 160, 30, WHITENESS)));
			Assert::AreEqual(S_OK, WC_H(SetTextColor(dc, RGB(0, 0, 0)) == CLR_INVALID ? E_FAIL : S_OK));
			Assert::AreNotEqual(0, WC_D(int, SetBkMode(dc, TRANSPARENT)));
			auto bounds = RECT{0, 0, 160, 30};
			Assert::AreNotEqual(
				0,
				WC_D(
					int,
					DrawTextW(
						dc,
						visible.data(),
						static_cast<int>(visible.size()),
						&bounds,
						DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX)));
			auto painted = false;
			for (auto y = 0; y < 30 && !painted; ++y)
			{
				for (auto x = 0; x < 160; ++x)
				{
					const auto pixel = GetPixel(dc, x, y);
					Assert::AreEqual(S_OK, WC_H(pixel == CLR_INVALID ? E_FAIL : S_OK));
					if (pixel != RGB(255, 255, 255))
					{
						painted = true;
						break;
					}
				}
			}

			Assert::IsTrue(painted);
		}

		TEST_METHOD(InsertionFailureDoesNotReturnItemData)
		{
			INITCOMMONCONTROLSEX commonControls{sizeof(commonControls), ICC_LISTVIEW_CLASSES};
			Assert::AreEqual(S_OK, WC_H(InitCommonControlsEx(&commonControls) ? S_OK : E_FAIL));
			const auto instance = WC_D(HMODULE, GetModuleHandleW(nullptr));
			Assert::IsNotNull(instance);
			const auto window = WC_D(
				HWND,
				CreateWindowExW(
					0, WC_LISTVIEWW, L"", WS_POPUP | LVS_REPORT, 0, 0, 100, 100, nullptr, nullptr, instance, nullptr));
			Assert::IsNotNull(window);
			struct Cleanup
			{
				HWND window;
				~Cleanup() { WC_B_S(DestroyWindow(window)); }
			} cleanup{window};
			Assert::AreEqual(S_OK, WC_H(SetWindowSubclass(window, FailInsert, 1, 0) ? S_OK : E_FAIL));
			Assert::IsNull(controls::sortlistctrl::InsertSortListRow(window, 0, L"failed", 0, 0));
			Assert::AreEqual(0, ListView_GetItemCount(window));
			Assert::AreEqual(S_OK, WC_H(RemoveWindowSubclass(window, FailInsert, 1) ? S_OK : E_FAIL));

			auto data = std::unique_ptr<sortlistdata::sortListData>(
				controls::sortlistctrl::InsertSortListRow(window, 0, L"success", 0, 0));
			Assert::IsNotNull(data.get());
			Assert::AreEqual(1, ListView_GetItemCount(window));
			LVITEMW item{};
			item.mask = LVIF_PARAM;
			item.iItem = 0;
			Assert::AreEqual(S_OK, WC_H(ListView_GetItem(window, &item) ? S_OK : E_FAIL));
			Assert::IsTrue(item.lParam == reinterpret_cast<LPARAM>(data.get()));
			Assert::AreEqual(S_OK, WC_H(ListView_DeleteItem(window, 0) ? S_OK : E_FAIL));
		}
	};
} // namespace sortlisttest
