#include <UnitTest/stdafx.h>
#include <UnitTest/UnitTest.h>
#include <core/utility/strings.h>
#include <core/utility/memory.h>

using namespace Microsoft::VisualStudio::CppUnitTestFramework;

namespace stringtest
{
	TEST_CLASS(stringtest)
	{
	public:
		TEST_CLASS_INITIALIZE(initialize) { unittest::init(); }

		TEST_METHOD(Test_formatmessagesys)
		{
			Assert::AreEqual(
				std::wstring(L"No service is operating at the destination network endpoint on the remote system.\r\n"),
				strings::formatmessagesys(1234));

			Assert::AreEqual(std::wstring(L"The operation completed successfully.\r\n"), strings::formatmessagesys(0));

			Assert::AreEqual(std::wstring(L""), strings::formatmessagesys(0xFFFFFFFF));
		}

		TEST_METHOD(Test_loadstring)
		{
			// A resource which does not exist
			Assert::AreEqual(std::wstring(L""), strings::loadstring(1234));

			// A resource which does exist
			Assert::AreEqual(std::wstring(L"Flags: "), strings::loadstring(IDS_FLAGS_PREFIX));
			Assert::AreEqual(std::wstring(L"hh':'mm':'ss'.%1!03d!' tt"), strings::loadstring(IDS_FILETIMEFORMAT));
			Assert::AreEqual(std::wstring(L"HH':'mm':'ss'.%1!03d!'"), strings::loadstring(IDS_FILETIMEFORMAT24));
		}

		TEST_METHOD(Test_format)
		{
			// Since format is a passthrough to formatV, this will also cover formatV
			Assert::AreEqual(std::wstring(L"Hello"), strings::format(L"Hello"));
			Assert::AreEqual(std::wstring(L"Hello world"), strings::format(L"Hello %hs", "world"));
			Assert::AreEqual(std::wstring(L""), strings::format(L"", 1, 2));
		}

		TEST_METHOD(Test_formatmessage)
		{
			// Also tests formatmessageV
			Assert::AreEqual(std::wstring(L"Hello world"), strings::formatmessage(L"%1!hs! %2", "Hello", L"world"));
			Assert::AreEqual(std::wstring(L""), strings::formatmessage(L"", 1, 2));
			Assert::AreEqual(std::wstring(L"test"), strings::formatmessage(IDS_TITLEBARPLAIN, L"test"));
		}

		TEST_METHOD(Test_stringConverters)
		{
			Assert::AreEqual(
				std::basic_string<TCHAR>(_T("Hello World")), strings::wstringTotstring(std::wstring(L"Hello World")));
			Assert::AreEqual(std::basic_string<TCHAR>(_T("testü")), strings::wstringTotstring(std::wstring(L"testü")));

			Assert::AreEqual(std::wstring(L""), strings::LPCTSTRToWstring(nullptr));
			Assert::AreEqual(std::wstring(L"Hello World"), strings::LPCTSTRToWstring(_T("Hello World")));
			Assert::AreEqual(std::wstring(L"testü"), strings::LPCTSTRToWstring(_T("testü")));

			Assert::AreEqual(std::wstring(L""), strings::LPCSTRToWstring(nullptr));
			Assert::AreEqual(std::wstring(L"Hello World"), strings::LPCSTRToWstring("Hello World"));
			Assert::AreEqual(std::wstring(L"testü"), strings::LPCSTRToWstring("testü"));

			Assert::AreEqual(std::wstring(L"hello world"), strings::wstringToLower(std::wstring(L"Hello World")));
			Assert::AreEqual(std::wstring(L"testü"), strings::wstringToLower(std::wstring(L"TESTü")));

			Assert::AreEqual(L"test", strings::wstringToLPCWSTR(L"test"));
			Assert::AreEqual(L"testü", strings::wstringToLPCWSTR(L"testü"));
			Assert::AreEqual(L"", strings::wstringToLPCWSTR(L""));

			Assert::AreEqual(std::wstring(L"test"), strings::stringTowstring(std::string("test")));
			Assert::AreEqual(std::wstring(L"test"), strings::stringTowstring("test"));
			Assert::AreEqual(std::wstring(L"test\r\nstring"), strings::stringTowstring(std::string("test\r\nstring")));
			Assert::AreEqual(std::wstring(L"abcÿþðdef"), strings::stringTowstring(std::string("abcÿþðdef")));
			Assert::AreEqual(std::wstring(L"te\0st"), strings::stringTowstring(std::string("te\0st")));
			Assert::AreEqual(std::wstring(L""), strings::stringTowstring(""));
			Assert::AreEqual(
				std::wstring(L"abc\xDC\xA7\x40\xC8\xC0\x42"), strings::stringTowstring("abc\xDC\xA7\x40\xC8\xC0\x42"));

			Assert::AreEqual(std::string("test"), strings::wstringTostring(std::wstring(L"test")));
			Assert::AreEqual(std::string("test"), strings::wstringTostring(L"test"));
			Assert::AreEqual(std::string("test\r\nstring"), strings::wstringTostring(std::wstring(L"test\r\nstring")));
			Assert::AreEqual(std::string("abcÿþðdef"), strings::wstringTostring(std::wstring(L"abcÿþðdef")));
			Assert::AreEqual(std::string("te\0st"), strings::wstringTostring(std::wstring(L"te\0st")));
			Assert::AreEqual(std::string(""), strings::wstringTostring(L""));
			Assert::AreEqual(
				std::string("abc\xDC\xA7\x40\xC8\xC0\x42"), strings::wstringTostring(L"abc\xDC\xA7\x40\xC8\xC0\x42"));
		}

		TEST_METHOD(Test_wstringToUlong)
		{
			Assert::AreEqual(ULONG{0}, strings::wstringToUlong(L"", 10));
			Assert::AreEqual(ULONG{1234}, strings::wstringToUlong(L"1234", 10));
			Assert::AreEqual(ULONG{1234}, strings::wstringToUlong(std::wstring(L"1234"), 10));
			Assert::AreEqual(ULONG{1234}, strings::wstringToUlong(L"1234test", 10, false));
			Assert::AreEqual(ULONG{0}, strings::wstringToUlong(L"1234test", 10));
			Assert::AreEqual(ULONG{0}, strings::wstringToUlong(L"1234test", 10, true));
			Assert::AreEqual(ULONG{4660}, strings::wstringToUlong(L"1234", 16));
			Assert::AreEqual(ULONG{4660}, strings::wstringToUlong(L"0x1234", 16));
			Assert::AreEqual(ULONG{0}, strings::wstringToUlong(L"x1234", 16));
			Assert::AreEqual(ULONG{42}, strings::wstringToUlong(L"101010", 2));
			Assert::AreEqual(ULONG{42}, strings::wstringToUlong(L"1010102", 2, false));

			Assert::AreEqual(ULONG_MAX, strings::wstringToUlong(L"-1", 10));
			Assert::AreEqual(ULONG_MAX - 1, strings::wstringToUlong(L"-2", 10));
			Assert::AreEqual(ULONG_MAX - 1, strings::wstringToUlong(L"4294967294", 10));
			Assert::AreEqual(ULONG_MAX, strings::wstringToUlong(L"4294967295", 10));
			Assert::AreEqual(ULONG_MAX, strings::wstringToUlong(L"4294967296", 10));

			ULONG num{};
			Assert::AreEqual(true, strings::tryWstringToUlong(num, L"1", 10, false));
			Assert::AreEqual(true, strings::tryWstringToUlong(num, L"1", 10, true));

			Assert::AreEqual(true, strings::tryWstringToUlong(num, L"blah", 10, false));
			Assert::AreEqual(false, strings::tryWstringToUlong(num, L"blah", 10, true));

			Assert::AreEqual(true, strings::tryWstringToUlong(num, L"123blah", 10, false));
			Assert::AreEqual(false, strings::tryWstringToUlong(num, L"123blah", 10, true));

			Assert::AreEqual(false, strings::tryWstringToUlong(num, L"", 10, false));
			Assert::AreEqual(false, strings::tryWstringToUlong(num, L"", 10, true));
		}

		TEST_METHOD(Test_tryWstringToHex32)
		{
			ULONG value = 0;
			Assert::IsTrue(strings::tryWstringToHex32(value, L"0xFFFFFFFF"));
			Assert::AreEqual(0xFFFFFFFFUL, value);
			Assert::IsTrue(strings::tryWstringToHex32(value, L"80000000"));
			Assert::AreEqual(0x80000000UL, value);
			for (const auto text : {L"", L"0x", L"100000000", L"-1", L" 1", L"1g"})
			{
				Assert::IsFalse(strings::tryWstringToHex32(value, text));
			}
		}

		TEST_METHOD(Test_wstringToLong)
		{
			Assert::AreEqual(long{0}, strings::wstringToLong(L"", 10));
			Assert::AreEqual(long{1234}, strings::wstringToLong(L"1234", 10));
			Assert::AreEqual(long{1234}, strings::wstringToLong(std::wstring(L"1234"), 10));
			Assert::AreEqual(long{0}, strings::wstringToLong(L"1234test", 10));
			Assert::AreEqual(long{4660}, strings::wstringToLong(L"1234", 16));
			Assert::AreEqual(long{4660}, strings::wstringToLong(L"0x1234", 16));
			Assert::AreEqual(long{0}, strings::wstringToLong(L"x1234", 16));
			Assert::AreEqual(long{42}, strings::wstringToLong(L"101010", 2));
			Assert::AreEqual(long{0}, strings::wstringToLong(L"1010102", 2));

			Assert::AreEqual(long{-1}, strings::wstringToLong(L"-1", 10));
			Assert::AreEqual(long{-2}, strings::wstringToLong(L"-2", 10));
			Assert::AreEqual(LONG_MAX - 1, strings::wstringToLong(L"2147483646", 10));
			Assert::AreEqual(LONG_MAX, strings::wstringToLong(L"2147483647", 10));
			Assert::AreEqual(LONG_MAX, strings::wstringToLong(L"2147483648", 10));
		}

		TEST_METHOD(Test_wstringToDouble)
		{
			Assert::AreEqual(double{1234}, strings::wstringToDouble(L"1234"));
			Assert::AreEqual(double{12.34}, strings::wstringToDouble(L"12.34"));
			Assert::AreEqual(double{0}, strings::wstringToDouble(L"12.34test"));
			Assert::AreEqual(
				double{1e+52}, strings::wstringToDouble(L"9999999999999999999999999999999999999999999999999999"));
			Assert::AreEqual(
				double{1e-52}, strings::wstringToDouble(L".0000000000000000000000000000000000000000000000000001"));
			Assert::AreEqual(double{0}, strings::wstringToDouble(L"0"));
			Assert::AreEqual(double{0}, strings::wstringToDouble(L""));
		}

		TEST_METHOD(Test_wstringToInt64)
		{
			Assert::AreEqual(__int64{1234}, strings::wstringToInt64(L"1234"));
			Assert::AreEqual(__int64{1234}, strings::wstringToInt64(L" 1234"));
			Assert::AreEqual(__int64{1234}, strings::wstringToInt64(L"1234 "));
			Assert::AreEqual(__int64{1234}, strings::wstringToInt64(L"1234.1"));
			Assert::AreEqual(__int64{1234}, strings::wstringToInt64(L"1234blah"));
			Assert::AreEqual(__int64{-1}, strings::wstringToInt64(L"-1"));
			Assert::AreEqual(INT64_MAX - 1, strings::wstringToInt64(L"9223372036854775806"));
			Assert::AreEqual(INT64_MAX, strings::wstringToInt64(L"9223372036854775807"));
			Assert::AreEqual(
				INT64_MAX, strings::wstringToInt64(L"9223372036854775808")); // positive overflow converts to INT64_MAX
			Assert::AreEqual(__int64{0}, strings::wstringToInt64(L"0"));
			Assert::AreEqual(__int64{0}, strings::wstringToInt64(L""));
			Assert::AreEqual(__int64{0}, strings::wstringToInt64(L"test")); // non numbers convert to 0
		}

		TEST_METHOD(Test_wstringToCurrency)
		{
			Assert::AreEqual(__int64{0}, strings::wstringToCurrency(L"test")); // Non numbers convert to 0
			Assert::AreEqual(__int64{0}, strings::wstringToCurrency(L"1.2.3")); // Too many decimal places convert to 0

			Assert::AreEqual(__int64{0}, strings::wstringToCurrency(L""));
			Assert::AreEqual(__int64{1234}, strings::wstringToCurrency(L".1234"));
			Assert::AreEqual(__int64{1234}, strings::wstringToCurrency(L"0.1234"));
			Assert::AreEqual(__int64{1234}, strings::wstringToCurrency(L"00.1234"));
			Assert::AreEqual(__int64{1234}, strings::wstringToCurrency(L"00.123400"));

			Assert::AreEqual(__int64{123400}, strings::wstringToCurrency(L"12.34"));
			Assert::AreEqual(__int64{12340000}, strings::wstringToCurrency(L"1234"));
			Assert::AreEqual(__int64{12340000}, strings::wstringToCurrency(L"1234."));
			Assert::AreEqual(__int64{12340000}, strings::wstringToCurrency(L"1234.0"));
			Assert::AreEqual(__int64{12340000}, strings::wstringToCurrency(L"1234.00"));
			Assert::AreEqual(__int64{12340000}, strings::wstringToCurrency(L"1234.000"));
			Assert::AreEqual(__int64{12340000}, strings::wstringToCurrency(L"1234.0000"));
			Assert::AreEqual(__int64{12340000}, strings::wstringToCurrency(L"1234.00000"));

			Assert::AreEqual(__int64{0}, strings::wstringToCurrency(L"0"));
			Assert::AreEqual(__int64{0}, strings::wstringToCurrency(L".0"));
			Assert::AreEqual(__int64{0}, strings::wstringToCurrency(L"0.0"));
			Assert::AreEqual(__int64{0}, strings::wstringToCurrency(L"0.00"));
			Assert::AreEqual(__int64{0}, strings::wstringToCurrency(L"000."));

			Assert::AreEqual(INT64_MAX, strings::wstringToCurrency(L"922337203685477.5807"));
			Assert::AreEqual(INT64_MAX, strings::wstringToCurrency(L"922337203685477.58071"));
			Assert::AreEqual(INT64_MAX, strings::wstringToCurrency(L"922337203685477.5808"));

			Assert::AreEqual(__int64{123400}, strings::wstringToCurrency(L" 12.34"));
			Assert::AreEqual(__int64{123400}, strings::wstringToCurrency(L"12 .34"));
			Assert::AreEqual(__int64{123400}, strings::wstringToCurrency(L"12. 34"));
			Assert::AreEqual(__int64{123400}, strings::wstringToCurrency(L"12.34 "));
		}

		TEST_METHOD(Test_StripCharacter)
		{
			Assert::AreEqual(std::wstring(L"1245"), strings::StripCharacter(L"12345", L'3'));
			Assert::AreEqual(std::wstring(L"12345"), strings::StripCharacter(L"12345", L'6'));
			Assert::AreEqual(std::wstring(L"12345"), strings::StripCharacter(L" 1 2 3 4 5", L' '));
			const std::wstring conststring = L"12345";
			Assert::AreEqual(std::wstring(L"1345"), strings::StripCharacter(conststring, L'2'));
		}

		TEST_METHOD(Test_StripCarriage)
		{
			Assert::AreEqual(std::wstring(L"12345"), strings::StripCarriage(L"1\r2345\r\r"));
		}

		TEST_METHOD(Test_StripCRLF)
		{
			Assert::AreEqual(std::wstring(L"12345"), strings::StripCRLF(L"1\r2345\r\r"));
			Assert::AreEqual(std::wstring(L"12345"), strings::StripCRLF(L"1\r23\n\r\n45\r\n\r"));
		}

		TEST_METHOD(Test_TrimString)
		{
			Assert::AreEqual(std::wstring(L"12345"), strings::trim(L"12345"));
			Assert::AreEqual(std::wstring(L"12345"), strings::trim(L"    12345"));
			Assert::AreEqual(std::wstring(L""), strings::trim(L"  "));
		}

		TEST_METHOD(Test_ScrubStringForXML)
		{
			Assert::AreEqual(std::wstring(L"12345"), strings::ScrubStringForXML(L"12345"));
			Assert::AreEqual(std::wstring(L"1."), strings::ScrubStringForXML(L"1\1"));
			Assert::AreEqual(std::wstring(L"2."), strings::ScrubStringForXML(L"2\2"));
			Assert::AreEqual(std::wstring(L"3."), strings::ScrubStringForXML(L"3\3"));
			Assert::AreEqual(std::wstring(L"4."), strings::ScrubStringForXML(L"4\4"));
			Assert::AreEqual(std::wstring(L"5."), strings::ScrubStringForXML(L"5\5"));
			Assert::AreEqual(std::wstring(L"6."), strings::ScrubStringForXML(L"6\6"));
			Assert::AreEqual(std::wstring(L"7."), strings::ScrubStringForXML(L"7\7"));
			Assert::AreEqual(std::wstring(L"7a."), strings::ScrubStringForXML(L"7a\a"));
			Assert::AreEqual(std::wstring(L"8."), strings::ScrubStringForXML(L"8\010"));
			Assert::AreEqual(std::wstring(L"8a."), strings::ScrubStringForXML(L"8a\x08"));
			Assert::AreEqual(std::wstring(L"8b."), strings::ScrubStringForXML(L"8b\f"));
			Assert::AreEqual(std::wstring(L"9\t"), strings::ScrubStringForXML(L"9\x09"));
			Assert::AreEqual(std::wstring(L"A\n"), strings::ScrubStringForXML(L"A\x0A"));
			Assert::AreEqual(std::wstring(L"B."), strings::ScrubStringForXML(L"B\x0B"));
			Assert::AreEqual(std::wstring(L"Ba."), strings::ScrubStringForXML(L"Ba\b"));
			Assert::AreEqual(std::wstring(L"C."), strings::ScrubStringForXML(L"C\x0C"));
			Assert::AreEqual(std::wstring(L"D\r"), strings::ScrubStringForXML(L"D\x0D"));
			Assert::AreEqual(std::wstring(L"E."), strings::ScrubStringForXML(L"E\x0E"));
			Assert::AreEqual(std::wstring(L"F."), strings::ScrubStringForXML(L"F\x0F"));
			Assert::AreEqual(std::wstring(L"10."), strings::ScrubStringForXML(L"10\x10"));
			Assert::AreEqual(std::wstring(L"11."), strings::ScrubStringForXML(L"11\x11"));
			Assert::AreEqual(std::wstring(L"12."), strings::ScrubStringForXML(L"12\x12"));
			Assert::AreEqual(std::wstring(L"13."), strings::ScrubStringForXML(L"13\x13"));
			Assert::AreEqual(std::wstring(L"14."), strings::ScrubStringForXML(L"14\x14"));
			Assert::AreEqual(std::wstring(L"15."), strings::ScrubStringForXML(L"15\x15"));
			Assert::AreEqual(std::wstring(L"16."), strings::ScrubStringForXML(L"16\x16"));
			Assert::AreEqual(std::wstring(L"17."), strings::ScrubStringForXML(L"17\x17"));
			Assert::AreEqual(std::wstring(L"18."), strings::ScrubStringForXML(L"18\x18"));
			Assert::AreEqual(std::wstring(L"19."), strings::ScrubStringForXML(L"19\x19"));
			Assert::AreEqual(std::wstring(L"20 "), strings::ScrubStringForXML(L"20\x20"));
		}

		TEST_METHOD(Test_SanitizeFileName)
		{
			Assert::AreEqual(
				std::wstring(L"_This_ is_a_bad string_!_"), strings::SanitizeFileName(L"[This] is\ra\nbad string?!?"));
			Assert::AreEqual(
				std::wstring(L"____________________"), strings::SanitizeFileName(L"^&*-+=[]\\|;:\",<>/?\r\n"));
		}

		TEST_METHOD(Test_indent)
		{
			Assert::AreEqual(std::wstring(L""), strings::indent(0));
			Assert::AreEqual(std::wstring(L"\t"), strings::indent(1));
			Assert::AreEqual(std::wstring(L"\t\t\t\t\t"), strings::indent(5));
		}

		std::wstring mystringW = L"mystring";
		LPBYTE bufW = LPBYTE(mystringW.c_str());
		size_t cbW = mystringW.length() * sizeof(WCHAR);
		SBinary sBinaryW = SBinary{static_cast<ULONG>(cbW), bufW};
		std::vector<BYTE> myStringWvector = std::vector<BYTE>(bufW, bufW + cbW);

		std::string mystringA = std::string("mystring");
		LPBYTE bufA = LPBYTE(mystringA.c_str());
		size_t cbA = mystringA.length();
		SBinary sBinaryA = SBinary{static_cast<ULONG>(cbA), bufA};
		std::vector<BYTE> myStringAvector = std::vector<BYTE>(bufA, bufA + cbA);

		std::vector<BYTE> vector_abcdW = std::vector<BYTE>({0x61, 0, 0x62, 0, 0x63, 0, 0x64, 0});
		std::vector<BYTE> vector_abNULLdW = std::vector<BYTE>({0x61, 0, 0x62, 0, 0x00, 0, 0x64, 0});
		std::vector<BYTE> vector_tabcrlfW = std::vector<BYTE>({0x9, 0, 0xa, 0, 0xd, 0});

		std::vector<BYTE> vector_abcdA = std::vector<BYTE>({0x61, 0x62, 0x63, 0x64});
		std::vector<BYTE> vector_abNULLdA = std::vector<BYTE>({0x61, 0x62, 0x00, 0x64});
		std::vector<BYTE> vector_tabcrlfA = std::vector<BYTE>({0x9, 0xa, 0xd});

		TEST_METHOD(Test_BinToTextStringW)
		{
			Assert::AreEqual(std::wstring(L""), strings::BinToTextStringW(nullptr, true));
			Assert::AreEqual(std::wstring(L""), strings::BinToTextStringW(nullptr, false));

			Assert::AreEqual(mystringW, strings::BinToTextStringW(&sBinaryW, false));
			Assert::AreEqual(mystringW, strings::BinToTextStringW(myStringWvector, false));
			Assert::AreEqual(std::wstring(L"abcd"), strings::BinToTextStringW(vector_abcdW, false));
			Assert::AreEqual(std::wstring(L"ab.d"), strings::BinToTextStringW(vector_abNULLdW, false));
			Assert::AreEqual(std::wstring(L"\t\n\r"), strings::BinToTextStringW(vector_tabcrlfW, true));
			Assert::AreEqual(std::wstring(L"..."), strings::BinToTextStringW(vector_tabcrlfW, false));
		}

		TEST_METHOD(Test_BinToTextString)
		{
			Assert::AreEqual(std::wstring(L""), strings::BinToTextString(nullptr, true));
			Assert::AreEqual(std::wstring(L""), strings::BinToTextString(nullptr, false));

			Assert::AreEqual(mystringW, strings::BinToTextString(&sBinaryA, false));
			auto sBinary = SBinary{static_cast<ULONG>(vector_abcdA.size()), vector_abcdA.data()};
			Assert::AreEqual(std::wstring(L"abcd"), strings::BinToTextString(&sBinary, false));
			sBinary = SBinary{static_cast<ULONG>(vector_abNULLdA.size()), vector_abNULLdA.data()};
			Assert::AreEqual(std::wstring(L"ab.d"), strings::BinToTextString(&sBinary, false));
			sBinary = SBinary{static_cast<ULONG>(vector_tabcrlfA.size()), vector_tabcrlfA.data()};
			Assert::AreEqual(std::wstring(L"\t\n\r"), strings::BinToTextString(&sBinary, true));
			sBinary = SBinary{static_cast<ULONG>(vector_tabcrlfA.size()), vector_tabcrlfA.data()};
			Assert::AreEqual(std::wstring(L"..."), strings::BinToTextString(&sBinary, false));
			Assert::AreEqual(mystringW, strings::BinToTextString(std::vector<BYTE>(bufA, bufA + cbA), true));
		}

		TEST_METHOD(Test_BinToHexString)
		{
			Assert::AreEqual(std::wstring(L"NULL"), strings::BinToHexString(std::vector<BYTE>(), false));
			Assert::AreEqual(std::wstring(L"FF"), strings::BinToHexString(std::vector<BYTE>{0xFF}, false));
			Assert::AreEqual(std::wstring(L""), strings::BinToHexString(nullptr, false));
			Assert::AreEqual(std::wstring(L"6D79737472696E67"), strings::BinToHexString(&sBinaryA, false));
			Assert::AreEqual(
				std::wstring(L"6D00790073007400720069006E006700"), strings::BinToHexString(&sBinaryW, false));
			Assert::AreEqual(
				std::wstring(L"cb: 8 lpb: 6D79737472696E67"),
				strings::BinToHexString(std::vector<BYTE>(bufA, bufA + cbA), true));
			Assert::AreEqual(std::wstring(L"6100620063006400"), strings::BinToHexString(vector_abcdW, false));
			Assert::AreEqual(std::wstring(L"6100620000006400"), strings::BinToHexString(vector_abNULLdW, false));
			Assert::AreEqual(std::wstring(L"cb: 6 lpb: 09000A000D00"), strings::BinToHexString(vector_tabcrlfW, true));
			Assert::AreEqual(std::wstring(L"09000A000D00"), strings::BinToHexString(vector_tabcrlfW, false));
		}

		TEST_METHOD(Test_HexStringToBin)
		{
			Assert::AreEqual(std::vector<BYTE>{}, strings::HexStringToBin(L"12345"));
			Assert::AreEqual(std::vector<BYTE>{}, strings::HexStringToBin(L"12345", 3));
			Assert::AreEqual(std::vector<BYTE>{0x12}, strings::HexStringToBin(L"12345", 1));
			Assert::AreEqual(std::vector<BYTE>{}, strings::HexStringToBin(L"12WZ"));
			Assert::AreEqual(vector_abcdW, strings::HexStringToBin(L"6100620063006400"));
			Assert::AreEqual(vector_abcdW, strings::HexStringToBin(L"0x6100620063006400"));
			Assert::AreEqual(vector_abcdW, strings::HexStringToBin(L"0X6100620063006400"));
			Assert::AreEqual(vector_abcdW, strings::HexStringToBin(L"x6100620063006400"));
			Assert::AreEqual(vector_abcdW, strings::HexStringToBin(L"X6100620063006400"));
			Assert::AreEqual(vector_abNULLdW, strings::HexStringToBin(L"6100620000006400"));
			Assert::AreEqual(vector_tabcrlfW, strings::HexStringToBin(L"09000A000D00"));
			Assert::AreEqual(myStringWvector, strings::HexStringToBin(L"6D00790073007400720069006E006700"));
		}

		void ByteVectorToLPBYTETest(const std::vector<BYTE>& bin) const
		{
			const auto bytes = memory::ByteVectorToLPBYTE(bin);
			for (size_t i = 0; i < bin.size(); i++)
			{
				Assert::AreEqual(bytes[i], bin[i]);
			}

			delete[] bytes;
		}

		TEST_METHOD(Test_ByteVectorToLPBYTE)
		{
			ByteVectorToLPBYTETest(std::vector<BYTE>{});
			ByteVectorToLPBYTETest(vector_abcdW);
			ByteVectorToLPBYTETest(vector_abNULLdW);
			ByteVectorToLPBYTETest(vector_tabcrlfW);

			ByteVectorToLPBYTETest(vector_abcdA);
			ByteVectorToLPBYTETest(vector_abNULLdA);
			ByteVectorToLPBYTETest(vector_tabcrlfA);
		}

		std::wstring fullstring = L"this is a string  yes";
		std::vector<std::wstring> words = {L"this", L"is", L"a", L"string", L"", L"yes"};

		TEST_METHOD(Test_split)
		{
			Assert::AreEqual(words, strings::split(fullstring, L' '));

			Assert::AreEqual(std::vector<std::wstring>{L"1", L"2"}, strings::split(L"1.2", L'.'));
			Assert::AreEqual(std::vector<std::wstring>{L"1", L"", L"2"}, strings::split(L"1..2", L'.'));
			Assert::AreEqual(std::vector<std::wstring>{L"", L"2"}, strings::split(L".2", L'.'));
			Assert::AreEqual(std::vector<std::wstring>{L"", L"", L"2"}, strings::split(L"..2", L'.'));
			Assert::AreEqual(std::vector<std::wstring>{L"1", L""}, strings::split(L"1.", L'.'));
			Assert::AreEqual(std::vector<std::wstring>{L"1", L"", L""}, strings::split(L"1..", L'.'));

			Assert::AreEqual(std::vector<std::wstring>{L"1234"}, strings::split(L"1234", L'.'));
			Assert::AreEqual(std::vector<std::wstring>{L"", L""}, strings::split(L".", L'.'));
		}

		TEST_METHOD(Test_join)
		{
			Assert::AreEqual(std::wstring{}, strings::join({}, L' '));

			// join keeping empty strings
			Assert::AreEqual(fullstring, strings::join(words, L' '));
			Assert::AreEqual(std::wstring(L"1 2"), strings::join({L"1", L"2"}, L' '));
			Assert::AreEqual(std::wstring(L"1  2"), strings::join({L"1", L"", L"2"}, L' '));
			Assert::AreEqual(std::wstring(L"  1  2 "), strings::join({L"", L"", L"1", L"", L"2", L""}, L' '));

			// join skipping empty strings
			Assert::AreEqual(std::wstring(L"this is a string yes"), strings::join(words, L' ', true));
			Assert::AreEqual(std::wstring(L"1 2"), strings::join({L"1", L"2"}, L' ', true));
			Assert::AreEqual(std::wstring(L"1 2"), strings::join({L"1", L"", L"2"}, L' ', true));
			Assert::AreEqual(std::wstring(L"1 2"), strings::join({L"", L"", L"1", L"", L"2", L""}, L' ', true));
		}

		TEST_METHOD(Test_currency)
		{
			Assert::AreEqual(std::wstring(L"0.0000"), strings::CurrencyToString(CURRENCY({0, 0})));
			Assert::AreEqual(std::wstring(L"858993.4593"), strings::CurrencyToString(CURRENCY({1, 2})));
		}

		std::vector<BYTE> stringToByte(const std::string str)
		{
			return std::vector<BYTE>(LPBYTE(str.c_str()), LPBYTE(str.c_str()) + str.length());
		};

		TEST_METHOD(Test_base64)
		{
			Assert::AreEqual(
				std::wstring(L"bQB5AHMAdAByAGkAbgBnAA=="),
				strings::Base64Encode(myStringWvector.size(), myStringWvector.data()));
			auto ab = std::vector<byte>{0x61, 0x62};
			Assert::AreEqual(std::wstring(L"YWI="), strings::Base64Encode(ab.size(), ab.data()));
			Assert::AreEqual(myStringWvector, strings::Base64Decode(std::wstring(L"bQB5AHMAdAByAGkAbgBnAA==")));
			Assert::AreEqual(std::vector<byte>{}, strings::Base64Decode(std::wstring(L"123")));
			Assert::AreEqual(std::vector<byte>{}, strings::Base64Decode(std::wstring(L"12345===")));
			Assert::AreEqual(std::vector<byte>{}, strings::Base64Decode(std::wstring(L"12345!==")));
			Assert::AreEqual(std::vector<byte>{}, strings::Base64Decode(std::wstring(L"123")));

			Assert::AreEqual(
				stringToByte("abcdefghijklmnopqrstuvwxlyz"),
				strings::Base64Decode(L"YWJjZGVmZ2hpamtsbW5vcHFyc3R1dnd4bHl6"));
			Assert::AreEqual(
				stringToByte("!@#$%^&*()_+-=[]\\{}|;':\",./<>?"),
				strings::Base64Decode(L"IUAjJCVeJiooKV8rLT1bXVx7fXw7JzoiLC4vPD4/"));
			Assert::AreEqual(
				stringToByte("If you can read this yo"), strings::Base64Decode(L"SWYgeW91IGNhbiByZWFkIHRoaXMgeW8="));
			Assert::AreEqual(
				stringToByte("u understand the example."),
				strings::Base64Decode(L"dSB1bmRlcnN0YW5kIHRoZSBleGFtcGxlLg=="));
			Assert::AreEqual(stringToByte("END"), strings::Base64Decode(L"RU5E"));

			// These are invalid base64 so they should be rejected
			Assert::AreEqual({}, strings::Base64Decode(L"RU5E="));
			Assert::AreEqual({}, strings::Base64Decode(L"RU5E=="));
			Assert::AreEqual({}, strings::Base64Decode(L"RU5E==="));
			Assert::AreEqual({}, strings::Base64Decode(L"RU5E===="));
			Assert::AreEqual({}, strings::Base64Decode(L"RU5E===x"));
			Assert::AreEqual({}, strings::Base64Decode(L"...."));
		}

		TEST_METHOD(Test_offsets)
		{
			Assert::AreEqual(size_t{1}, strings::OffsetToFilteredOffset(L" A B", 0));
			Assert::AreEqual(size_t{3}, strings::OffsetToFilteredOffset(L" A B", 1));
			Assert::AreEqual(size_t{4}, strings::OffsetToFilteredOffset(L" A B", 2));
			Assert::AreEqual(static_cast<size_t>(-1), strings::OffsetToFilteredOffset(L"foo", 9));
			Assert::AreEqual(static_cast<size_t>(-1), strings::OffsetToFilteredOffset(L"", 0));
			Assert::AreEqual(size_t{0}, strings::OffsetToFilteredOffset(L"foo", 0));
			Assert::AreEqual(size_t{1}, strings::OffsetToFilteredOffset(L"foo", 1));
			Assert::AreEqual(size_t{2}, strings::OffsetToFilteredOffset(L"foo", 2));
			Assert::AreEqual(size_t{3}, strings::OffsetToFilteredOffset(L"foo", 3));
			Assert::AreEqual(size_t{5}, strings::OffsetToFilteredOffset(L"    foo", 1));
			Assert::AreEqual(static_cast<size_t>(-1), strings::OffsetToFilteredOffset(L"    foo", 4));
			Assert::AreEqual(size_t{5}, strings::OffsetToFilteredOffset(L"f o  o", 2));
			Assert::AreEqual(size_t{27}, strings::OffsetToFilteredOffset(L"\r1\n2\t3 4-5.6,7\\8/9'a{b}c`d\"e", 13));
			Assert::AreEqual(size_t{28}, strings::OffsetToFilteredOffset(L"\r1\n2\t3 4-5.6,7\\8/9'a{b}c`d\"e", 14));
		}

		TEST_METHOD(Test_beginsWith)
		{
			Assert::AreEqual(false, strings::beginsWith(L"", L"guid"));
			Assert::AreEqual(false, strings::beginsWith(L"guid", L""));
			Assert::AreEqual(true, strings::beginsWith(L"guid", L"g"));
			Assert::AreEqual(true, strings::beginsWith(L"Guid", L"gU"));
			Assert::AreEqual(false, strings::beginsWith(L"guid", L"guids"));
			Assert::AreEqual(false, strings::beginsWith(L"guid", L"foo"));
			Assert::AreEqual(false, strings::beginsWith(L"guid", L"foobar"));
		}

		TEST_METHOD(Test_endsWith)
		{
			Assert::AreEqual(true, strings::endsWith(L"1234", L"234"));
			Assert::AreEqual(true, strings::endsWith(L"Test\r\n", L"\r\n"));
			Assert::AreEqual(false, strings::endsWith(L"Test", L"\r\n"));
			Assert::AreEqual(false, strings::endsWith(L"test", L"longstring"));
		}

		TEST_METHOD(Test_ensureCRLF)
		{
			Assert::AreEqual(std::wstring(L"Test\r\n"), strings::ensureCRLF(L"Test\r\n"));
			Assert::AreEqual(std::wstring(L"Test\r\n"), strings::ensureCRLF(L"Test"));
		}

		TEST_METHOD(Test_trimWhitespace)
		{
			Assert::AreEqual(std::wstring(L"test"), strings::trimWhitespace(L" test "));
			Assert::AreEqual(std::wstring(L""), strings::trimWhitespace(L" \t \n \r "));
		}

		TEST_METHOD(Test_RemoveInvalidCharacters)
		{
			Assert::AreEqual(
				std::wstring(L"a"),
				strings::RemoveInvalidCharactersW(strings::BinToTextString(std::vector<BYTE>{0x61}, true)));
			Assert::AreEqual(std::wstring(L""), strings::RemoveInvalidCharactersW(L""));
			Assert::AreEqual(std::wstring(L".test. !"), strings::RemoveInvalidCharactersW(L"\x80test\x19\x20\x21"));
			Assert::AreEqual(
				std::wstring(L".test\r\n. !"), strings::RemoveInvalidCharactersW(L"\x80test\r\n\x19\x20\x21", true));
			auto nullTerminatedStringW = std::wstring{L"test"};
			nullTerminatedStringW.push_back(L'\0');
			Assert::AreEqual(nullTerminatedStringW, strings::RemoveInvalidCharactersW(nullTerminatedStringW, true));
			Assert::AreEqual(std::wstring(L"アメリカ"), strings::RemoveInvalidCharactersW(L"アメリカ"));

			Assert::AreEqual(
				std::string("a"),
				strings::RemoveInvalidCharactersA(
					strings::wstringTostring(strings::BinToTextString(std::vector<BYTE>{0x61}, true))));
			Assert::AreEqual(std::string(""), strings::RemoveInvalidCharactersA(""));
			Assert::AreEqual(std::string(".test. !"), strings::RemoveInvalidCharactersA("\x80test\x19\x20\x21"));
			auto nullTerminatedStringA = std::string{"test"};
			nullTerminatedStringA.push_back('\0');
			Assert::AreEqual(nullTerminatedStringA, strings::RemoveInvalidCharactersA(nullTerminatedStringA, true));
		}

		TEST_METHOD(Test_FileTimeToString)
		{
			std::wstring prop;
			std::wstring alt;
			strings::FileTimeToString(FILETIME{0x085535B0, 0x01D387EC}, prop, alt);
			Assert::AreEqual(std::wstring(L"07:16:34.571 PM 1/7/2018"), prop);
			Assert::AreEqual(std::wstring(L"Low: 0x085535B0 High: 0x01D387EC"), alt);

			strings::FileTimeToString(FILETIME{0xFFFFFFFF, 0xFFFFFFFF}, prop, alt);
			Assert::AreEqual(std::wstring(L"Invalid systime"), prop);
			Assert::AreEqual(std::wstring(L"Low: 0xFFFFFFFF High: 0xFFFFFFFF"), alt);
		}

		TEST_METHOD(Test_FileTimeToString_NoonAndMidnightWithoutTimeMarkers)
		{
			for (const auto localeName : {L"sv-SE", L"de-DE", L"fr-FR", L"ru-RU"})
			{
				const auto locale = LocaleNameToLCID(localeName, 0);
				Assert::IsTrue(locale != 0);
				SYSTEMTIME date{1601, 1, 0, 1, 0, 0, 0, 0};
				wchar_t formattedDate[MAX_PATH]{};
				Assert::IsTrue(GetDateFormatW(locale, 0, &date, nullptr, formattedDate, MAX_PATH) != 0);
				std::wstring midnight;
				std::wstring noon;
				std::wstring alt;
				strings::FileTimeToString(FILETIME{0, 0}, midnight, alt, locale);
				Assert::AreEqual(std::wstring(L"00:00:00.000 ") + formattedDate, midnight);
				Assert::AreEqual(std::wstring(L"Low: 0x00000000 High: 0x00000000"), alt);
				strings::FileTimeToString(FILETIME{0x9534E000, 0x64}, noon, alt, locale);
				Assert::AreEqual(std::wstring(L"12:00:00.000 ") + formattedDate, noon);
				Assert::AreEqual(std::wstring(L"Low: 0x9534E000 High: 0x00000064"), alt);
				Assert::AreNotEqual(midnight, noon);
			}
		}

		TEST_METHOD(Test_FileTimeToString_PreservesUSTimeMarkers)
		{
			const auto locale = LocaleNameToLCID(L"en-US", 0);
			Assert::IsTrue(locale != 0);
			std::wstring prop;
			std::wstring alt;
			strings::FileTimeToString(FILETIME{0, 0}, prop, alt, locale);
			Assert::AreEqual(std::wstring(L"12:00:00.000 AM 1/1/1601"), prop);
			strings::FileTimeToString(FILETIME{0x9534E000, 0x64}, prop, alt, locale);
			Assert::AreEqual(std::wstring(L"12:00:00.000 PM 1/1/1601"), prop);
		}

		TEST_METHOD(Test_FileTimeToString_PreservesMillisecondsIn24HourOutput)
		{
			for (const auto localeName : {L"sv-SE", L"de-DE", L"fr-FR", L"ru-RU"})
			{
				const auto locale = LocaleNameToLCID(localeName, 0);
				Assert::IsTrue(locale != 0);
				for (const WORD hour : {WORD{0}, WORD{1}, WORD{11}, WORD{12}, WORD{13}, WORD{23}})
				{
					SYSTEMTIME time{1601, 1, 0, 1, hour, 34, 56, 123};
					FILETIME fileTime{};
					Assert::IsTrue(SystemTimeToFileTime(&time, &fileTime) != 0);
					std::wstring prop;
					std::wstring alt;
					strings::FileTimeToString(fileTime, prop, alt, locale);
					Assert::IsTrue(
						strings::beginsWith(prop, strings::format(L"%02u:34:56.123 ", static_cast<unsigned>(hour))));
				}
			}
		}

		TEST_METHOD(Test_FileTimeToString_DefaultLocaleIsUnchanged)
		{
			std::wstring implicit;
			std::wstring explicitLocale;
			std::wstring implicitAlt;
			std::wstring explicitAlt;
			strings::FileTimeToString(FILETIME{0x085535B0, 0x01D387EC}, implicit, implicitAlt);
			strings::FileTimeToString(
				FILETIME{0x085535B0, 0x01D387EC}, explicitLocale, explicitAlt, LOCALE_USER_DEFAULT);
			Assert::AreEqual(implicit, explicitLocale);
			Assert::AreEqual(implicitAlt, explicitAlt);
		}

		TEST_METHOD(Test_FileTimeToString_InvalidLocaleDoesNotProduceBlankSuccess)
		{
			std::wstring prop;
			std::wstring alt;
			strings::FileTimeToString(FILETIME{0, 0}, prop, alt, 0xFFFFFFFF);
			Assert::AreEqual(std::wstring(L"Invalid systime"), prop);
			Assert::AreEqual(std::wstring(L"Low: 0x00000000 High: 0x00000000"), alt);
		}

		TEST_METHOD(Test_loadfile)
		{
			static auto handle = GetModuleHandleW(L"UnitTest.dll");

			Assert::AreEqual(std::wstring(L"アメリカ"), unittest::loadfile(handle, IDR_LOADTESTJAPANESE));
			Assert::AreEqual(std::wstring(L"abc\r\n123"), unittest::loadfile(handle, IDR_LOADTESTENGLISH));
		}

		TEST_METHOD(Test_CheckStringProp)
		{
			Assert::AreEqual(false, strings::CheckStringProp(nullptr, PT_STRING8));
			auto err = _SPropValue{PT_ERROR, static_cast<ULONG>(MAPI_E_CALL_FAILED)};
			Assert::AreEqual(false, strings::CheckStringProp(&err, PT_STRING8));
			Assert::AreEqual(false, strings::CheckStringProp(&err, PT_LONG));

			auto str = _SPropValue{};
			str.ulPropTag = PT_UNICODE;
			Assert::AreEqual(false, strings::CheckStringProp(&str, PT_UNICODE));
			str.Value.lpszW = const_cast<LPWSTR>(L"");
			Assert::AreEqual(false, strings::CheckStringProp(&str, PT_UNICODE));
			str.Value.lpszW = const_cast<LPWSTR>(L"test");
			Assert::AreEqual(false, strings::CheckStringProp(&str, PT_STRING8));
			Assert::AreEqual(true, strings::CheckStringProp(&str, PT_UNICODE));

			auto str2 = _SPropValue{};
			str2.ulPropTag = PT_STRING8;
			str2.Value.lpszA = const_cast<LPSTR>("");
			Assert::AreEqual(false, strings::CheckStringProp(&str2, PT_STRING8));
			str2.Value.lpszA = const_cast<LPSTR>("test");
			Assert::AreEqual(true, strings::CheckStringProp(&str2, PT_STRING8));
		}

		TEST_METHOD(Test_tokenize)
		{
			{
				auto str1 = std::wstring(L"cb: 123 lpb: ab45");
				auto tok1 = strings::tokenize(str1);
				Assert::AreEqual(std::wstring(L"123"), tok1[L"cb"]);
				Assert::AreEqual(std::wstring(L"ab45"), tok1[L"lpb"]);
			}

			{
				auto str1 = std::wstring(L"cb123 lpb: ab45");
				auto tok1 = strings::tokenize(str1);
				Assert::AreEqual(std::wstring(L""), tok1[L"cb123"]);
				Assert::AreEqual(std::wstring(L""), tok1[L"cb"]);
				Assert::AreEqual(std::wstring(L"ab45"), tok1[L"lpb"]);
			}

			{
				auto str1 = std::wstring(L"nothing here");
				auto tok1 = strings::tokenize(str1);
				Assert::AreEqual(std::wstring(L""), tok1[L"cb"]);
				Assert::AreEqual(std::wstring(L""), tok1[L"lpb"]);
			}

			{
				auto str1 = std::wstring(L"cb:");
				auto tok1 = strings::tokenize(str1);
				Assert::AreEqual(std::wstring(L""), tok1[L"cb"]);
				Assert::AreEqual(std::wstring(L""), tok1[L"lpb"]);
			}

			{
				auto str1 = std::wstring(L"cb: lpb:");
				auto tok1 = strings::tokenize(str1);
				Assert::AreEqual(std::wstring(L""), tok1[L"cb"]);
				Assert::AreEqual(std::wstring(L""), tok1[L"lpb"]);
			}

			{
				auto str1 = std::wstring(L"cb: 123:45 lpb: ab");
				auto tok1 = strings::tokenize(str1);
				Assert::AreEqual(std::wstring(L"123:45"), tok1[L"cb"]);
				Assert::AreEqual(std::wstring(L"ab"), tok1[L"lpb"]);
			}
		}

		TEST_METHOD(Test_Case)
		{
			Assert::AreEqual(true, strings::compareInsensitive(L"hello", L"HELLO"));
			Assert::AreEqual(true, strings::compareInsensitive(L"HELLO", L"hello"));
			Assert::AreEqual(false, strings::compareInsensitive(L"hello", L"hello1"));
			Assert::AreEqual(false, strings::compareInsensitive(L"hello1", L"hello"));
			Assert::AreEqual(false, strings::compareInsensitive(L"hello ", L"HELLO"));
			Assert::AreEqual(false, strings::compareInsensitive(L"hello", L"HELLO "));
		}

		TEST_METHOD(Test_CollapseTree)
		{
			Assert::AreEqual(std::wstring(L"a b"), strings::collapseTree(L"a\r\n\tb"));
			Assert::AreEqual(std::wstring(L"a b c"), strings::collapseTree(L"a\r\n\tb\r\n\n\r\r\tc"));
			Assert::AreEqual(std::wstring(L"a b"), strings::collapseTree(L"\ta\r\n\tb\n\t"));
		}
	};
} // namespace stringtest