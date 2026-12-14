#include <UnitTest/stdafx.h>
#include <UnitTest/UnitTest.h>
#include <core/smartview/block/block.h>
#include <core/smartview/block/blockBytes.h>
#include <core/smartview/block/blockStringA.h>
#include <core/smartview/block/blockStringW.h>
#include <core/smartview/block/blockT.h>
#include <limits>

namespace blocktest
{
	TEST_CLASS(blocktest)
	{
	public:
		// Without this, clang gets weird
		static const bool dummy_var = true;

		TEST_CLASS_INITIALIZE(initialize) { unittest::init(); }
		TEST_METHOD(Test_block)
		{
			auto block1 = smartview::block::create(L"test");
			auto block2 = smartview::block::create(L"block2");
			auto block3 = smartview::block::create(L"");
			Assert::AreEqual(block1->isHeader(), true);
			block1->setSize(5);
			Assert::AreEqual(block1->isHeader(), false);
			block1->setOffset(6);
			Assert::AreEqual(block1->isHeader(), false);
			block1->setSource(7);

			Assert::AreEqual(block1->getText(), std::wstring(L"test"));
			Assert::AreEqual(block1->getChildren().empty(), true);
			Assert::AreEqual(block1->toString(), std::wstring(L"test"));
			Assert::AreEqual(block1->getSize(), size_t{5});
			Assert::AreEqual(block1->getOffset(), size_t{6});
			Assert::AreEqual(block1->getSource(), ULONG{7});

			block1->setText(L"the %1!ws!", L"other");
			Assert::AreEqual(block1->getText(), std::wstring(L"the other"));
			block1->addHeader(L"this %1!ws!", L"that");
			Assert::AreEqual(
				block1->toString(),
				std::wstring(L"the other\r\n"
							 "\tthis that"));

			block1->setText(L"hello");
			Assert::AreEqual(block1->getText(), std::wstring(L"hello"));

			// Text with % and no arguments should go straight in
			block1->setText(L"%d %ws %");
			Assert::AreEqual(block1->getText(), std::wstring(L"%d %ws %"));

			block1->setText(L"hello %1!ws!", L"world");
			Assert::AreEqual(block1->getText(), std::wstring(L"hello world"));

			block1->addChild(block2);
			Assert::AreEqual(
				block1->toString(),
				std::wstring(L"hello world\r\n"
							 "\tthis that\r\n"
							 "\tblock2"));

			block1->addLabeledChild(L"Label:", block2);
			Assert::AreEqual(
				block1->toString(),
				std::wstring(L"hello world\r\n"
							 "\tthis that\r\n"
							 "\tblock2\r\n"
							 "\tLabel:\r\n"
							 "\t\tblock2"));

			Assert::AreEqual(block3->hasData(), false);
			block3->addChild(block1);
			Assert::AreEqual(block3->hasData(), true);
			block3->setSource(42);
			Assert::AreEqual(block3->getSource(), ULONG{42});
			Assert::AreEqual(block1->getSource(), ULONG{42});
		}

		TEST_METHOD(Test_blockStringA)
		{
			auto block1 = std::make_shared<smartview::blockStringA>();
			Assert::AreEqual(block1->isSet(), false);
		}

		TEST_METHOD(Test_blockStringW)
		{
			auto block1 = std::make_shared<smartview::blockStringW>();
			Assert::AreEqual(block1->isSet(), false);
			auto block2 = smartview::blockStringW::parse(std::wstring(L"test"), 4, 5);
			Assert::AreEqual(block2->length(), size_t{4});
		}

		TEST_METHOD(CapsDoNotWrapOrExpandAnEnclosingCap)
		{
			const auto bytes = strings::HexStringToBin(L"0102030405060708");
			auto parser = smartview::binaryParser(bytes);
			parser.advance(2);
			parser.setCap(4);
			Assert::AreEqual(size_t{4}, parser.getSize());
			parser.setCap((std::numeric_limits<size_t>::max)());
			Assert::AreEqual(size_t{4}, parser.getSize());
			parser.clearCap();
			Assert::AreEqual(size_t{4}, parser.getSize());
			parser.setCap(2);
			Assert::AreEqual(size_t{2}, parser.getSize());
			parser.clearCap();
			parser.clearCap();
			Assert::AreEqual(size_t{6}, parser.getSize());
		}

		TEST_METHOD(WideStringRejectsOverflowedByteCount)
		{
			const auto parser = std::make_shared<smartview::binaryParser>(strings::HexStringToBin(L"41000000"));
			const auto length = (std::numeric_limits<size_t>::max)() / sizeof(WCHAR) + 1;
			const auto text = smartview::blockStringW::parse(parser, length);
			Assert::IsFalse(text->isSet());
			Assert::AreEqual(size_t{0}, parser->getOffset());
		}

		TEST_METHOD(StringsRejectOffsetsOutsideTheBuffer)
		{
			const auto parser = std::make_shared<smartview::binaryParser>(strings::HexStringToBin(L"41000000"));
			for (const auto offset : {size_t{5}, (std::numeric_limits<size_t>::max)()})
			{
				parser->setOffset(offset);
				Assert::IsFalse(smartview::blockStringA::parse(parser)->isSet());
				Assert::IsFalse(smartview::blockStringW::parse(parser)->isSet());
				Assert::AreEqual(offset, parser->getOffset());
			}
		}
	};
} // namespace blocktest