/* -*- Mode: C++; tab-width: 4; indent-tabs-mode: nil; c-basic-offset: 4; fill-column: 100 -*- */
/*
 * This file is part of the LibreOffice project.
 *
 * This Source Code Form is subject to the terms of the Mozilla Public
 * License, v. 2.0. If a copy of the MPL was not distributed with this
 * file, You can obtain one at http://mozilla.org/MPL/2.0/.
 */

#include <sal/config.h>
#include <config_feature_opencl.h>

#include "helper/qahelper.hxx"

#include <calcconfig.hxx>
#include <document.hxx>
#include <formulacell.hxx>
#include <formulagroup.hxx>
#include <scopetools.hxx>

#include <officecfg/Office/Calc.hxx>
#include <test/commontesttools.hxx>
#include <unotools/syslocaleoptions.hxx>

using namespace sc;

// test-suite suitable for loading documents to test parallelism in
// with access only to exported symbols

class ScParallelismTest : public ScModelTestBase
{
public:
    ScParallelismTest()
        : ScModelTestBase(u"sc/qa/unit/data"_ustr)
    {
    }

    virtual void setUp() override;
    virtual void tearDown() override;

private:
    bool getThreadingFlag() const;
    void setThreadingFlag(bool bSet);

    bool m_bThreadingFlagCfg;
};

bool ScParallelismTest::getThreadingFlag() const
{
    return officecfg::Office::Calc::Formula::Calculation::UseThreadedCalculationForFormulaGroups::
        get();
}

void ScParallelismTest::setThreadingFlag(bool bSet)
{
    std::shared_ptr<comphelper::ConfigurationChanges> xBatch(
        comphelper::ConfigurationChanges::create());
    officecfg::Office::Calc::Formula::Calculation::UseThreadedCalculationForFormulaGroups::set(
        bSet, xBatch);
    xBatch->commit();
}

void ScParallelismTest::setUp()
{
    ScModelTestBase::setUp();

#if HAVE_FEATURE_OPENCL
    sc::FormulaGroupInterpreter::disableOpenCL_UnitTestsOnly();
#endif

    m_bThreadingFlagCfg = getThreadingFlag();
    if (!m_bThreadingFlagCfg)
        setThreadingFlag(true);
}

void ScParallelismTest::tearDown()
{
    // Restore threading flag
    if (!m_bThreadingFlagCfg)
        setThreadingFlag(false);

    ScModelTestBase::tearDown();
}

// Dependency range in this document was detected as I9:I9 instead of expected I9:I367
CPPUNIT_TEST_FIXTURE(ScParallelismTest, testTdf160368)
{
    createScDoc("ods/tdf160368.ods");
    ScDocShell* pDocSh = getScDocShell();
    // without fix: ScFormulaCell::MaybeInterpret(): Assertion `!rDocument.IsThreadedGroupCalcInProgress()' failed.
    pDocSh->DoHardRecalc();
}

// VLOOKUP with CONCATENATE involving decimal numbers returns #N/A
// under threaded calculation when locale uses comma as decimal separator
CPPUNIT_TEST_FIXTURE(ScParallelismTest, testTdf167636)
{
    // Set locale to French (comma decimal separator) for the duration of the test
    SvtSysLocaleOptions aOptions;
    OUString sLocaleConfigString = aOptions.GetLanguageTag().getBcp47();
    aOptions.SetLocaleConfigString(u"fr-FR"_ustr);
    aOptions.Commit();
    comphelper::ScopeGuard g(
        [&aOptions, &sLocaleConfigString]
        {
            aOptions.SetLocaleConfigString(sLocaleConfigString);
            aOptions.Commit();
        });

    createScDoc("ods/tdf167636.ods");

    ScDocument* pDoc = getScDoc();

    // Recalculate via CalcFormulaTree which uses threaded group calculation.
    pDoc->CalcFormulaTree(false, false, true);

    // After threaded recalc with French locale, VLOOKUP formulas
    // involving CONCATENATE with decimal numbers should return correct
    // results, not #N/A.

    // D2 = 14 * 10 = 140
    CPPUNIT_ASSERT_DOUBLES_EQUAL(140.0, pDoc->GetValue(3, 1, 0), 1e-10);
    // D3 = 16 * 20 = 320
    CPPUNIT_ASSERT_DOUBLES_EQUAL(320.0, pDoc->GetValue(3, 2, 0), 1e-10);
    // D4 = 12 * 30 = 360
    CPPUNIT_ASSERT_DOUBLES_EQUAL(360.0, pDoc->GetValue(3, 3, 0), 1e-10);
    // D5 = 6 * 40 = 240
    CPPUNIT_ASSERT_DOUBLES_EQUAL(240.0, pDoc->GetValue(3, 4, 0), 1e-10);
    // D6 = 13 * 50 = 650
    CPPUNIT_ASSERT_DOUBLES_EQUAL(650.0, pDoc->GetValue(3, 5, 0), 1e-10);
    // D7 = 7 * 60 = 420
    CPPUNIT_ASSERT_DOUBLES_EQUAL(420.0, pDoc->GetValue(3, 6, 0), 1e-10);
}

// Use the const overload so a second calculation cannot hide an incorrect result
// from import. GetValue alone would not distinguish a numeric zero from an error.
static void assertStoredValue(const ScDocument& rDoc, const ScAddress& rPos, double fExpected)
{
    const ScFormulaCell* pCell = rDoc.GetFormulaCell(rPos);
    CPPUNIT_ASSERT_MESSAGE(print(rPos), pCell);
    const auto aResult = pCell->GetResult();
    CPPUNIT_ASSERT_EQUAL_MESSAGE(print(rPos), FormulaError::NONE, aResult.mnError);
    CPPUNIT_ASSERT_EQUAL_MESSAGE(print(rPos), sc::FormulaResultValue::Value, aResult.meType);
    CPPUNIT_ASSERT_EQUAL_MESSAGE(print(rPos), fExpected, aResult.mfValue);
}

CPPUNIT_TEST_FIXTURE(ScParallelismTest, testTdf174266)
{
    ScopedConfigValue<officecfg::Office::Calc::Formula::Load::OOXMLRecalcMode> aRecalc(
        RECALC_ALWAYS);
    createScDoc("xlsx/tdf174266-174267.xlsx");
    const ScDocument& rDoc = *getScDoc();
    for (SCROW nRow = 1; nRow <= 100; ++nRow)
    {
        // A2 is 5, then each row takes its input from the previous row's result.
        // The extra column in the MIN and MAX sheets nests the dependency checks.
        assertStoredValue(rDoc, ScAddress(3, nRow, 0), 5.0);
        assertStoredValue(rDoc, ScAddress(4, nRow, 2), 5.0);
        assertStoredValue(rDoc, ScAddress(4, nRow, 3), 5.0);
    }
}

CPPUNIT_TEST_FIXTURE(ScParallelismTest, testTdf174267)
{
    ScopedConfigValue<officecfg::Office::Calc::Formula::Load::OOXMLRecalcMode> aRecalc(
        RECALC_ALWAYS);
    createScDoc("xlsx/tdf174266-174267.xlsx");
    const ScDocument& rDoc = *getScDoc();
    // MIN(B2,C2) ignores the two empty strings.
    for (SCROW nRow = 1; nRow <= 100; ++nRow)
        assertStoredValue(rDoc, ScAddress(3, nRow, 1), 0.0);
}

CPPUNIT_TEST_FIXTURE(ScParallelismTest, testCircularReferencesInFormulaGroups)
{
    createScDoc();
    ScDocument& rDoc = *getScDoc();
    sc::AutoCalcSwitch aAutoCalc(rDoc, false);
    // Unlike the previous-row references in tdf#174266, each pair of cells here
    // really is circular. Falling back to scalar calculation must report this.
    for (SCROW nRow = 0; nRow < 100; ++nRow)
    {
        const OUString aRow = OUString::number(nRow + 1);
        rDoc.SetFormula(ScAddress(0, nRow, 0), "=B" + aRow + "-1",
                        formula::FormulaGrammar::GRAM_NATIVE_UI);
        rDoc.SetFormula(ScAddress(1, nRow, 0), "=A" + aRow + "+1",
                        formula::FormulaGrammar::GRAM_NATIVE_UI);
    }
    getScDocShell()->DoHardRecalc();
    ScFormulaCell* pB1 = rDoc.GetFormulaCell(ScAddress(1, 0, 0));
    CPPUNIT_ASSERT(pB1);
    CPPUNIT_ASSERT_EQUAL(FormulaError::CircularReference, pB1->GetErrCode());

    // Break only the first cycle. The next row must still report a circular reference.
    rDoc.SetValue(0, 0, 0, 5.0);
    getScDocShell()->DoHardRecalc();
    CPPUNIT_ASSERT_EQUAL(6.0, rDoc.GetValue(1, 0, 0));
    ScFormulaCell* pB2 = rDoc.GetFormulaCell(ScAddress(1, 1, 0));
    CPPUNIT_ASSERT(pB2);
    CPPUNIT_ASSERT_EQUAL(FormulaError::CircularReference, pB2->GetErrCode());
}

CPPUNIT_PLUGIN_IMPLEMENT();

/* vim:set shiftwidth=4 softtabstop=4 expandtab cinoptions=b1,g0,N-s cinkeys+=0=break: */
