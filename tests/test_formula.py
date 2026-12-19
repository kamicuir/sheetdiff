import unittest

from sheetdiff.formula import col_to_letters, formula_to_r1c1, letters_to_col, translate_formula


class ColumnTests(unittest.TestCase):
    def test_round_trip(self):
        for col in (1, 2, 26, 27, 28, 52, 53, 702, 703, 16384):
            self.assertEqual(letters_to_col(col_to_letters(col)), col)

    def test_known_letters(self):
        self.assertEqual(col_to_letters(1), "A")
        self.assertEqual(col_to_letters(26), "Z")
        self.assertEqual(col_to_letters(27), "AA")
        self.assertEqual(col_to_letters(702), "ZZ")
        self.assertEqual(col_to_letters(703), "AAA")
        self.assertEqual(letters_to_col("ab"), 28)

    def test_invalid(self):
        with self.assertRaises(ValueError):
            letters_to_col("")
        with self.assertRaises(ValueError):
            letters_to_col("A1")
        with self.assertRaises(ValueError):
            col_to_letters(0)


class TranslateFormulaTests(unittest.TestCase):
    def test_relative_and_ranges(self):
        self.assertEqual(translate_formula("A2*2", 1, 0), "A3*2")
        self.assertEqual(translate_formula("SUM(A2:B2)", 0, 1), "SUM(B2:C2)")
        self.assertEqual(translate_formula("A1", 2, 3), "D3")

    def test_absolute_references_do_not_move(self):
        self.assertEqual(translate_formula("$A$1+A1", 5, 5), "$A$1+F6")
        self.assertEqual(translate_formula("$A1", 2, 3), "$A3")
        self.assertEqual(translate_formula("A$1", 2, 3), "D$1")

    def test_sheet_qualified_references(self):
        self.assertEqual(translate_formula("'My Sheet'!A2+Sheet2!B3", 1, 0), "'My Sheet'!A3+Sheet2!B4")
        # A sheet name that looks like a cell reference must not be shifted.
        self.assertEqual(translate_formula("S1!A1", 1, 1), "S1!B2")

    def test_string_literals_are_untouched(self):
        self.assertEqual(translate_formula('IF(A2="A2",1,0)', 1, 0), 'IF(A3="A2",1,0)')
        self.assertEqual(translate_formula('"B2"&A2', 0, 1), '"B2"&B2')

    def test_function_names_and_identifiers_are_untouched(self):
        self.assertEqual(translate_formula("LOG10(A2)+ATAN2(A2,B2)", 1, 0), "LOG10(A3)+ATAN2(A3,B3)")
        self.assertEqual(translate_formula("Q1_total+A1", 1, 0), "Q1_total+A2")
        self.assertEqual(translate_formula("Table1[A1]+A1", 1, 0), "Table1[A1]+A2")

    def test_reference_shifted_off_sheet_becomes_ref_error(self):
        self.assertEqual(translate_formula("A1+B2", -1, 0), "#REF!+B1")
        self.assertEqual(translate_formula("A1", 0, -1), "#REF!")

    def test_no_shift_returns_input(self):
        self.assertEqual(translate_formula("SUM(A1:A3)", 0, 0), "SUM(A1:A3)")

    def test_out_of_range_column_is_left_alone(self):
        self.assertEqual(translate_formula("ZZZ1+A1", 1, 0), "ZZZ1+A2")
        self.assertEqual(formula_to_r1c1("ZZZ1+A1", 2, 2), "ZZZ1+R[-1]C[-1]")


class R1C1Tests(unittest.TestCase):
    def test_same_formula_on_different_rows_is_canonicalised(self):
        self.assertEqual(formula_to_r1c1("D5*E5", 5, 6), "R[0]C[-2]*R[0]C[-1]")
        self.assertEqual(formula_to_r1c1("D6*E6", 6, 6), formula_to_r1c1("D5*E5", 5, 6))

    def test_absolute_and_mixed_references(self):
        self.assertEqual(formula_to_r1c1("$D$5+E5", 5, 6), "R5C4+R[0]C[-1]")
        self.assertEqual(formula_to_r1c1("D$5+$E5", 5, 6), "R5C[-2]+R[0]C5")

    def test_strings_and_structured_references_are_verbatim(self):
        self.assertEqual(formula_to_r1c1('IF(A2="A2",1,0)', 2, 3), 'IF(R[0]C[-2]="A2",1,0)')
        self.assertEqual(formula_to_r1c1("SUM(Table1[Qty])", 2, 3), "SUM(TABLE1[Qty])")

    def test_case_insensitive_function_names(self):
        self.assertEqual(formula_to_r1c1("sum(a1:b2)", 1, 1), formula_to_r1c1("SUM(A1:B2)", 1, 1))

    def test_real_changes_still_differ(self):
        self.assertNotEqual(formula_to_r1c1("D5*E5", 5, 6), formula_to_r1c1("D5*E5*0.9", 5, 6))
        self.assertNotEqual(formula_to_r1c1("D5*E5", 5, 6), formula_to_r1c1("D5*F5", 5, 6))
        self.assertNotEqual(formula_to_r1c1("$D$2*E5", 5, 6), formula_to_r1c1("D5*E5", 5, 6))


if __name__ == "__main__":
    unittest.main()
