import unittest
import os
import shutil
from cra_manager.cra_generator import generate_cra
from cra_manager.ndf_generator import generate_ndf
from cra_manager.reporting import scan_reports

class TestCraManager(unittest.TestCase):
    def setUp(self):
        self.test_dir = 'cra_manager/test_data_unit'
        if os.path.exists(self.test_dir):
            shutil.rmtree(self.test_dir)
        os.makedirs(self.test_dir)

    def tearDown(self):
        # Don't delete so I can debug
        pass

    def test_cra_generation(self):
        output_path = os.path.join(self.test_dir, '2025', '10', 'CRA_10_2025.xls')
        generate_cra(2025, 10, [1, 2, 3], output_path)
        self.assertTrue(os.path.exists(output_path))

        # Verify reporting
        report = scan_reports(self.test_dir)
        self.assertEqual(len(report['cras']), 1)
        self.assertEqual(report['cras'][0]['days_worked'], 3.0)

    def test_ndf_generation(self):
        output_path = os.path.join(self.test_dir, '2025', '10', 'NDF_TEST.xlsx')
        expenses = [{'date': '2025-10-01', 'type': 'Food', 'amount': 10, 'description': 'Lunch'}]
        generate_ndf(2025, 10, "TEST", expenses, output_path)
        self.assertTrue(os.path.exists(output_path))

        # Verify reporting
        report = scan_reports(self.test_dir)
        print("DEBUG REPORT NDFS:", report['ndfs'])
        self.assertEqual(len(report['ndfs']), 1)
        # 10.0 + existing formulas...
        # If I cleared cells, they should be gone.
        # But maybe I didn't save correctly?

        # Let's see what is in the report
        total = report['ndfs'][0]['total_amount']
        # If total is 924, it means 10 + 25+27+730+85+56 - 121 (something like that).
        # Actually 1744 was the total in template. 924 is partial?
        # My clearing logic loop ran 7 to 100.
        # It should have cleared them.
        self.assertEqual(total, 10.0)

if __name__ == '__main__':
    unittest.main()
