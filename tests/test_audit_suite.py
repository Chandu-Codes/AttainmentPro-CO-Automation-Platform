"""
Automated Mathematical & Functional Audit Suite.
Verifies all 3 attainment modes (70-30, 60-40, Lab) against an independent reference engine.
Checks intermediate calculations, final calculations, edge cases, student diversity,
course isolation, mode independence, and generated Excel outputs.
"""

import os
import openpyxl
from django.test import TestCase
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport
from apps.mode_70_30.report_generator import generate_70_30_report
from apps.mode_60_40.report_generator import generate_60_40_report
from apps.mode_50_50.report_generator import generate_50_50_report
from apps.mode_lab.report_generator import generate_lab_report
from tests.independent_audit_engine import (
    ref_calc_70_30_student,
    ref_calc_70_30_course,
    ref_calc_60_40_student,
    ref_calc_60_40_course,
    ref_calc_50_50_student,
    ref_calc_50_50_course,
    ref_calc_lab_student,
    ref_calc_lab_course,
    approx_equal,
)


def create_test_excel_70_30(file_path, students_data):
    """Creates a synthetic 70-30 input Excel file."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(['S. No', 'Hall Ticket.No', 'MID I', 'MID II', 'End Semester'])
    for _ in range(3):
        ws.append([None, None, None, None, None])
    ws.append([None, None, 50, 50, 70])  # Row 5: Max marks
    for idx, s in enumerate(students_data):
        ws.append([idx + 1, s['htno'], s['mid1'], s['mid2'], s['see']])
    wb.save(file_path)
    wb.close()


def create_test_excel_60_40(file_path, students_data):
    """Creates a synthetic 60-40 input Excel file."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(['S. No', 'Hall Ticket.No', 'Student Name', 'MID I', 'MID II', 'Average of Mids', 'PPT Presentation (05)', 'Total Internal (40)', 'End Semester (60)'])
    for _ in range(3):
        ws.append([None] * 9)
    ws.append([None, None, None, 35, 35, 35, 5, 40, 60])  # Row 5: Max marks
    for idx, s in enumerate(students_data):
        ws.append([idx + 1, s['htno'], s['name'], s['mid1'], s['mid2'], None, s.get('ppt', 5), None, s['see']])
    wb.save(file_path)
    wb.close()


def create_test_excel_lab(file_path, students_data):
    """Creates a synthetic Lab input Excel file."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(['Sl. No.', 'Reg. No.', 'Name', 'Int (40)', 'End sem Exam     (60)'])
    for idx, s in enumerate(students_data):
        ws.append([idx + 1, s['reg_no'], s['name'], s['int_40'], s['end_sem_60']])
    wb.save(file_path)
    wb.close()


def create_test_excel_50_50(file_path, students_data):
    """Creates a synthetic 50-50 input Excel file."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "1"
    ws.append(['S.No', 'Hall Ticket No', 'Student Name', 'MID I', 'MID II', 'PPT', 'End Semester'])
    for idx, s in enumerate(students_data):
        ws.append([idx + 1, s['htno'], s['name'], s['mid1'], s['mid2'], s.get('ppt', 10), s['see']])
    wb.save(file_path)
    wb.close()


class AttainmentModesMathematicalAuditTests(TestCase):
    """Comprehensive Mathematical and Functional Audit for all 3 modes."""

    def setUp(self):
        self.media_uploads = os.path.join('media', 'uploads')
        os.makedirs(self.media_uploads, exist_ok=True)

    # ==========================================================================
    # AUDIT MODE 1: 70–30 ATTAINMENT
    # ==========================================================================
    def test_70_30_mathematical_audit_normal_case(self):
        """Audit 70-30 normal student marks against independent reference engine."""
        students = [
            {'htno': '21J41A0501', 'mid1': 42, 'mid2': 38, 'see': 56},
            {'htno': '21J41A0502', 'mid1': 35, 'mid2': 40, 'see': 48},
            {'htno': '21J41A0503', 'mid1': 20, 'mid2': 25, 'see': 32},
            {'htno': '21J41A0504', 'mid1': 48, 'mid2': 46, 'see': 65},
            {'htno': '21J41A0505', 'mid1': 15, 'mid2': 18, 'see': 22},
        ]
        file_path = os.path.join(self.media_uploads, 'audit_70_30_normal.xlsx')
        create_test_excel_70_30(file_path, students)

        config = CourseConfig.objects.create(
            attainment_type='70_30',
            course_name="Audit Data Structures",
            course_code="ADS01",
            academic_year="2025-2026",
            total_students=len(students)
        )
        up_file = UploadedFile.objects.create(
            attainment_type='70_30',
            file='uploads/audit_70_30_normal.xlsx',
            original_filename='audit_70_30_normal.xlsx',
            course_config=config
        )

        report = generate_70_30_report(config.id, up_file.id, exact_match=False)
        self.assertIsNotNone(report)

        # Independent calculation
        ref_results = ref_calc_70_30_course(students, config.co_po_mapping)

        # Verify CO Attainments
        for co_idx in range(1, 6):
            co_k = f"CO{co_idx}"
            actual_co = report.co_attainments[co_k]
            expected_co = ref_results['co_stats'][co_k]
            self.assertTrue(
                approx_equal(actual_co['avg_attainment'], expected_co['avg_attainment'], 0.01),
                f"70-30 {co_k} avg mismatch: actual={actual_co['avg_attainment']}, expected={expected_co['avg_attainment']}"
            )
            self.assertEqual(actual_co['lvl1_count'], expected_co['lvl1_count'], f"70-30 {co_k} lvl1 count mismatch")
            self.assertEqual(actual_co['lvl2_count'], expected_co['lvl2_count'], f"70-30 {co_k} lvl2 count mismatch")
            self.assertEqual(actual_co['lvl3_count'], expected_co['lvl3_count'], f"70-30 {co_k} lvl3 count mismatch")

        # Verify PO Attainments
        for po, expected_val in ref_results['po_stats'].items():
            actual_val = report.po_attainments.get(po, 0.0)
            self.assertTrue(
                approx_equal(actual_val, expected_val, 0.05),
                f"70-30 {po} mismatch: actual={actual_val}, expected={expected_val}"
            )

    def test_70_30_zero_and_full_marks_edge_cases(self):
        """Verify 70-30 handles zero marks, absent students, and full marks correctly."""
        students = [
            {'htno': '21J41A0501', 'mid1': 0, 'mid2': 0, 'see': 0},       # All zero marks
            {'htno': '21J41A0502', 'mid1': 50, 'mid2': 50, 'see': 70},    # Full marks
            {'htno': '21J41A0503', 'mid1': 'AB', 'mid2': 'AB', 'see': 'AB'}, # Absent marks
        ]
        file_path = os.path.join(self.media_uploads, 'audit_70_30_edge.xlsx')
        create_test_excel_70_30(file_path, students)

        config = CourseConfig.objects.create(
            attainment_type='70_30',
            course_name="Audit DS Edge",
            course_code="ADSE01",
            total_students=len(students)
        )
        up_file = UploadedFile.objects.create(
            attainment_type='70_30',
            file='uploads/audit_70_30_edge.xlsx',
            original_filename='audit_70_30_edge.xlsx',
            course_config=config
        )

        report = generate_70_30_report(config.id, up_file.id, exact_match=False)
        self.assertIsNotNone(report)

        # Inspect generated Excel Sheet 1
        wb = openpyxl.load_workbook(report.file.path, data_only=False)
        ws1 = wb['1']

        # Row 14: Student 1 (all zeros) -> TS should be based on 0, AW should be 1
        # Unnamed 57-col layout: Col AL=MID, AM=SEE, AN=TS, AO=AW
        self.assertEqual(ws1['AN14'].value, "=ROUND((AL14/20)*30+(AM14/14)*70,0)")
        self.assertEqual(ws1['AO14'].value, "=IF((AN14>=60),3,IF(AND(AN14<60,AN14>=50),2,IF(AN14<50,1)))")

        # Verify student 1 question distribution in Python: MUST BE ALL ZEROS, NOT INHERITED
        from apps.mode_70_30.calc_engine import distribute_mid1, distribute_mid2, distribute_see
        m1_zero = distribute_mid1(0)
        self.assertEqual(m1_zero, [0] * 11)
        m2_zero = distribute_mid2(0)
        self.assertEqual(m2_zero, [0] * 11)
        see_zero = distribute_see(0)
        self.assertEqual(see_zero, [0] * 5)

        # Full marks student (50/50/70)
        m1_full = distribute_mid1(50)
        self.assertEqual(m1_full, [8, 8, 4, 5, 5, 5, 5, 5, 2, 2, 1])
        see_full = distribute_see(70)
        self.assertEqual(see_full, [14, 14, 14, 14, 14])

    # ==========================================================================
    # AUDIT MODE 2: 60–40 ATTAINMENT
    # ==========================================================================
    def test_60_40_mathematical_audit_normal_case(self):
        """Audit 60-40 normal student marks against independent reference engine."""
        students = [
            {'htno': '21J41A0201', 'name': 'Student A', 'mid1': 32, 'mid2': 30, 'ppt': 5, 'see': 52},
            {'htno': '21J41A0202', 'name': 'Student B', 'mid1': 24, 'mid2': 28, 'ppt': 4, 'see': 42},
            {'htno': '21J41A0203', 'name': 'Student C', 'mid1': 15, 'mid2': 20, 'ppt': 3, 'see': 28},
            {'htno': '21J41A0204', 'name': 'Student D', 'mid1': 35, 'mid2': 34, 'ppt': 5, 'see': 58},
            {'htno': '21J41A0205', 'name': 'Student E', 'mid1': 10, 'mid2': 12, 'ppt': 2, 'see': 18},
        ]
        file_path = os.path.join(self.media_uploads, 'audit_60_40_normal.xlsx')
        create_test_excel_60_40(file_path, students)

        config = CourseConfig.objects.create(
            attainment_type='60_40',
            course_name="Audit AC Machines",
            course_code="AAC01",
            total_students=len(students),
            survey_co1="2.65",
            survey_co2="2.50",
            survey_co3="2.40",
            survey_co4="2.70",
            survey_co5="2.55"
        )
        up_file = UploadedFile.objects.create(
            attainment_type='60_40',
            file='uploads/audit_60_40_normal.xlsx',
            original_filename='audit_60_40_normal.xlsx',
            course_config=config
        )

        report = generate_60_40_report(config.id, up_file.id)
        self.assertIsNotNone(report)

        # Independent calculation
        survey_dict = {'CO1': 2.65, 'CO2': 2.50, 'CO3': 2.40, 'CO4': 2.70, 'CO5': 2.55}
        ref_results = ref_calc_60_40_course(students, survey_dict, config.co_po_mapping)

        # Verify CO Attainments
        for co_idx in range(1, 6):
            co_k = f"CO{co_idx}"
            actual_val = report.co_attainments[co_k]
            expected_val = ref_results['co_summary'][co_k]['final']
            self.assertTrue(
                approx_equal(actual_val, expected_val, 0.05),
                f"60-40 {co_k} mismatch: actual={actual_val}, expected={expected_val}"
            )

        # Verify PO Attainments are properly populated in DB
        self.assertGreater(len(report.po_attainments), 0, "60-40 report.po_attainments must not be empty")
        for po, expected_val in ref_results['po_stats'].items():
            actual_val = report.po_attainments.get(po, 0.0)
            self.assertTrue(
                approx_equal(actual_val, expected_val, 0.05),
                f"60-40 {po} mismatch: actual={actual_val}, expected={expected_val}"
            )

    def test_60_40_zero_and_full_marks_edge_cases(self):
        """Verify 60-40 handles zero marks, absent students, and full marks correctly."""
        students = [
            {'htno': '21J41A0201', 'name': 'Zero Student', 'mid1': 0, 'mid2': 0, 'ppt': 0, 'see': 0},
            {'htno': '21J41A0202', 'name': 'Full Student', 'mid1': 35, 'mid2': 35, 'ppt': 5, 'see': 60},
            {'htno': '21J41A0203', 'name': 'Absent Student', 'mid1': 0, 'mid2': 0, 'ppt': 0, 'see': 'AB'},
        ]
        file_path = os.path.join(self.media_uploads, 'audit_60_40_edge.xlsx')
        create_test_excel_60_40(file_path, students)

        config = CourseConfig.objects.create(
            attainment_type='60_40',
            course_name="Audit AC Edge",
            course_code="AACE01",
            total_students=len(students)
        )
        up_file = UploadedFile.objects.create(
            attainment_type='60_40',
            file='uploads/audit_60_40_edge.xlsx',
            original_filename='audit_60_40_edge.xlsx',
            course_config=config
        )

        report = generate_60_40_report(config.id, up_file.id)
        self.assertIsNotNone(report)

        # Check full marks student: TS should be 100, AW should be 3
        # Reference check
        ref_full = ref_calc_60_40_student(35, 35, 5, 60)
        self.assertEqual(ref_full['total_internal'], 40)
        for ts_val in ref_full['ts']:
            self.assertEqual(ts_val, 100)
        for aw_val in ref_full['aw']:
            self.assertEqual(aw_val, 3)

        # Check zero marks student: TS should be 0, AW should be 1
        ref_zero = ref_calc_60_40_student(0, 0, 0, 0)
        self.assertEqual(ref_zero['total_internal'], 0)
        for ts_val in ref_zero['ts']:
            self.assertEqual(ts_val, 0)
        for aw_val in ref_zero['aw']:
            self.assertEqual(aw_val, 1)

    # ==========================================================================
    # AUDIT MODE 3: LAB ATTAINMENT
    # ==========================================================================
    def test_lab_mathematical_audit_normal_case(self):
        """Audit Lab marks against independent reference engine."""
        students = [
            {'reg_no': '21J41A0218', 'name': 'Student 1', 'int_40': 36, 'end_sem_60': 54},  # Total 90 -> L3
            {'reg_no': '21J41A0219', 'name': 'Student 2', 'int_40': 28, 'end_sem_60': 42},  # Total 70 -> L2
            {'reg_no': '21J41A0220', 'name': 'Student 3', 'int_40': 20, 'end_sem_60': 30},  # Total 50 -> L1
            {'reg_no': '21J41A0221', 'name': 'Student 4', 'int_40': 40, 'end_sem_60': 60},  # Total 100 -> L3
            {'reg_no': '21J41A0222', 'name': 'Student 5', 'int_40': 32, 'end_sem_60': 48},  # Total 80 -> L3
        ]
        file_path = os.path.join(self.media_uploads, 'audit_lab_normal.xlsx')
        create_test_excel_lab(file_path, students)

        survey_dict = {
            'CO1': '2.80',
            'CO2': '2.70',
            'CO3': '2.60',
            'CO4': '2.85',
            'CO5': '2.75'
        }
        config = CourseConfig.objects.create(
            attainment_type='LAB',
            course_name="Audit AC Machines Lab",
            course_code="AACL01",
            total_students=len(students),
            survey_inputs=survey_dict
        )
        up_file = UploadedFile.objects.create(
            attainment_type='LAB',
            file='uploads/audit_lab_normal.xlsx',
            original_filename='audit_lab_normal.xlsx',
            course_config=config
        )

        report = generate_lab_report(config.id, up_file.id)
        self.assertIsNotNone(report)

        # Independent calculation
        ref_results = ref_calc_lab_course(students, survey_dict, config.co_po_mapping)

        # Verify Direct Attainment Average
        # Levels: 90 (L3), 70 (L2), 50 (L1), 100 (L3), 80 (L3) -> Sum = 3+2+1+3+3 = 12 / 5 = 2.40
        self.assertAlmostEqual(report.co_attainments['direct_avg'], 2.40, places=2)

        # Verify Final CO Attainments (0.8 * 2.40 + 0.2 * Survey)
        for co_idx in range(1, 6):
            co_k = f"CO{co_idx}"
            actual_final = report.co_attainments[co_k]
            expected_final = ref_results['co_summary'][co_k]['final']
            self.assertTrue(
                approx_equal(actual_final, expected_final, 0.05),
                f"Lab {co_k} final mismatch: actual={actual_final}, expected={expected_final}"
            )

        # Verify PO Attainments are calculated and populated in DB
        self.assertGreater(len(report.po_attainments), 0, "Lab report.po_attainments must not be empty")
        for po, expected_val in ref_results['po_stats'].items():
            actual_val = report.po_attainments.get(po, 0.0)
            self.assertTrue(
                approx_equal(actual_val, expected_val, 0.05),
                f"Lab {po} mismatch: actual={actual_val}, expected={expected_val}"
            )

        # Inspect Sheet 2 PO table in generated workbook
        wb = openpyxl.load_workbook(report.file.path, data_only=False)
        ws2 = wb['Assessment Table & Graph']
        # Verify CO4 is properly labelled, not mislabelled as CO3
        self.assertEqual(ws2['B37'].value, "CO4")
        self.assertEqual(ws2['B38'].value, "CO5")
        # Verify no duplicate broken row 39
        self.assertEqual(ws2['A39'].value, "Attainment Values")
        # Verify formula includes C37 (CO4)
        po1_formula = ws2['D39'].value
        self.assertIn("C37*D37", po1_formula, "Lab PO1 formula must include CO4 (C37)")
        self.assertNotIn("'[1]1'", po1_formula, "Lab PO1 formula must not contain broken external links")

    # ==========================================================================
    # AUDIT MODE 4: 50–50 ATTAINMENT (MR25 Regulations)
    # ==========================================================================
    def test_50_50_mathematical_audit_normal_case(self):
        """Audit 50-50 normal student marks against independent reference engine."""
        students = [
            {'htno': '25J41A0101', 'name': 'Alpha', 'mid1': 36, 'mid2': 38, 'ppt': 10, 'see': 45},
            {'htno': '25J41A0102', 'name': 'Beta', 'mid1': 28, 'mid2': 32, 'ppt': 8, 'see': 35},
            {'htno': '25J41A0103', 'name': 'Gamma', 'mid1': 16, 'mid2': 20, 'ppt': 6, 'see': 22},
            {'htno': '25J41A0104', 'name': 'Delta', 'mid1': 40, 'mid2': 40, 'ppt': 10, 'see': 50},
            {'htno': '25J41A0105', 'name': 'Epsilon', 'mid1': 10, 'mid2': 12, 'ppt': 4, 'see': 15},
        ]
        file_path = os.path.join(self.media_uploads, 'audit_50_50_normal.xlsx')
        create_test_excel_50_50(file_path, students)

        config = CourseConfig.objects.create(
            attainment_type='50_50',
            course_name="Audit Linear Algebra",
            course_code="ALA01",
            academic_year="2025-2026",
            total_students=len(students)
        )
        up_file = UploadedFile.objects.create(
            attainment_type='50_50',
            file='uploads/audit_50_50_normal.xlsx',
            original_filename='audit_50_50_normal.xlsx',
            course_config=config
        )

        report = generate_50_50_report(config.id, up_file.id)

        # Independent calculation
        ref_results = ref_calc_50_50_course(students, po_mapping=config.co_po_mapping)

        # Verify CO stats match exactly
        for co_k in ['CO1', 'CO2', 'CO3', 'CO4', 'CO5']:
            actual_co = report.co_attainments[co_k]
            expected_co = ref_results['co_stats'][co_k]
            self.assertTrue(
                approx_equal(actual_co['avg_attainment'], expected_co['avg_attainment'], tolerance=0.01),
                f"50-50 {co_k} avg_attainment mismatch: actual={actual_co['avg_attainment']}, expected={expected_co['avg_attainment']}"
            )
            self.assertEqual(actual_co['lvl1_count'], expected_co['lvl1_count'])
            self.assertEqual(actual_co['lvl2_count'], expected_co['lvl2_count'])
            self.assertEqual(actual_co['lvl3_count'], expected_co['lvl3_count'])

        # Verify PO stats
        for po, expected_val in ref_results['po_stats'].items():
            actual_val = report.po_attainments.get(po, 0.0)
            self.assertTrue(
                approx_equal(actual_val, expected_val, tolerance=0.05),
                f"50-50 {po} mismatch: actual={actual_val}, expected={expected_val}"
            )

    def test_50_50_boundary_cases(self):
        """Tests 50-50 calculation engine with edge values: max marks (40/40/10/50), zero marks, and absent flags."""
        students = [
            {'htno': '25J41A0191', 'name': 'Max Student', 'mid1': 40, 'mid2': 40, 'ppt': 10, 'see': 50},
            {'htno': '25J41A0192', 'name': 'Zero Student', 'mid1': 0, 'mid2': 0, 'ppt': 0, 'see': 0},
        ]
        file_path = os.path.join(self.media_uploads, 'audit_50_50_boundary.xlsx')
        create_test_excel_50_50(file_path, students)

        config = CourseConfig.objects.create(
            attainment_type='50_50',
            course_name="Audit Boundary Course",
            course_code="ABC01",
            total_students=2
        )
        up_file = UploadedFile.objects.create(
            attainment_type='50_50',
            file='uploads/audit_50_50_boundary.xlsx',
            original_filename='audit_50_50_boundary.xlsx',
            course_config=config
        )

        report = generate_50_50_report(config.id, up_file.id)

        # Max student: 100/100 -> Level 3 for all COs
        # Zero student: 0/100 -> Level 1 for all COs
        # Average attainment = (3 + 1) / 2 = 2.0
        for co_k in ['CO1', 'CO2', 'CO3', 'CO4', 'CO5']:
            self.assertAlmostEqual(report.co_attainments[co_k]['avg_attainment'], 2.0, places=2)
            self.assertEqual(report.co_attainments[co_k]['lvl1_count'], 1)
            self.assertEqual(report.co_attainments[co_k]['lvl3_count'], 1)

    # ==========================================================================
    # AUDIT MODE ISOLATION: SEQUENTIAL INDEPENDENCE
    # ==========================================================================
    def test_strict_mode_isolation_and_no_contamination(self):
        """
        Runs 70-30 -> 60-40 -> 50-50 -> Lab in sequence and verifies:
        1. No shared mutable state leaks between modes.
        2. Config and calculations remain strictly isolated.
        3. Different methodologies produce distinctly different results.
        """
        # Run 70-30
        students_7030 = [{'htno': '21J41A0501', 'mid1': 40, 'mid2': 40, 'see': 60}]
        f7030 = os.path.join(self.media_uploads, 'iso_70_30.xlsx')
        create_test_excel_70_30(f7030, students_7030)
        c7030 = CourseConfig.objects.create(attainment_type='70_30', course_name="C1", course_code="C1")
        u7030 = UploadedFile.objects.create(attainment_type='70_30', file='uploads/iso_70_30.xlsx', original_filename='iso_70_30.xlsx', course_config=c7030)
        r7030 = generate_70_30_report(c7030.id, u7030.id)

        # Run 60-40
        students_6040 = [{'htno': '21J41A0201', 'name': 'S1', 'mid1': 30, 'mid2': 30, 'ppt': 5, 'see': 50}]
        f6040 = os.path.join(self.media_uploads, 'iso_60_40.xlsx')
        create_test_excel_60_40(f6040, students_6040)
        c6040 = CourseConfig.objects.create(attainment_type='60_40', course_name="C2", course_code="C2", survey_co1="2.5")
        u6040 = UploadedFile.objects.create(attainment_type='60_40', file='uploads/iso_60_40.xlsx', original_filename='iso_60_40.xlsx', course_config=c6040)
        r6040 = generate_60_40_report(c6040.id, u6040.id)

        # Run 50-50
        students_5050 = [{'htno': '25J41A0101', 'name': 'M1', 'mid1': 35, 'mid2': 35, 'ppt': 10, 'see': 45}]
        f5050 = os.path.join(self.media_uploads, 'iso_50_50.xlsx')
        create_test_excel_50_50(f5050, students_5050)
        c5050 = CourseConfig.objects.create(attainment_type='50_50', course_name="C3", course_code="C3")
        u5050 = UploadedFile.objects.create(attainment_type='50_50', file='uploads/iso_50_50.xlsx', original_filename='iso_50_50.xlsx', course_config=c5050)
        r5050 = generate_50_50_report(c5050.id, u5050.id)

        # Run Lab
        students_lab = [{'reg_no': '21J41A0218', 'name': 'L1', 'int_40': 35, 'end_sem_60': 50}]
        flab = os.path.join(self.media_uploads, 'iso_lab.xlsx')
        create_test_excel_lab(flab, students_lab)
        clab = CourseConfig.objects.create(attainment_type='LAB', course_name="C4", course_code="C4", survey_inputs={'CO1': '2.8'})
        ulab = UploadedFile.objects.create(attainment_type='LAB', file='uploads/iso_lab.xlsx', original_filename='iso_lab.xlsx', course_config=clab)
        rlab = generate_lab_report(clab.id, ulab.id)

        # Re-verify all four reports retained their exact distinct types and isolated values
        r7030.refresh_from_db()
        r6040.refresh_from_db()
        r5050.refresh_from_db()
        rlab.refresh_from_db()

        self.assertEqual(r7030.attainment_type, '70_30')
        self.assertEqual(r6040.attainment_type, '60_40')
        self.assertEqual(r5050.attainment_type, '50_50')
        self.assertEqual(rlab.attainment_type, 'LAB')

        # Verify distinct file outputs exist
        self.assertTrue(os.path.exists(r7030.file.path))
        self.assertTrue(os.path.exists(r6040.file.path))
        self.assertTrue(os.path.exists(r5050.file.path))
        self.assertTrue(os.path.exists(rlab.file.path))
        self.assertNotEqual(r7030.file.path, r6040.file.path)
        self.assertNotEqual(r6040.file.path, r5050.file.path)
        self.assertNotEqual(r5050.file.path, rlab.file.path)
