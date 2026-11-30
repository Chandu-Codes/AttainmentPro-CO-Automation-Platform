"""
Comprehensive Test Suite for ML, AI, RAG, and Bloom's Taxonomy Modules.
Verifies unsupervised K-Means clustering, predictive risk modeling, anomaly scanning,
Continuous Quality Improvement (CQI) generation, and RAG Copilot capabilities.
"""

from django.test import TestCase, Client
from django.urls import reverse
from django.contrib.auth.models import User
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport

from apps.ml_engine.clustering import perform_cohort_clustering
from apps.ml_engine.risk_predictor import predict_student_risk
from apps.ml_engine.anomaly_detector import detect_grading_anomalies
from apps.ml_engine.ml_service import generate_comprehensive_ml_insights

from apps.ai_engine.cqi_generator import generate_cqi_action_plan
from apps.ai_engine.rag_copilot import ask_course_copilot
from apps.ai_engine.blooms_classifier import classify_question_text


class MachineLearningEngineTests(TestCase):
    """Unit tests for ML clustering, risk evaluation, and anomaly scanning."""

    def test_cohort_clustering_normal(self):
        # 8 synthetic students: 2 high, 2 medium-high, 2 borderline, 2 low
        features = [
            [85, 90, 88, 92, 86],
            [90, 85, 92, 88, 91],
            [68, 72, 70, 75, 71],
            [72, 69, 74, 70, 73],
            [54, 52, 55, 53, 56],
            [51, 55, 52, 54, 53],
            [35, 40, 38, 42, 36],
            [38, 35, 40, 36, 39],
        ]
        identifiers = [{'id': i+1, 'roll_no': f'21J41A05{i+1:02d}', 'name': f'Student {i+1}'} for i in range(8)]

        res = perform_cohort_clustering(features, identifiers, n_clusters=4)

        self.assertEqual(res['total_students'], 8)
        self.assertEqual(len(res['scatter_points']), 8)
        self.assertGreaterEqual(len(res['cohort_summary']), 2)

        # Check that 2D PCA points have 'x' and 'y' floats
        for pt in res['scatter_points']:
            self.assertIn('x', pt)
            self.assertIn('y', pt)
            self.assertIn('persona', pt)
            self.assertIn('persona_title', pt)
            self.assertIn(pt['persona'], ['advanced', 'core', 'borderline', 'at_risk'])

    def test_cohort_clustering_small_dataset_edge_case(self):
        # Single student should not crash K-Means
        features = [[75, 80, 78, 82, 79]]
        identifiers = [{'id': 1, 'roll_no': '21J41A0501', 'name': 'Only Student'}]
        res = perform_cohort_clustering(features, identifiers, n_clusters=4)

        self.assertEqual(res['total_students'], 1)
        self.assertEqual(len(res['scatter_points']), 1)

    def test_risk_predictor_classification(self):
        students = [
            # High risk student (Level 1 in multiple COs, low marks)
            {'hall_ticket': 'HT01', 'name': 'Struggling Student', 'co1_ts': 35, 'co2_ts': 40, 'co3_ts': 38, 'co4_ts': 42, 'co5_ts': 36},
            # Borderline student
            {'hall_ticket': 'HT02', 'name': 'Borderline Student', 'co1_ts': 52, 'co2_ts': 54, 'co3_ts': 49, 'co4_ts': 55, 'co5_ts': 53},
            # Low risk student (High Level 3)
            {'hall_ticket': 'HT03', 'name': 'Excelling Student', 'co1_ts': 85, 'co2_ts': 90, 'co3_ts': 88, 'co4_ts': 92, 'co5_ts': 86},
        ]
        res = predict_student_risk(students)

        self.assertEqual(res['summary']['total'], 3)
        self.assertEqual(res['summary']['high_risk'], 1)
        self.assertEqual(res['summary']['moderate_risk'], 1)
        self.assertEqual(res['summary']['low_risk'], 1)

        # HT01 must be flagged with High Risk and weakest CO identified
        high_risk_st = [s for s in res['at_risk_students'] if s['hall_ticket'] == 'HT01'][0]
        self.assertEqual(high_risk_st['risk_category'], 'High Risk')
        self.assertEqual(high_risk_st['weakest_co'], 'CO1')

    def test_anomaly_detector(self):
        students = [
            # Severe internal divergence (48 in MID-1, 10 in MID-2)
            {'hall_ticket': 'ANOM01', 'name': 'Swing Student', 'mid1': 48, 'mid2': 10, 'see': 45},
            # Mark exceeding permitted maximum (mid1 = 55 out of 50)
            {'hall_ticket': 'ANOM02', 'name': 'Overflow Student', 'mid1': 55, 'mid2': 30, 'see': 40},
            # Normal student
            {'hall_ticket': 'NORM01', 'name': 'Regular Student', 'mid1': 35, 'mid2': 38, 'see': 50},
        ]
        res = detect_grading_anomalies(students)
        self.assertGreaterEqual(res['total_anomalies'], 2)
        flagged_hts = [a['hall_ticket'] for a in res['anomalies']]
        self.assertIn('ANOM01', flagged_hts)
        self.assertIn('ANOM02', flagged_hts)
        self.assertNotIn('NORM01', flagged_hts)


class ArtificialIntelligenceAndRAGTests(TestCase):
    """Unit tests for AI CQI generation, RAG Copilot, and Bloom's Taxonomy classification."""

    def test_blooms_taxonomy_classifier(self):
        # L1: Remember
        q1 = classify_question_text("Define an operating system and state three primary functions.")
        self.assertEqual(q1['level'], 'L1')
        self.assertEqual(q1['level_name'], 'Remembering')

        # L3: Apply
        q2 = classify_question_text("Compute the discrete Fourier transform and apply the shift theorem.")
        self.assertEqual(q2['level'], 'L3')
        self.assertEqual(q2['level_name'], 'Applying')

        # L4: Analyze
        q3 = classify_question_text("Compare and contrast bubble sort and quicksort in terms of time complexity.")
        self.assertEqual(q3['level'], 'L4')
        self.assertEqual(q3['level_name'], 'Analyzing')

        # L6: Create
        q4 = classify_question_text("Design an optimal fault-tolerant power distribution grid.")
        self.assertEqual(q4['level'], 'L6')
        self.assertEqual(q4['level_name'], 'Creating')

    def test_cqi_action_plan_generation(self):
        co_attainments = {
            'CO1': 2.45,
            'CO2': 2.10,
            'CO3': 1.65, # Below target 2.0
            'CO4': 1.80, # Below target 2.0
            'CO5': 2.30,
        }
        po_attainments = {'PO-1': 2.2, 'PO-2': 2.0, 'PO-3': 1.6}

        cqi = generate_cqi_action_plan(
            course_name="Data Structures",
            course_code="A0509",
            co_attainments=co_attainments,
            po_attainments=po_attainments,
            target_threshold=2.0
        )

        self.assertEqual(cqi['course_code'], 'A0509')
        self.assertEqual(cqi['weak_cos_count'], 2)
        self.assertIn("Continuous Quality Improvement", cqi['cqi_markdown'])
        self.assertIn("CO3", cqi['cqi_markdown'])
        self.assertIn("CO4", cqi['cqi_markdown'])

    def test_rag_copilot_course_qa(self):
        report_data = {
            'config': {
                'course_name': 'Data Structures',
                'course_code': 'A0509',
                'academic_year': '2025-2026',
                'total_students': 60
            },
            'attainment_type': '70_30',
            'co_attainments': {'CO1': 2.5, 'CO2': 2.3, 'CO3': 1.5, 'CO4': 2.1, 'CO5': 2.6},
            'po_attainments': {'PO-1': 2.4, 'PO-2': 2.2, 'PO-3': 1.6},
            'ml_insights': {
                'risk_analysis': {
                    'summary': {'high_risk': 4, 'moderate_risk': 8, 'low_risk': 48},
                    'at_risk_students': [
                        {'hall_ticket': '21J41A0512', 'name': 'Student A', 'weakest_co': 'CO3', 'mean_score': 38.5, 'risk_category': 'High Risk'}
                    ]
                }
            }
        }

        # Query 1: Lowest CO
        q1 = ask_course_copilot("Which CO had the lowest attainment score?", report_data)
        self.assertIn("CO3", q1['answer'])

        # Query 2: Risk candidates
        q2 = ask_course_copilot("List students who need remedial help", report_data)
        self.assertIn("4 High Risk", q2['answer'])


class AIAndMLAPIEndpointsTests(TestCase):
    """Integration tests verifying authenticated REST endpoints."""

    def setUp(self):
        self.client = Client()
        self.user = User.objects.create_user(
            username="faculty_tester",
            email="faculty@test.edu",
            password="SecurePassword123"
        )
        self.client.login(username="faculty_tester", password="SecurePassword123")

        self.config = CourseConfig.objects.create(
            course_name="Machine Learning",
            course_code="CS501",
            attainment_type="70_30",
            total_students=45
        )
        self.up_file = UploadedFile.objects.create(
            attainment_type="70_30",
            file="uploads/fake.xlsx",
            original_filename="fake.xlsx",
            course_config=self.config,
            status="completed"
        )
        self.report = GeneratedReport.objects.create(
            attainment_type="70_30",
            course_config=self.config,
            uploaded_file=self.up_file,
            filename="Machine_Learning.xlsx",
            co_attainments={'CO1': 2.5, 'CO2': 2.2, 'CO3': 1.7, 'CO4': 2.3, 'CO5': 2.4},
            po_attainments={'PO-1': 2.2, 'PO-2': 2.1, 'PO-3': 1.8},
            ml_insights={'clustering': {'num_clusters': 3}},
            ai_insights={'cqi_markdown': 'Initial CQI'}
        )

    def test_api_ai_chat_authenticated(self):
        res = self.client.post(
            reverse('api_ai_chat', args=[self.report.id]),
            data='{"query": "Which CO needs improvement?"}',
            content_type='application/json'
        )
        self.assertEqual(res.status_code, 200)
        data = res.json()
        self.assertEqual(data['status'], 'success')
        self.assertIn('answer', data)

    def test_api_ai_cqi_tune(self):
        res = self.client.post(
            reverse('api_ai_cqi', args=[self.report.id]),
            data='{"target": 2.2}',
            content_type='application/json'
        )
        self.assertEqual(res.status_code, 200)
        data = res.json()
        self.assertEqual(data['status'], 'success')
        self.assertIn('ai_insights', data)
        self.assertEqual(data['ai_insights']['target_threshold'], 2.2)

    def test_api_ai_classify_question(self):
        res = self.client.post(
            reverse('api_ai_classify_question'),
            data='{"question": "Design a relational database schema for a hospital management system."}',
            content_type='application/json'
        )
        self.assertEqual(res.status_code, 200)
        data = res.json()
        self.assertEqual(data['status'], 'success')
        self.assertEqual(data['classification']['level'], 'L6')

    def test_api_ml_insights_endpoint(self):
        res = self.client.get(reverse('api_ml_insights', args=[self.report.id]))
        self.assertEqual(res.status_code, 200)
        data = res.json()
        self.assertEqual(data['status'], 'success')
        self.assertIn('ml_insights', data)
