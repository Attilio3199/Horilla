"""Gli import riconoscono gli abbinamenti anche senza creare dipendenti."""

from django.db import IntegrityError, transaction
from django.test import TestCase

from employee.models import Employee
from payroll.models.models import PayrollIdentityMapping
from payroll.services.identity import (
    known_payroll_codes,
    resolve_badge_id,
    resolve_payroll_code,
)


class PayrollIdentityMappingTests(TestCase):
    def setUp(self):
        PayrollIdentityMapping.objects.create(
            badge_id="000004", codice_paghe="10321003406"
        )

    def test_mapping_resolves_both_directions_without_employee(self):
        self.assertEqual(resolve_badge_id("10321003406"), "000004")
        self.assertEqual(resolve_payroll_code("000004"), "10321003406")
        self.assertFalse(Employee.objects.exists())

    def test_corpo_recognizes_mappings_and_employees(self):
        Employee.objects.bulk_create([Employee(
            employee_first_name="Test", email="mapping@example.com", phone="000",
            badge_id="S001", codice_paghe="10322000100",
        )])
        self.assertEqual(
            known_payroll_codes({"10321003406", "10322000100", "unknown"}),
            {"10321003406", "10322000100"},
        )

    def test_employee_identity_takes_priority_over_temporary_mapping(self):
        Employee.objects.bulk_create([Employee(
            employee_first_name="Test", email="priority@example.com", phone="000",
            badge_id="000004", codice_paghe="10321009999",
        )])
        self.assertEqual(resolve_payroll_code("000004"), "10321009999")
        Employee.objects.update(badge_id="BNEW", codice_paghe="10321003406")
        self.assertEqual(resolve_badge_id("10321003406"), "BNEW")

    def test_unknown_identity_still_requires_manual_mapping(self):
        self.assertIsNone(resolve_badge_id("unknown"))
        self.assertIsNone(resolve_payroll_code("unknown"))
        self.assertIsNone(resolve_badge_id(None))
        self.assertIsNone(resolve_payroll_code(None))

    def test_database_rejects_ambiguous_mappings(self):
        for badge, code in [("000004", "another"), ("another", "10321003406")]:
            with self.subTest(badge=badge, code=code):
                with self.assertRaises(IntegrityError), transaction.atomic():
                    PayrollIdentityMapping.objects.create(badge_id=badge, codice_paghe=code)
