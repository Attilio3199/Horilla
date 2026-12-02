"""Risoluzione degli identificativi per gli import paghe."""

from employee.models import Employee
from payroll.models.models import PayrollIdentityMapping


def resolve_badge_id(codice_paghe):
    if not codice_paghe:
        return None
    employee = Employee.objects.filter(codice_paghe=codice_paghe).first()
    if employee and employee.badge_id:
        return employee.badge_id
    return PayrollIdentityMapping.objects.filter(
        codice_paghe=codice_paghe
    ).values_list("badge_id", flat=True).first()


def resolve_payroll_code(badge_id):
    if not badge_id:
        return None
    employee = Employee.objects.filter(badge_id=badge_id).first()
    if employee and employee.codice_paghe:
        return employee.codice_paghe
    return PayrollIdentityMapping.objects.filter(
        badge_id=badge_id
    ).values_list("codice_paghe", flat=True).first()


def known_payroll_codes(codes):
    """Matricole già riconosciute nel controllo preliminare del corpo busta."""
    return set(
        Employee.objects.filter(codice_paghe__in=codes)
        .values_list("codice_paghe", flat=True)
    ) | set(
        PayrollIdentityMapping.objects.filter(codice_paghe__in=codes)
        .values_list("codice_paghe", flat=True)
    )
