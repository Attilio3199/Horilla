from django.db import migrations, models


class Migration(migrations.Migration):
    dependencies = [("payroll", "0006_rename_course_dictionary")]

    operations = [
        migrations.CreateModel(
            name="PayrollIdentityMapping",
            fields=[
                ("id", models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name="ID")),
                ("badge_id", models.CharField(max_length=50, unique=True)),
                ("codice_paghe", models.CharField(max_length=64, unique=True)),
            ],
        ),
    ]
