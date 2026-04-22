# views.py
import csv
import os
from django.shortcuts import render, redirect
from django.conf import settings

from prima.models import Execution
from prima.services.calculation_service import process_file


def process_file_view(request, execution_id):
    execution = Execution.objects.get(id=execution_id)

    try:
        input_path = execution.input_file.path

        # Run calculations
        rows, input_employee_count = process_file(input_path)

        # Save output CSV
        output_filename = f"output_{execution.id}.csv"
        output_path = os.path.join(settings.MEDIA_ROOT, "outputs", output_filename)

        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        fieldnames = ["emp_id", "age", "future_salary", "death_prob", "expected_outflow"]
        with open(output_path, "w", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            for row in rows:
                writer.writerow(row)

        # Update execution
        execution.output_file.name = f"outputs/{output_filename}"
        execution.status = "SUCCESS"
        execution.input_rows = input_employee_count
        execution.output_rows = len(rows)
        execution.save()

    except Exception as e:
        execution.status = "FAILED"
        execution.save()
        print(e)

    return redirect("history")