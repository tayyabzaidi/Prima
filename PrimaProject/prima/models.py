from django.db import models

class Execution(models.Model):
    STATUS_CHOICES = (
        ("PENDING", "Pending"),
        ("SUCCESS", "Success"),
        ("FAILED", "Failed"),
    )

    input_file = models.FileField(upload_to="inputs/")
    output_file = models.FileField(upload_to="outputs/", null=True, blank=True)

    status = models.CharField(max_length=10, choices=STATUS_CHOICES, default="PENDING")

    input_rows = models.IntegerField(null=True, blank=True)
    output_rows = models.IntegerField(null=True, blank=True)

    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        app_label = "prima"