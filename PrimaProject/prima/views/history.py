from django.shortcuts import render

from prima.models import Execution


def history(request):
    executions = Execution.objects.all().order_by("-created_at")
    return render(request, "history.html", {"executions": executions})