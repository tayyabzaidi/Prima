from django.shortcuts import redirect, render

from prima.models import Execution

def upload_file(request):
    if request.method == "POST":
        file = request.FILES["file"]

        execution = Execution.objects.create(input_file=file)

        return redirect("process_file", execution.id)

    return render(request, "upload.html")
