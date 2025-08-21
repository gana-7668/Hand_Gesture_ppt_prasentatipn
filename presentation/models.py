import os

from django.db import models


def presentation_upload_path(instance, filename):
    # Get the file extension
    ext = filename.split('.')[-1]
    # Create a new filename with the title
    new_filename = f"{instance.title}.{ext}"
    # Return the upload path
    return os.path.join('presentations', new_filename)

class Presentation(models.Model):
    title = models.CharField(max_length=200)
    file = models.FileField(upload_to=presentation_upload_path)
    uploaded_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return self.title

    def delete(self, *args, **kwargs):
        # Delete the file when the model instance is deleted
        if self.file:
            if os.path.isfile(self.file.path):
                os.remove(self.file.path)
        super().delete(*args, **kwargs)
