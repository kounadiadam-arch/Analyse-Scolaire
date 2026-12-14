from django import forms
from django.core.exceptions import ValidationError

TAILLE_MAX_FICHIER = 10 * 1024 * 1024  # 10 Mo


class ImportExcelForm(forms.Form):
    fichier = forms.FileField(
        label="Fichier Excel",
        help_text="Format accepté : .xlsx (10 Mo maximum)",
        widget=forms.ClearableFileInput(attrs={"accept": ".xlsx"}),
    )

    def clean_fichier(self):
        fichier = self.cleaned_data["fichier"]

        if not fichier.name.lower().endswith(".xlsx"):
            raise ValidationError(
                "Seuls les fichiers au format .xlsx sont acceptés."
            )

        if fichier.size > TAILLE_MAX_FICHIER:
            raise ValidationError(
                "Le fichier est trop volumineux (10 Mo maximum)."
            )

        return fichier
