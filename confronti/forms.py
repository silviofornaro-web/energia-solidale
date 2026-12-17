from calendar import monthrange
from datetime import date

from django import forms
from django.contrib.auth import get_user_model
from django.contrib.auth.forms import UserCreationForm
from django.core.validators import FileExtensionValidator
from django.db import transaction

from .models import ComparisonReport, CustomerArchiveFolder, InviteCode
from . import services


class ItalianDecimalField(forms.DecimalField):
    def to_python(self, value):
        if value in self.empty_values:
            return None
        if isinstance(value, str):
            value = value.strip().replace("€", "").replace("\u20ac", "").replace(" ", "")
            if "," in value and "." in value:
                value = value.replace(".", "").replace(",", ".")
            else:
                value = value.replace(",", ".")
        return super().to_python(value)


class BillUploadForm(forms.Form):
    bill_pdf = forms.FileField(
        label="Bolletta PDF",
        validators=[FileExtensionValidator(["pdf"])],
        widget=forms.ClearableFileInput(attrs={"accept": "application/pdf"}),
    )

    def clean_bill_pdf(self):
        bill_pdf = self.cleaned_data["bill_pdf"]
        if bill_pdf.size > 15 * 1024 * 1024:
            raise forms.ValidationError("Il PDF supera il limite di 15 MB.")
        return bill_pdf


class MultipleFileInput(forms.ClearableFileInput):
    allow_multiple_selected = True


class MultipleFileField(forms.FileField):
    def clean(self, data, initial=None):
        if isinstance(data, (list, tuple)):
            return [super(MultipleFileField, self).clean(item, initial) for item in data]
        return [super().clean(data, initial)]


class ReportSummaryUploadForm(forms.Form):
    report_files = MultipleFileField(
        label="Report confronto Excel",
        validators=[FileExtensionValidator(["xlsx"])],
        widget=MultipleFileInput(attrs={"accept": ".xlsx", "multiple": True}),
    )

    def clean_report_files(self):
        files = self.cleaned_data["report_files"]
        if not files:
            raise forms.ValidationError("Carica almeno un report Excel.")
        if len(files) > 50:
            raise forms.ValidationError("Puoi caricare al massimo 50 report alla volta.")
        for uploaded_file in files:
            if uploaded_file.size > 15 * 1024 * 1024:
                raise forms.ValidationError(f"Il file {uploaded_file.name} supera il limite di 15 MB.")
        return files


class ClientRegistrationForm(UserCreationForm):
    first_name = forms.CharField(label="Nome", max_length=150)
    last_name = forms.CharField(label="Cognome", max_length=150, required=False)
    email = forms.EmailField(label="Email")
    invite_code = forms.CharField(label="Codice invito", max_length=24)

    class Meta(UserCreationForm.Meta):
        model = get_user_model()
        fields = ("first_name", "last_name", "email")

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.fields["password1"].label = "Password"
        self.fields["password2"].label = "Conferma password"

    def clean_email(self):
        email = self.cleaned_data["email"].strip().lower()
        User = get_user_model()
        if User._default_manager.filter(username__iexact=email).exists():
            raise forms.ValidationError("Esiste gia un account associato a questa email.")
        return email

    def clean_invite_code(self):
        raw_code = self.cleaned_data["invite_code"]
        code = InviteCode.normalize_code(raw_code)
        if not code:
            raise forms.ValidationError("Inserisci un codice invito valido.")
        try:
            invite = InviteCode.objects.get(code=code)
        except InviteCode.DoesNotExist:
            raise forms.ValidationError("Codice invito non valido.")
        if invite.used_at or invite.used_by_id:
            raise forms.ValidationError("Questo codice invito e gia stato utilizzato.")
        if not invite.is_active:
            raise forms.ValidationError("Questo codice invito non e attivo.")
        self._invite_code = invite
        return code

    def save(self, commit=True):
        invite = getattr(self, "_invite_code", None)
        if invite is None:
            raise ValueError("Invite code validation did not run.")
        with transaction.atomic():
            locked_invite = InviteCode.objects.select_for_update().get(pk=invite.pk)
            if not locked_invite.is_available:
                raise ValueError("Questo codice invito non e piu disponibile.")
            user = super().save(commit=False)
            user.username = self.cleaned_data["email"].strip().lower()
            user.email = user.username
            user.first_name = self.cleaned_data["first_name"].strip()
            user.last_name = self.cleaned_data["last_name"].strip()
            if commit:
                user.save()
                locked_invite.mark_used(user)
            return user


class CustomerInviteForm(forms.Form):
    customer_name = forms.CharField(label="Nome cliente", max_length=120, required=False)
    customer_phone = forms.CharField(
        label="Numero WhatsApp cliente",
        max_length=30,
        help_text="Puoi inserirlo con o senza prefisso internazionale.",
    )
    whatsapp_ready = forms.BooleanField(
        label="Confermo di avere riaperto WhatsApp Web con il numero corretto prima di generare il codice",
        required=False,
    )

    def clean_customer_phone(self):
        raw_value = str(self.cleaned_data.get("customer_phone") or "").strip()
        digits = "".join(ch for ch in raw_value if ch.isdigit())
        if digits.startswith("00"):
            digits = digits[2:]
        if not digits:
            raise forms.ValidationError("Inserisci il numero WhatsApp del cliente.")
        if not digits.startswith("39"):
            digits = f"39{digits}"
        if len(digits) < 10 or len(digits) > 15:
            raise forms.ValidationError("Inserisci un numero WhatsApp valido.")
        self.cleaned_data["customer_phone_display"] = f"+{digits}"
        return digits

    def clean(self):
        cleaned = super().clean()
        if not cleaned.get("whatsapp_ready"):
            self.add_error("whatsapp_ready", "Riapri WhatsApp Web e conferma prima di generare il codice.")
        return cleaned


class ArchiveFolderForm(forms.ModelForm):
    class Meta:
        model = CustomerArchiveFolder
        fields = ("customer_name", "customer_email", "customer_phone", "notes")
        widgets = {
            "notes": forms.Textarea(attrs={"rows": 4}),
        }
        labels = {
            "customer_name": "Nome cartella",
            "customer_email": "Email cliente (opzionale)",
            "customer_phone": "Telefono cliente (opzionale)",
            "notes": "Note cartella",
        }


class ArchiveFolderCreateForm(ArchiveFolderForm):
    pass


class ArchiveFolderMergeForm(forms.Form):
    source_folder = forms.ModelChoiceField(
        label="Cartella da assorbire",
        queryset=CustomerArchiveFolder.objects.none(),
        empty_label="Seleziona una cartella",
    )

    def __init__(self, *args, target_folder=None, **kwargs):
        super().__init__(*args, **kwargs)
        queryset = CustomerArchiveFolder.objects.order_by("customer_name", "created_at")
        if target_folder is not None:
            queryset = queryset.exclude(pk=target_folder.pk)
        self.fields["source_folder"].queryset = queryset
        self.target_folder = target_folder

    def clean_source_folder(self):
        source_folder = self.cleaned_data["source_folder"]
        if self.target_folder is not None and source_folder.pk == self.target_folder.pk:
            raise forms.ValidationError("Seleziona una cartella diversa da quella aperta.")
        return source_folder


class ArchiveCurrentReportSaveForm(forms.Form):
    existing_folder = forms.ModelChoiceField(
        label="Aggiungi a cartella esistente",
        queryset=CustomerArchiveFolder.objects.none(),
        required=False,
        empty_label="Senza cartella",
    )
    new_folder_name = forms.CharField(
        label="Oppure crea nuova cartella",
        max_length=160,
        required=False,
    )

    def __init__(self, *args, default_folder_name="", **kwargs):
        super().__init__(*args, **kwargs)
        self.fields["existing_folder"].queryset = CustomerArchiveFolder.objects.order_by("customer_name", "created_at")
        self.fields["new_folder_name"].widget.attrs.setdefault("placeholder", "Es. Carmela Muglia")
        if default_folder_name and not self.is_bound and not self.initial.get("new_folder_name"):
            self.initial["new_folder_name"] = default_folder_name

    def clean_new_folder_name(self):
        return CustomerArchiveFolder.normalize_customer_name(self.cleaned_data.get("new_folder_name"))


class ArchiveReportMoveForm(forms.Form):
    destination_folder = forms.ModelChoiceField(
        label="Sposta in cartella",
        queryset=CustomerArchiveFolder.objects.none(),
        required=False,
        empty_label="Senza cartella",
    )

    def __init__(self, *args, current_folder=None, **kwargs):
        super().__init__(*args, **kwargs)
        queryset = CustomerArchiveFolder.objects.order_by("customer_name", "created_at")
        if current_folder is not None:
            queryset = queryset.exclude(pk=current_folder.pk)
        self.fields["destination_folder"].queryset = queryset
        self.fields["destination_folder"].help_text = (
            "Lascia vuoto per tenere il report senza cartella."
            if current_folder is None
            else "Lascia vuoto per togliere il report da questa cartella."
        )


class ArchiveReportForm(forms.ModelForm):
    class Meta:
        model = ComparisonReport
        fields = ("title", "notes")
        widgets = {
            "notes": forms.Textarea(attrs={"rows": 4}),
        }


class ArchiveReportUploadForm(forms.ModelForm):
    report_file = forms.FileField(
        label="File Excel report",
        validators=[FileExtensionValidator(["xlsx"])],
        widget=forms.ClearableFileInput(attrs={"accept": ".xlsx"}),
    )

    class Meta:
        model = ComparisonReport
        fields = ("title", "report_file", "notes")
        widgets = {
            "notes": forms.Textarea(attrs={"rows": 3}),
        }

    def clean_report_file(self):
        uploaded_file = self.cleaned_data["report_file"]
        if uploaded_file.size > 15 * 1024 * 1024:
            raise forms.ValidationError("Il file Excel supera il limite di 15 MB.")
        return uploaded_file


class ArchiveReportReplaceFileForm(forms.Form):
    report_file = forms.FileField(
        label="Nuovo file Excel",
        validators=[FileExtensionValidator(["xlsx"])],
        widget=forms.ClearableFileInput(attrs={"accept": ".xlsx"}),
    )

    def clean_report_file(self):
        uploaded_file = self.cleaned_data["report_file"]
        if uploaded_file.size > 15 * 1024 * 1024:
            raise forms.ValidationError("Il file Excel supera il limite di 15 MB.")
        return uploaded_file


class ConfrontoForm(forms.Form):
    SEGMENTI = [
        ("RESIDENZIALE", "Residenziale"),
        ("MICROBUSINESS", "Microbusiness"),
        ("BUSINESS", "Business"),
        ("CONDOMINIO", "Condominio"),
    ]
    COMMODITIES = [("GAS", "Gas"), ("EE", "Luce")]
    PROVIDERS = [("ILLUMIA", "Illumia"), ("EON", "E.ON"), ("CVE", "CVE")]
    OPERATOR_PROVIDERS = [("ILLUMIA", "Illumia"), ("EON", "E.ON")]
    BILL_TARIFF_TYPES = [("VARIABILE", "Variabile"), ("FISSA", "Fissa")]
    TARIFF_SELECTION_MODES = [
        ("LATEST", "Ultime tariffe disponibili"),
        ("PERIOD", "Tariffe del periodo bolletta"),
    ]
    PRIMARY_HOME_CHOICES = [("SI", "Sì"), ("NO", "No")]
    SEGMENT_CHOICES = [("", "Seleziona segmento")] + SEGMENTI
    COMMODITY_CHOICES = [("", "Seleziona fornitura")] + COMMODITIES
    PROVIDER_CHOICES = PROVIDERS
    BILL_TARIFF_TYPE_CHOICES = [("", "Seleziona tariffa")] + BILL_TARIFF_TYPES
    REGION_CHOICES = [(region, region) for region in services.GAS_REGIONAL_ADDITIONAL_MIN_RATES]
    MONTH_INPUT_FORMATS = ["%Y-%m", "%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y"]
    CUSTOMER_OPTIONAL_FIELDS = (
        "bill_offer_expiry",
        "b_bonus_sociale",
        "b_arrotondamenti",
        "b_servizi_accessori",
        "servizi_accessori_iva",
        "tax_region",
        "b_quota_potenza",
        "b_accise_iva",
        "b_accise",
        "b_addizionale_regionale",
        "b_iva",
        "bill_offer_start",
        "bill_early_termination_penalty",
        "bill_early_termination_note",
    )

    nome_cliente = forms.CharField(label="Nome e Cognome", max_length=120)
    indirizzo_fornitura = forms.CharField(label="Indirizzo fornitura", max_length=180)
    email_cliente = forms.EmailField(label="Email", required=False)
    telefono_cliente = forms.CharField(label="Telefono", max_length=40, required=False)
    pod_pdr = forms.CharField(label="Codice POD/PDR", max_length=24, required=False)
    segmento = forms.ChoiceField(label="Segmento", choices=SEGMENT_CHOICES)
    commodity = forms.ChoiceField(label="Fornitura", choices=COMMODITY_CHOICES)
    bill_tariff_type = forms.ChoiceField(
        label="Tipo prezzo della bolletta (fisso o variabile)",
        choices=BILL_TARIFF_TYPE_CHOICES,
    )
    bill_tariff_type_detected = forms.CharField(required=False, widget=forms.HiddenInput())
    tariff_selection_mode = forms.ChoiceField(
        label="Logica tariffe confronto",
        choices=TARIFF_SELECTION_MODES,
        widget=forms.RadioSelect,
    )
    providers = forms.MultipleChoiceField(
        label="Fornitori confronto",
        choices=PROVIDER_CHOICES,
        widget=forms.CheckboxSelectMultiple,
    )
    tax_primary_home = forms.ChoiceField(
        label="Prima casa / residente",
        choices=PRIMARY_HOME_CHOICES,
        initial="SI",
    )
    tax_power_kw = ItalianDecimalField(
        label="Potenza impegnata (kW, solo luce)",
        min_value=0,
        decimal_places=2,
        max_digits=8,
        initial=0,
        required=False,
    )
    tax_annual_consumption = ItalianDecimalField(
        label="Consumo annuo stimato (Smc/kWh anno)",
        min_value=0.0001,
        decimal_places=4,
        max_digits=12,
    )
    tax_region = forms.ChoiceField(label="Regione (solo gas)", choices=REGION_CHOICES, initial="Veneto")
    servizi_accessori_iva = forms.ChoiceField(
        label="IVA servizi accessori",
        choices=[(label, label) for label in services.ACCESSORY_SERVICES_VAT_OPTIONS],
        initial="22%",
    )
    offer_var_choice_illumia = forms.ChoiceField(label="Illumia - Offerta variabile", required=False)
    offer_fix_choice_illumia = forms.ChoiceField(label="Illumia - Offerta fissa", required=False)
    offer_var_choice_eon = forms.ChoiceField(label="E.ON - Offerta variabile", required=False)
    offer_fix_choice_eon = forms.ChoiceField(label="E.ON - Offerta fissa", required=False)
    cve_over70 = forms.BooleanField(label="Tariffa CVE Over 70", required=False)
    offer_var_choice_cve = forms.ChoiceField(label="CVE - Offerta variabile", required=False)
    offer_fix_choice_cve = forms.ChoiceField(label="CVE - Offerta fissa", required=False)
    bill_start = forms.DateField(
        label="Dal mese",
        input_formats=MONTH_INPUT_FORMATS,
        widget=forms.HiddenInput(),
    )
    bill_end = forms.DateField(
        label="Al mese",
        input_formats=MONTH_INPUT_FORMATS,
        required=False,
        widget=forms.HiddenInput(),
    )
    consumo = ItalianDecimalField(label="Consumo", min_value=0, decimal_places=4, max_digits=12, initial=0)
    b_vendita_consumo = ItalianDecimalField(label="Vendita consumo", decimal_places=4, max_digits=12, initial=0)
    b_rete_consumi = ItalianDecimalField(label="Rete/oneri consumi", decimal_places=4, max_digits=12, initial=0)
    b_vendita_fissa = ItalianDecimalField(
        label="Vendita fissa (totale bolletta)",
        decimal_places=4,
        max_digits=12,
        initial=0,
    )
    b_rete_fissa = ItalianDecimalField(
        label="Rete/oneri fissa (totale bolletta)",
        decimal_places=4,
        max_digits=12,
        initial=0,
    )
    b_quota_potenza = ItalianDecimalField(
        label="Quota potenza",
        decimal_places=4,
        max_digits=12,
        initial=0,
        required=False,
    )
    b_sconti = ItalianDecimalField(label="Sconti", decimal_places=4, max_digits=12, initial=0)
    b_ricalcoli = ItalianDecimalField(label="Ricalcoli/Partite pregresse", decimal_places=4, max_digits=12, initial=0)
    b_bonus_sociale = ItalianDecimalField(
        label="Bonus Sociale",
        decimal_places=4,
        max_digits=12,
        initial=0,
        required=False,
        help_text="Inserire l'importo come valore negativo.",
    )
    b_arrotondamenti = ItalianDecimalField(label="Arrotondamenti", decimal_places=4, max_digits=12, initial=0)
    b_servizi_accessori = ItalianDecimalField(
        label="Servizi accessori (imponibile)",
        min_value=0,
        decimal_places=4,
        max_digits=12,
        initial=0,
        required=False,
    )
    bill_offer_expiry = forms.DateField(
        label="Data fine offerta bolletta",
        input_formats=["%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y"],
        widget=forms.DateInput(format="%Y-%m-%d", attrs={"type": "date"}),
    )
    bill_offer_start = forms.DateField(
        label="Data inizio offerta / attivazione",
        input_formats=["%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y"],
        widget=forms.DateInput(format="%Y-%m-%d", attrs={"type": "date"}),
        required=False,
    )
    bill_early_termination_penalty = ItalianDecimalField(
        label="Penale recesso anticipato (€)",
        min_value=0,
        decimal_places=2,
        max_digits=10,
        initial=0,
        required=False,
    )
    bill_early_termination_note = forms.CharField(
        label="Dettagli penale / condizioni",
        max_length=300,
        required=False,
        widget=forms.TextInput(
            attrs={"placeholder": "Es. 300 € 1° anno, 200 € 2° anno, 100 € 3° anno — oppure 'Nessuna penale'"}
        ),
    )
    b_accise_iva = ItalianDecimalField(label="Accise + IVA", decimal_places=4, max_digits=12, initial=0)
    b_accise = ItalianDecimalField(
        label="Accise (dettaglio imposte)",
        decimal_places=4,
        max_digits=12,
        initial=0,
        required=False,
        help_text="Dal «Dettaglio imposte» della bolletta. Lascia vuoto se non presente.",
    )
    b_addizionale_regionale = ItalianDecimalField(
        label="Addizionale regionale (dettaglio imposte)",
        decimal_places=4,
        max_digits=12,
        initial=0,
        required=False,
        help_text="Solo gas. Lascia vuoto se non presente.",
    )
    b_iva = ItalianDecimalField(
        label="IVA (dettaglio imposte)",
        decimal_places=4,
        max_digits=12,
        initial=0,
        required=False,
        help_text="Totale IVA dal «Riepilogo IVA» della bolletta. Lascia vuoto se non presente.",
    )

    def __init__(self, *args, **kwargs):
        self.customer_mode = bool(kwargs.pop("customer_mode", False))
        self.operator_mode = bool(kwargs.pop("operator_mode", False))
        self.illumia_only_mode = self.customer_mode
        super().__init__(*args, **kwargs)
        if self.customer_mode:
            self.fields["bill_offer_expiry"].required = False
            self.fields["nome_cliente"].label = "Nome e cognome"
            self.fields["indirizzo_fornitura"].label = "Indirizzo fornitura"
            self.fields["segmento"].label = "Tipo cliente"
            self.fields["bill_tariff_type"].label = "Tipo tariffa attuale"
            self.fields["bill_start"].label = "Periodo bolletta da"
            self.fields["bill_end"].label = "Periodo bolletta a"
            self.fields["consumo"].label = "Consumo del periodo"
            self.fields["tax_primary_home"].label = "Prima casa / residente"
            self.fields["tax_power_kw"].label = "Potenza contatore (kW, solo luce)"
            self.fields["tax_annual_consumption"].label = "Consumo annuo"
            self.fields["tax_region"].label = "Regione (solo gas)"
            self.fields["b_vendita_consumo"].label = "Spesa energia"
            self.fields["b_rete_consumi"].label = "Spesa rete e oneri"
            self.fields["b_vendita_fissa"].label = "Quota fissa fornitore"
            self.fields["b_rete_fissa"].label = "Quota fissa rete e oneri"
            self.fields["b_quota_potenza"].label = "Quota potenza (solo luce)"
            self.fields["b_sconti"].label = "Sconti"
            self.fields["b_ricalcoli"].label = "Ricalcoli"
            self.fields["b_bonus_sociale"].label = "Bonus sociale"
            self.fields["b_arrotondamenti"].label = "Arrotondamenti"
            self.fields["b_servizi_accessori"].label = "Servizi extra"
            self.fields["servizi_accessori_iva"].label = "IVA servizi extra"
            self.fields["bill_offer_expiry"].label = "Scadenza offerta"
            self.fields["bill_offer_start"].label = "Inizio offerta attuale"
            self.fields["bill_early_termination_penalty"].label = "Penale se cambi fornitore (€)"
            self.fields["bill_early_termination_note"].label = "Condizioni sulla penale"
            self.fields["b_accise_iva"].label = "Accise e IVA totali"
            self.fields["b_accise"].label = "Accise (dettaglio)"
            self.fields["b_addizionale_regionale"].label = "Addizionale regionale (dettaglio)"
            self.fields["b_iva"].label = "IVA (dettaglio)"
            self.fields["offer_var_choice_illumia"].label = "Offerta variabile Illumia"
            self.fields["offer_fix_choice_illumia"].label = "Offerta fissa Illumia"
            self.fields["pod_pdr"] = forms.CharField(required=False, initial="", widget=forms.HiddenInput())
            self.fields["providers"] = forms.CharField(required=False, initial="ILLUMIA", widget=forms.HiddenInput())
            self.fields["tariff_selection_mode"] = forms.CharField(
                required=False,
                initial="LATEST",
                widget=forms.HiddenInput(),
            )
            self.fields["offer_var_choice_eon"] = forms.CharField(required=False, widget=forms.HiddenInput())
            self.fields["offer_fix_choice_eon"] = forms.CharField(required=False, widget=forms.HiddenInput())
            self.fields["offer_var_choice_cve"] = forms.CharField(required=False, widget=forms.HiddenInput())
            self.fields["offer_fix_choice_cve"] = forms.CharField(required=False, widget=forms.HiddenInput())
            self.fields["cve_over70"].widget = forms.HiddenInput()
        elif self.operator_mode:
            self.fields["providers"].choices = self.OPERATOR_PROVIDERS
            self.fields["tariff_selection_mode"] = forms.CharField(
                required=False,
                initial="LATEST",
                widget=forms.HiddenInput(),
            )
            self.fields["offer_var_choice_cve"] = forms.CharField(required=False, widget=forms.HiddenInput())
            self.fields["offer_fix_choice_cve"] = forms.CharField(required=False, widget=forms.HiddenInput())
            self.fields["cve_over70"].widget = forms.HiddenInput()
        else:
            self.fields["email_cliente"].widget = forms.HiddenInput()
            self.fields["telefono_cliente"].widget = forms.HiddenInput()
        segmento = self._current_value("segmento")
        commodity = self._current_value("commodity")
        self.fields["offer_var_choice_illumia"].choices = self._offer_choices("ILLUMIA", segmento, commodity, "VARIABILE")
        self.fields["offer_fix_choice_illumia"].choices = self._offer_choices("ILLUMIA", segmento, commodity, "FISSA")
        if not self.customer_mode:
            self.fields["offer_var_choice_eon"].choices = self._offer_choices("EON", segmento, commodity, "VARIABILE")
            self.fields["offer_fix_choice_eon"].choices = self._offer_choices("EON", segmento, commodity, "FISSA")
            if not self.operator_mode:
                self.fields["offer_var_choice_cve"].choices = self._offer_choices("CVE", segmento, commodity, "VARIABILE")
                self.fields["offer_fix_choice_cve"].choices = self._offer_choices("CVE", segmento, commodity, "FISSA")
        self._apply_commodity_rules(commodity)

    def _current_value(self, field_name):
        if self.data and field_name in self.data:
            return self.data.get(field_name) or ""
        return self.initial.get(field_name, self.fields[field_name].initial or "")

    def _offer_choices(self, provider, segmento, commodity, offer_type):
        if not provider or not segmento or not commodity:
            return [("", "N.D.")]
        payload = services.offer_options_payload()
        key = f"{services.normalize_provider(provider)}|{str(segmento).upper()}|{str(commodity).upper()}"
        names = payload.get(key, {}).get(offer_type, [])
        return [("", "Automatica")] + [(name, name) for name in names]

    def _apply_commodity_rules(self, commodity):
        if str(commodity).upper() != "GAS":
            return
        for field_name in ("tax_power_kw", "b_quota_potenza"):
            self.fields[field_name].disabled = True
            self.fields[field_name].required = False
            self.fields[field_name].widget.attrs["disabled"] = "disabled"

    def clean(self):
        cleaned = super().clean()
        bill_start = cleaned.get("bill_start")
        bill_end = cleaned.get("bill_end")
        if bill_start:
            cleaned["bill_start"] = date(bill_start.year, bill_start.month, 1)
            bill_start = cleaned["bill_start"]
        if bill_end:
            last_day = monthrange(bill_end.year, bill_end.month)[1]
            cleaned["bill_end"] = date(bill_end.year, bill_end.month, last_day)
            bill_end = cleaned["bill_end"]
        elif bill_start:
            last_day = monthrange(bill_start.year, bill_start.month)[1]
            cleaned["bill_end"] = date(bill_start.year, bill_start.month, last_day)
            bill_end = cleaned["bill_end"]
        if cleaned.get("bill_start") and cleaned.get("bill_end") and cleaned["bill_end"] < cleaned["bill_start"]:
            raise forms.ValidationError("Il mese finale non può essere precedente al mese iniziale.")
        commodity = cleaned.get("commodity")
        if self.customer_mode:
            cleaned["pod_pdr"] = ""
            providers = ["ILLUMIA"]
            cleaned["tariff_selection_mode"] = "LATEST"
            cleaned["offer_var_choice_eon"] = ""
            cleaned["offer_fix_choice_eon"] = ""
            cleaned["offer_var_choice_cve"] = ""
            cleaned["offer_fix_choice_cve"] = ""
            cleaned["cve_over70"] = False
        elif self.operator_mode:
            allowed_providers = {key for key, _label in self.OPERATOR_PROVIDERS}
            providers = [
                services.normalize_provider(provider)
                for provider in cleaned.get("providers", [])
                if services.normalize_provider(provider) in allowed_providers
            ]
            cleaned["tariff_selection_mode"] = "LATEST"
            cleaned["offer_var_choice_cve"] = ""
            cleaned["offer_fix_choice_cve"] = ""
            cleaned["cve_over70"] = False
        else:
            providers = [services.normalize_provider(provider) for provider in cleaned.get("providers", [])]
        cleaned["providers"] = providers
        cleaned["provider"] = providers[0] if providers else "ILLUMIA"
        cleaned["tariff_selection_mode"] = services.normalize_tariff_selection_mode(
            cleaned.get("tariff_selection_mode")
        )
        if cleaned.get("tax_annual_consumption") is None:
            self.add_error("tax_annual_consumption", "Indica il consumo annuo stimato.")
        if commodity == "GAS":
            cleaned["tax_power_kw"] = 0
            cleaned["b_quota_potenza"] = 0
        if commodity == "EE" and not cleaned.get("tax_power_kw"):
            self.add_error("tax_power_kw", "Indica la potenza impegnata per il calcolo accise/IVA luce.")
        cleaned["tax_primary_home"] = services.normalize_primary_home(cleaned.get("tax_primary_home"))
        cleaned["tax_region"] = services.normalize_region(cleaned.get("tax_region"))
        bonus = cleaned.get("b_bonus_sociale")
        cleaned["b_bonus_sociale"] = -abs(bonus) if bonus else 0
        cleaned["b_servizi_accessori"] = cleaned.get("b_servizi_accessori") or 0
        cleaned["servizi_accessori_iva"] = services.normalize_accessory_services_vat_label(
            cleaned.get("servizi_accessori_iva")
        )
        return cleaned

    def service_data(self):
        data = dict(self.cleaned_data)
        data["ill_sconto_var"] = -3.0
        data["ill_sconto_fix"] = -3.0
        return data

    def session_data(self):
        data = self.service_data()
        out = {}
        for key, value in data.items():
            if isinstance(value, date):
                out[key] = value.isoformat()
            elif isinstance(value, (list, tuple)):
                out[key] = ",".join(str(item) for item in value)
            else:
                out[key] = str(value)
        return out


def session_to_service_data(raw):
    data = dict(raw)
    data["bill_start"] = services.parse_date_any(data.get("bill_start"))
    data["bill_end"] = services.parse_date_any(data.get("bill_end"))
    data["bill_offer_expiry"] = services.parse_date_any(data.get("bill_offer_expiry"))
    data["bill_offer_start"] = services.parse_date_any(data.get("bill_offer_start"))
    for key in [
        "consumo",
        "tax_power_kw",
        "tax_annual_consumption",
    ] + [f"b_{k}" for k in services.KEYS] + [
        "ill_sconto_var",
        "ill_sconto_fix",
        "bill_early_termination_penalty",
    ]:
        data[key] = services.parse_number(data.get(key))
    data["bill_early_termination_note"] = data.get("bill_early_termination_note") or ""
    # I tre valori fiscali restano None se assenti: così si distingue il
    # dettaglio reale della bolletta dal modello di calcolo stimato.
    for key in ("b_accise", "b_addizionale_regionale", "b_iva"):
        data[key] = services.optional_tax_value(data.get(key))
    data["providers"] = services.normalize_providers(data.get("providers") or data.get("provider", "ILLUMIA"))
    data["provider"] = data["providers"][0] if data["providers"] else "ILLUMIA"
    data["bill_tariff_type"] = services.normalize_bill_tariff_type(data.get("bill_tariff_type"))
    data["tariff_selection_mode"] = services.normalize_tariff_selection_mode(data.get("tariff_selection_mode"))
    data["tax_primary_home"] = services.normalize_primary_home(data.get("tax_primary_home"))
    data["tax_region"] = services.normalize_region(data.get("tax_region"))
    data["servizi_accessori_iva"] = services.normalize_accessory_services_vat_label(data.get("servizi_accessori_iva"))
    data["comparison_datetime"] = data.get("comparison_datetime")
    data["offer_var_choice_illumia"] = data.get("offer_var_choice_illumia", data.get("offer_var_choice", ""))
    data["offer_fix_choice_illumia"] = data.get("offer_fix_choice_illumia", data.get("offer_fix_choice", ""))
    data["offer_var_choice_eon"] = data.get("offer_var_choice_eon", "")
    data["offer_fix_choice_eon"] = data.get("offer_fix_choice_eon", "")
    data["offer_var_choice_cve"] = data.get("offer_var_choice_cve", "")
    data["offer_fix_choice_cve"] = data.get("offer_fix_choice_cve", "")
    data["cve_over70"] = services.bool_from_data(data.get("cve_over70"))
    return data
