import os

from django import forms
from django.core.exceptions import ValidationError

from .models import MaintenanceAttachment, MaintenanceRecord, PreventiveMaintenancePlan

ALLOWED_ATTACHMENT_EXTENSIONS = {'.jpg', '.jpeg', '.png', '.webp', '.gif', '.pdf', '.mp4', '.mov', '.doc', '.docx', '.xls', '.xlsx'}
MAX_ATTACHMENT_BYTES = 10 * 1024 * 1024


def validate_attachment(upload):
    """Reject oversized or unexpected file types before they are stored."""
    extension = os.path.splitext(upload.name or '')[1].lower()
    if extension not in ALLOWED_ATTACHMENT_EXTENSIONS:
        raise ValidationError('This file type is not allowed. Upload a photo, PDF, video or Office document.')
    if upload.size > MAX_ATTACHMENT_BYTES:
        raise ValidationError('The file is larger than 10 MB.')


class ComplaintForm(forms.ModelForm):
    """Shop-floor intake: which machine, what is wrong, has it stopped."""

    machine_stopped = forms.ChoiceField(
        label='Has the machine stopped?',
        choices=[('yes', 'Yes - production has stopped'), ('no', 'No - it is still running')],
        widget=forms.RadioSelect(attrs={'class': 'erp-radio-group'}),
        initial='no',
    )
    improvement = forms.BooleanField(required=False, label='This is an improvement or modification, not a fault')
    photo = forms.FileField(
        required=False, label='Photo (optional)',
        widget=forms.ClearableFileInput(attrs={'class': 'erp-input', 'accept': 'image/*'}),
        validators=[validate_attachment],
    )

    class Meta:
        model = MaintenanceRecord
        fields = ['machine', 'fault_description']
        labels = {
            'fault_description': "What's wrong with the machine?",
        }
        widgets = {
            'machine': forms.Select(attrs={'class': 'erp-select'}),
            'fault_description': forms.Textarea(attrs={'class': 'erp-input', 'rows': 4, 'placeholder': 'Describe the problem in your own words...'}),
        }


class PreventiveMaintenancePlanForm(forms.ModelForm):
    class Meta:
        model = PreventiveMaintenancePlan
        fields = [
            'machine', 'title', 'interval_type', 'interval_value', 'next_due_at', 'next_due_impressions',
            'duration_hours', 'shift', 'assigned_to', 'instructions', 'checklist', 'is_active',
        ]
        labels = {
            'interval_value': 'Repeat every (7 = weekly, 30 = monthly)', 'duration_hours': 'Hours needed (0 = whole shift)',
            'next_due_at': 'Next service date', 'next_due_impressions': 'Next service at impressions',
        }
        widgets = {
            'machine': forms.Select(attrs={'class': 'erp-select'}),
            'title': forms.TextInput(attrs={'class': 'erp-input'}),
            'interval_type': forms.Select(attrs={'class': 'erp-select'}),
            'interval_value': forms.NumberInput(attrs={'class': 'erp-input', 'min': 1}),
            'next_due_at': forms.DateInput(attrs={'class': 'erp-input', 'type': 'date'}, format='%Y-%m-%d'),
            'next_due_impressions': forms.NumberInput(attrs={'class': 'erp-input', 'min': 0}),
            'duration_hours': forms.NumberInput(attrs={'class': 'erp-input', 'min': 0, 'max': 24, 'step': '0.5'}),
            'shift': forms.Select(attrs={'class': 'erp-select'}),
            'assigned_to': forms.Select(attrs={'class': 'erp-select'}),
            'instructions': forms.Textarea(attrs={'class': 'erp-input', 'rows': 3}),
            'checklist': forms.Textarea(attrs={'class': 'erp-input', 'rows': 6, 'placeholder': 'One check per line'}),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        from django.contrib.auth import get_user_model

        from .permissions import WORK_ROLES

        for name in ('next_due_at', 'next_due_impressions', 'assigned_to', 'duration_hours', 'shift'):
            self.fields[name].required = False
        self.fields['assigned_to'].queryset = get_user_model().objects.filter(
            is_active=True, profile__role__in=WORK_ROLES,
        )
        self.fields['interval_value'].min_value = 1

    def clean(self):
        cleaned = super().clean()
        hours = cleaned.get('duration_hours') or 0
        if not 0 <= hours <= 24:
            self.add_error('duration_hours', 'Enter hours between 0 and 24.')
        cleaned['duration_hours'] = hours
        interval_type = cleaned.get('interval_type')
        interval = cleaned.get('interval_value')
        if interval is not None and interval < 1:
            self.add_error('interval_value', 'The interval must be at least 1.')
        if interval_type == 'DAYS':
            if not cleaned.get('next_due_at') and interval:
                from datetime import timedelta

                from django.utils import timezone

                cleaned['next_due_at'] = timezone.localdate() + timedelta(days=interval)
            cleaned['next_due_impressions'] = None
        elif interval_type == 'IMPRESSIONS':
            machine = cleaned.get('machine')
            if cleaned.get('next_due_impressions') is None and machine and interval:
                from .services import machine_impression_total

                # Start counting from the machine's current logged total.
                cleaned['next_due_impressions'] = machine_impression_total(machine) + interval
            cleaned['next_due_at'] = None
        return cleaned


class MaintenanceRequestForm(forms.Form):
    """A part or an outside service raised from Maintenance, with or without a ticket."""

    kind = forms.ChoiceField(
        choices=[('MNT', 'Need a new part'), ('SRV', 'Need repair / outside service')],
        widget=forms.Select(attrs={'class': 'erp-select'}), label='What do you need?')
    item = forms.CharField(
        max_length=200, label='Part, or the work to be done', widget=forms.TextInput(attrs={'class': 'erp-input'}))
    quantity = forms.DecimalField(
        required=False, min_value=0, max_digits=10, decimal_places=2,
        widget=forms.NumberInput(attrs={'class': 'erp-input', 'step': '0.01'}), label='Quantity (parts)')
    uom = forms.CharField(
        required=False, max_length=30, initial='Pcs', label='Unit (parts)',
        widget=forms.TextInput(attrs={'class': 'erp-input'}))
    part_number = forms.CharField(
        required=False, max_length=100, label='Part number', widget=forms.TextInput(attrs={'class': 'erp-input'}))
    vendor = forms.CharField(
        required=False, max_length=150, label='Suggested vendor (services)',
        widget=forms.TextInput(attrs={'class': 'erp-input'}))
    machine = forms.ModelChoiceField(queryset=None, required=False, widget=forms.Select(attrs={'class': 'erp-select'}))
    ticket = forms.ModelChoiceField(queryset=None, required=False, widget=forms.Select(attrs={'class': 'erp-select'}))
    needed_by = forms.DateField(
        required=False, label='Needed by', widget=forms.DateInput(attrs={'class': 'erp-input', 'type': 'date'}))
    purpose = forms.CharField(
        required=False, label='Why is it needed?', widget=forms.Textarea(attrs={'class': 'erp-input', 'rows': 2}))
    photo = forms.FileField(
        required=False, label='Photo', validators=[validate_attachment],
        widget=forms.ClearableFileInput(attrs={'class': 'erp-input'}))

    def __init__(self, *args, with_ticket=True, **kwargs):
        super().__init__(*args, **kwargs)
        from core.models import Machine

        self.fields['machine'].queryset = Machine.objects.filter(is_active=True).order_by('name')
        if with_ticket:
            self.fields['ticket'].queryset = MaintenanceRecord.objects.filter(
                is_active=True, status__in=MaintenanceRecord.OPEN_STATUSES).order_by('-created_at')
            self.fields['ticket'].label = 'Ticket (optional)'
        else:
            del self.fields['ticket']

    def clean_photo(self):
        from supply_chain.forms import compress_image_upload

        return compress_image_upload(self.cleaned_data.get('photo'))

    def clean(self):
        cleaned = super().clean()
        if cleaned.get('kind') == 'MNT':
            if not cleaned.get('quantity'):
                self.add_error('quantity', 'Enter a quantity above zero.')
            cleaned['uom'] = cleaned.get('uom') or 'Pcs'
        if not cleaned.get('ticket') and not (cleaned.get('purpose') or '').strip():
            self.add_error('purpose', 'Say why it is needed.')
        return cleaned


class MaintenanceAttachmentForm(forms.ModelForm):
    class Meta:
        model = MaintenanceAttachment
        fields = ['file', 'caption']
        widgets = {
            'file': forms.ClearableFileInput(attrs={'class': 'erp-input'}),
            'caption': forms.TextInput(attrs={'class': 'erp-input'}),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.fields['caption'].required = False
        self.fields['file'].validators.append(validate_attachment)
