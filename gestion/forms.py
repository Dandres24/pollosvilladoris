from django import forms

from decimal import Decimal

from django.forms import inlineformset_factory

# ============================================================
# IMPORTACIONES DE USUARIOS
# ============================================================
from django import forms
from django.contrib.auth.forms import (
    PasswordChangeForm,
    SetPasswordForm,
    UserCreationForm,
)
from django.contrib.auth.models import Group, User

# ============================================================
# MODELOS DE IMPORTACIÓN
# ============================================================

from .models import (
    Abono,
    CentroCosto,
    Cliente,
    Compra,
    CompraItem,
    CuentaPago,
    DescripcionCompra,
    FlujoPago,
    MovimientoCaja,
    Producto,
    Proveedor,
    Vendedor,
    Venta,
    VentaItem,
    Zona,
)

class CentroCostoForm(forms.ModelForm):
    class Meta:
        model = CentroCosto

        fields = [
            "nombre",
            "codigo",
            "prioridad",
            "color",
            "aplicar_auto_en_pagos",
            "descripcion",
            "activo",
        ]

        widgets = {
            "nombre": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Ejemplo: Huevos",
                }
            ),
            "codigo": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Ejemplo: HV",
                    "maxlength": 50,
                }
            ),
            "prioridad": forms.NumberInput(
                attrs={
                    "class": "form-control",
                    "min": 1,
                }
            ),
            "color": forms.TextInput(
                attrs={
                    "class": "form-control form-control-color",
                    "type": "color",
                }
            ),
            "aplicar_auto_en_pagos": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
            "descripcion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 4,
                    "placeholder": "Descripción opcional",
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def clean_nombre(self):
        nombre = self.cleaned_data["nombre"].strip()

        if not nombre:
            raise forms.ValidationError(
                "El nombre del centro de costo es obligatorio."
            )

        return nombre

    def clean_codigo(self):
        codigo = self.cleaned_data["codigo"].strip().upper()

        if not codigo:
            raise forms.ValidationError(
                "El código del centro de costo es obligatorio."
            )

        return codigo

    def clean_prioridad(self):
        prioridad = self.cleaned_data["prioridad"]

        if prioridad < 1:
            raise forms.ValidationError(
                "La prioridad debe ser igual o superior a 1."
            )

        return prioridad
    

class ProductoForm(forms.ModelForm):
    class Meta:
        model = Producto

        fields = [
            "nombre",
            "centro_costo",
            "descripcion",
            "activo",
        ]

        widgets = {
            "nombre": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Ejemplo: Pollo entero",
                    "autocomplete": "off",
                }
            ),
            "centro_costo": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "descripcion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 4,
                    "placeholder": "Descripción opcional del producto",
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        centros = CentroCosto.objects.filter(
            activo=True
        ).order_by(
            "prioridad",
            "nombre",
        )

        if self.instance and self.instance.pk:
            centros = CentroCosto.objects.filter(
                activo=True
            ) | CentroCosto.objects.filter(
                pk=self.instance.centro_costo_id
            )

            centros = centros.distinct().order_by(
                "prioridad",
                "nombre",
            )

        self.fields["centro_costo"].queryset = centros

        self.fields["centro_costo"].empty_label = (
            "Selecciona un centro de costo"
        )

    def clean_nombre(self):
        nombre = self.cleaned_data["nombre"].strip()

        if not nombre:
            raise forms.ValidationError(
                "El nombre del producto es obligatorio."
            )

        return nombre
    

class VendedorForm(forms.ModelForm):
    class Meta:
        model = Vendedor

        fields = [
            "nombre",
            "descripcion",
            "activo",
        ]

        widgets = {
            "nombre": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Ejemplo: Elkin Morales",
                    "autocomplete": "off",
                }
            ),
            "descripcion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 4,
                    "placeholder": (
                        "Información adicional del vendedor, "
                        "zona de trabajo o responsabilidades"
                    ),
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def clean_nombre(self):
        nombre = self.cleaned_data["nombre"].strip()

        if not nombre:
            raise forms.ValidationError(
                "El nombre del vendedor es obligatorio."
            )

        vendedor_existente = Vendedor.objects.filter(
            nombre__iexact=nombre
        )

        if self.instance.pk:
            vendedor_existente = vendedor_existente.exclude(
                pk=self.instance.pk
            )

        if vendedor_existente.exists():
            raise forms.ValidationError(
                "Ya existe un vendedor con este nombre."
            )

        return nombre
    

class ZonaForm(forms.ModelForm):
    class Meta:
        model = Zona

        fields = [
            "nombre",
            "descripcion",
            "activo",
        ]

        widgets = {
            "nombre": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Ejemplo: La Castellana",
                    "autocomplete": "off",
                }
            ),
            "descripcion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 4,
                    "placeholder": (
                        "Descripción opcional de la zona, "
                        "barrios incluidos o indicaciones"
                    ),
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def clean_nombre(self):
        nombre = self.cleaned_data["nombre"].strip()

        if not nombre:
            raise forms.ValidationError(
                "El nombre de la zona es obligatorio."
            )

        zona_existente = Zona.objects.filter(
            nombre__iexact=nombre
        )

        if self.instance.pk:
            zona_existente = zona_existente.exclude(
                pk=self.instance.pk
            )

        if zona_existente.exists():
            raise forms.ValidationError(
                "Ya existe una zona con este nombre."
            )

        return nombre
    
class ClienteForm(forms.ModelForm):
    class Meta:
        model = Cliente

        fields = [
            "nombre",
            "telefono",
            "direccion",
            "zona",
            "vendedor",
            "cuenta_pago",
            "observacion",
            "activo",
        ]

        widgets = {
            "nombre": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Nombre completo o razón social",
                    "autocomplete": "off",
                }
            ),
            "telefono": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Ejemplo: 3001234567",
                    "autocomplete": "tel",
                }
            ),
            "direccion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 3,
                    "placeholder": "Dirección del cliente",
                }
            ),
            "zona": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "vendedor": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "cuenta_pago": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "observacion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 4,
                    "placeholder": "Información adicional del cliente",
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        zonas = Zona.objects.filter(
            activo=True
        ).order_by("nombre")

        vendedores = Vendedor.objects.filter(
            activo=True
        ).order_by("nombre")

        cuentas = CuentaPago.objects.filter(
            activo=True
        ).order_by("banco", "titular")

        if self.instance and self.instance.pk:
            if self.instance.zona_id:
                zonas = (
                    Zona.objects.filter(activo=True)
                    | Zona.objects.filter(pk=self.instance.zona_id)
                ).distinct().order_by("nombre")

            if self.instance.vendedor_id:
                vendedores = (
                    Vendedor.objects.filter(activo=True)
                    | Vendedor.objects.filter(pk=self.instance.vendedor_id)
                ).distinct().order_by("nombre")

            if self.instance.cuenta_pago_id:
                cuentas = (
                    CuentaPago.objects.filter(activo=True)
                    | CuentaPago.objects.filter(
                        pk=self.instance.cuenta_pago_id
                    )
                ).distinct().order_by("banco", "titular")

        self.fields["zona"].queryset = zonas
        self.fields["vendedor"].queryset = vendedores
        self.fields["cuenta_pago"].queryset = cuentas

        self.fields["zona"].empty_label = "Selecciona una zona"
        self.fields["vendedor"].empty_label = "Selecciona un vendedor"
        self.fields["cuenta_pago"].empty_label = "Sin cuenta de pago"

    def clean_nombre(self):
        nombre = self.cleaned_data["nombre"].strip()

        if not nombre:
            raise forms.ValidationError(
                "El nombre del cliente es obligatorio."
            )

        return nombre

    def clean_telefono(self):
        telefono = self.cleaned_data.get("telefono", "").strip()

        if telefono:
            telefono_limpio = (
                telefono.replace(" ", "")
                .replace("-", "")
                .replace("+", "")
            )

            if not telefono_limpio.isdigit():
                raise forms.ValidationError(
                    "El teléfono solo debe contener números."
                )

        return telefono

class CuentaPagoForm(forms.ModelForm):
    class Meta:
        model = CuentaPago

        fields = [
            "banco",
            "titular",
            "numero_cuenta",
            "numero_documento",
            "telefono_soporte",
            "notas_pago",
            "activo",
        ]

        widgets = {
            "banco": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Ejemplo: Bancolombia",
                    "autocomplete": "off",
                }
            ),
            "titular": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Nombre del titular",
                    "autocomplete": "off",
                }
            ),
            "numero_cuenta": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Número de cuenta",
                    "autocomplete": "off",
                }
            ),
            "numero_documento": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Documento del titular",
                    "autocomplete": "off",
                }
            ),
            "telefono_soporte": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Teléfono de contacto",
                    "autocomplete": "tel",
                }
            ),
            "notas_pago": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 4,
                    "placeholder": (
                        "Ejemplo: Cuenta principal para transferencias"
                    ),
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def clean_banco(self):
        banco = self.cleaned_data["banco"].strip()

        if not banco:
            raise forms.ValidationError(
                "El nombre del banco es obligatorio."
            )

        return banco

    def clean_titular(self):
        titular = self.cleaned_data["titular"].strip()

        if not titular:
            raise forms.ValidationError(
                "El nombre del titular es obligatorio."
            )

        return titular

    def clean_numero_cuenta(self):
        numero_cuenta = self.cleaned_data["numero_cuenta"].strip()

        numero_limpio = (
            numero_cuenta.replace(" ", "")
            .replace("-", "")
        )

        if not numero_limpio:
            raise forms.ValidationError(
                "El número de cuenta es obligatorio."
            )

        if not numero_limpio.isdigit():
            raise forms.ValidationError(
                "El número de cuenta solo debe contener números."
            )

        cuenta_existente = CuentaPago.objects.filter(
            banco__iexact=self.cleaned_data.get("banco", "").strip(),
            numero_cuenta=numero_limpio,
        )

        if self.instance.pk:
            cuenta_existente = cuenta_existente.exclude(
                pk=self.instance.pk
            )

        if cuenta_existente.exists():
            raise forms.ValidationError(
                "Ya existe esta cuenta registrada para el mismo banco."
            )

        return numero_limpio

    def clean_numero_documento(self):
        documento = self.cleaned_data.get(
            "numero_documento",
            "",
        ).strip()

        if documento:
            documento_limpio = (
                documento.replace(" ", "")
                .replace(".", "")
                .replace("-", "")
            )

            if not documento_limpio.isdigit():
                raise forms.ValidationError(
                    "El documento solo debe contener números."
                )

            return documento_limpio

        return documento

    def clean_telefono_soporte(self):
        telefono = self.cleaned_data.get(
            "telefono_soporte",
            "",
        ).strip()

        if telefono:
            telefono_limpio = (
                telefono.replace(" ", "")
                .replace("-", "")
                .replace("+", "")
            )

            if not telefono_limpio.isdigit():
                raise forms.ValidationError(
                    "El teléfono solo debe contener números."
                )

        return telefono
    
class ProveedorForm(forms.ModelForm):
    class Meta:
        model = Proveedor

        fields = [
            "nombre",
            "telefono",
            "direccion",
            "observacion",
            "activo",
        ]

        widgets = {
            "nombre": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Nombre o razón social",
                    "autocomplete": "off",
                }
            ),
            "telefono": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Opcional: teléfono del proveedor",
                    "autocomplete": "tel",
                }
            ),
            "direccion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 3,
                    "placeholder": "Opcional: dirección del proveedor",
                }
            ),
            "observacion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 4,
                    "placeholder": (
                        "Información adicional, productos suministrados "
                        "o condiciones de pago"
                    ),
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        self.fields["telefono"].required = False
        self.fields["direccion"].required = False
        self.fields["observacion"].required = False

    def clean_nombre(self):
        nombre = self.cleaned_data["nombre"].strip()

        if not nombre:
            raise forms.ValidationError(
                "El nombre del proveedor es obligatorio."
            )

        proveedor_existente = Proveedor.objects.filter(
            nombre__iexact=nombre
        )

        if self.instance.pk:
            proveedor_existente = proveedor_existente.exclude(
                pk=self.instance.pk
            )

        if proveedor_existente.exists():
            raise forms.ValidationError(
                "Ya existe un proveedor con este nombre."
            )

        return nombre

    def clean_telefono(self):
        telefono = self.cleaned_data.get(
            "telefono",
            "",
        ).strip()

        if not telefono:
            return ""

        telefono_limpio = (
            telefono.replace(" ", "")
            .replace("-", "")
            .replace("+", "")
            .replace("(", "")
            .replace(")", "")
        )

        if not telefono_limpio.isdigit():
            raise forms.ValidationError(
                "El teléfono solo debe contener números."
            )

        return telefono
    
class FlujoPagoForm(forms.ModelForm):
    class Meta:
        model = FlujoPago

        fields = [
            "nombre",
            "descripcion",
            "activo",
        ]

        widgets = {
            "nombre": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Ejemplo: Transferencia",
                    "autocomplete": "off",
                }
            ),
            "descripcion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 4,
                    "placeholder": (
                        "Descripción opcional del flujo de pago"
                    ),
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        self.fields["descripcion"].required = False

    def clean_nombre(self):
        nombre = self.cleaned_data["nombre"].strip()

        if not nombre:
            raise forms.ValidationError(
                "El nombre del flujo de pago es obligatorio."
            )

        flujo_existente = FlujoPago.objects.filter(
            nombre__iexact=nombre
        )

        if self.instance.pk:
            flujo_existente = flujo_existente.exclude(
                pk=self.instance.pk
            )

        if flujo_existente.exists():
            raise forms.ValidationError(
                "Ya existe un flujo de pago con este nombre."
            )

        return nombre

class DescripcionCompraForm(forms.ModelForm):
    class Meta:
        model = DescripcionCompra

        fields = [
            "nombre",
            "departamento",
            "fuente",
            "centro_costo_predeterminado",
            "descripcion",
            "activo",
        ]

        widgets = {
            "nombre": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Ejemplo: Compra de alimento",
                    "autocomplete": "off",
                }
            ),
            "departamento": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Ejemplo: Producción",
                    "autocomplete": "off",
                }
            ),
            "fuente": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Ejemplo: Compra directa",
                    "autocomplete": "off",
                }
            ),
            "centro_costo_predeterminado": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "descripcion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 4,
                    "placeholder": "Información adicional opcional",
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        centros = CentroCosto.objects.filter(
            activo=True
        ).order_by(
            "prioridad",
            "nombre",
        )

        if self.instance and self.instance.pk:
            centros = (
                CentroCosto.objects.filter(activo=True)
                | CentroCosto.objects.filter(
                    pk=self.instance.centro_costo_predeterminado_id
                )
            ).distinct().order_by(
                "prioridad",
                "nombre",
            )

        self.fields[
            "centro_costo_predeterminado"
        ].queryset = centros

        self.fields[
            "centro_costo_predeterminado"
        ].empty_label = "Selecciona un centro de costo"

        self.fields["descripcion"].required = False

    def clean_nombre(self):
        nombre = self.cleaned_data["nombre"].strip()

        if not nombre:
            raise forms.ValidationError(
                "El nombre de la descripción es obligatorio."
            )

        return nombre

    def clean_departamento(self):
        departamento = self.cleaned_data["departamento"].strip()

        if not departamento:
            raise forms.ValidationError(
                "El departamento es obligatorio."
            )

        return departamento

    def clean_fuente(self):
        fuente = self.cleaned_data["fuente"].strip()

        if not fuente:
            raise forms.ValidationError(
                "La fuente es obligatoria."
            )

        return fuente
    
class CompraForm(forms.ModelForm):
    class Meta:
        model = Compra

        fields = [
            "fecha",
            "proveedor",
            "numero_factura",
            "flujo_pago",
            "cuenta_pago",
            "observacion",
            "activo",
        ]

        widgets = {
            "fecha": forms.DateInput(
                attrs={
                    "class": "form-control",
                    "type": "date",
                }
            ),
            "proveedor": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "numero_factura": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Opcional: número de factura",
                    "autocomplete": "off",
                }
            ),
            "flujo_pago": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "cuenta_pago": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "observacion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 3,
                    "placeholder": "Observación general de la compra",
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        proveedores = Proveedor.objects.filter(
            activo=True
        ).order_by("nombre")

        flujos = FlujoPago.objects.filter(
            activo=True
        ).order_by("nombre")

        cuentas = CuentaPago.objects.filter(
            activo=True
        ).order_by("banco", "titular")

        if self.instance and self.instance.pk:
            if self.instance.proveedor_id:
                proveedores = (
                    Proveedor.objects.filter(activo=True)
                    | Proveedor.objects.filter(
                        pk=self.instance.proveedor_id
                    )
                ).distinct().order_by("nombre")

            if self.instance.flujo_pago_id:
                flujos = (
                    FlujoPago.objects.filter(activo=True)
                    | FlujoPago.objects.filter(
                        pk=self.instance.flujo_pago_id
                    )
                ).distinct().order_by("nombre")

            if self.instance.cuenta_pago_id:
                cuentas = (
                    CuentaPago.objects.filter(activo=True)
                    | CuentaPago.objects.filter(
                        pk=self.instance.cuenta_pago_id
                    )
                ).distinct().order_by(
                    "banco",
                    "titular",
                )

        self.fields["proveedor"].queryset = proveedores
        self.fields["flujo_pago"].queryset = flujos
        self.fields["cuenta_pago"].queryset = cuentas

        self.fields["proveedor"].empty_label = (
            "Selecciona un proveedor"
        )

        self.fields["flujo_pago"].empty_label = (
            "Selecciona un flujo de pago"
        )

        self.fields["cuenta_pago"].empty_label = (
            "Sin cuenta de pago"
        )

        self.fields["numero_factura"].required = False
        self.fields["cuenta_pago"].required = False
        self.fields["observacion"].required = False


class CompraItemForm(forms.ModelForm):
    class Meta:
        model = CompraItem

        fields = [
            "descripcion_compra",
            "centro_costo",
            "unidad",
            "cantidad",
            "precio_unitario",
            "observacion",
        ]

        widgets = {
            "descripcion_compra": forms.Select(
                attrs={
                    "class": "form-select item-descripcion",
                }
            ),
            "centro_costo": forms.Select(
                attrs={
                    "class": "form-select item-centro",
                }
            ),
            "unidad": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Unidad",
                }
            ),
            "cantidad": forms.NumberInput(
                attrs={
                    "class": "form-control item-cantidad",
                    "min": "0.001",
                    "step": "0.001",
                }
            ),
            "precio_unitario": forms.NumberInput(
                attrs={
                    "class": "form-control item-precio",
                    "min": "0",
                    "step": "0.01",
                }
            ),
            "observacion": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Observación opcional",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        descripciones = DescripcionCompra.objects.filter(
            activo=True
        ).select_related(
            "centro_costo_predeterminado"
        ).order_by("nombre")

        centros = CentroCosto.objects.filter(
            activo=True
        ).order_by(
            "prioridad",
            "nombre",
        )

        if self.instance and self.instance.pk:
            if self.instance.descripcion_compra_id:
                descripciones = (
                    DescripcionCompra.objects.filter(activo=True)
                    | DescripcionCompra.objects.filter(
                        pk=self.instance.descripcion_compra_id
                    )
                ).distinct().order_by("nombre")

            if self.instance.centro_costo_id:
                centros = (
                    CentroCosto.objects.filter(activo=True)
                    | CentroCosto.objects.filter(
                        pk=self.instance.centro_costo_id
                    )
                ).distinct().order_by(
                    "prioridad",
                    "nombre",
                )

        self.fields[
            "descripcion_compra"
        ].queryset = descripciones

        self.fields[
            "centro_costo"
        ].queryset = centros

        self.fields[
            "descripcion_compra"
        ].empty_label = "Selecciona un concepto"

        self.fields[
            "centro_costo"
        ].empty_label = "Selecciona un centro"

        self.fields["unidad"].required = False
        self.fields["observacion"].required = False

    def clean_cantidad(self):
        cantidad = self.cleaned_data.get("cantidad")

        if cantidad is None or cantidad <= 0:
            raise forms.ValidationError(
                "La cantidad debe ser superior a cero."
            )

        return cantidad

    def clean_precio_unitario(self):
        precio = self.cleaned_data.get(
            "precio_unitario"
        )

        if precio is None or precio < 0:
            raise forms.ValidationError(
                "El precio no puede ser negativo."
            )

        return precio


CompraItemFormSet = inlineformset_factory(
    Compra,
    CompraItem,
    form=CompraItemForm,
    extra=1,
    can_delete=True,
    min_num=1,
    validate_min=True,
)

class VentaForm(forms.ModelForm):
    class Meta:
        model = Venta

        fields = [
            "fecha",
            "tipo",
            "cliente",
            "vendedor",
            "zona",
            "flujo_pago",
            "cuenta_pago",
            "observacion",
            "activo",
        ]

        widgets = {
            "fecha": forms.DateInput(
                attrs={
                    "class": "form-control",
                    "type": "date",
                }
            ),
            "tipo": forms.Select(
                attrs={
                    "class": "form-select",
                    "id": "id_tipo_venta",
                }
            ),
            "cliente": forms.Select(
                attrs={
                    "class": "form-select",
                    "id": "id_cliente",
                }
            ),
            "vendedor": forms.Select(
                attrs={
                    "class": "form-select",
                    "id": "id_vendedor",
                }
            ),
            "zona": forms.Select(
                attrs={
                    "class": "form-select",
                    "id": "id_zona",
                }
            ),
            "flujo_pago": forms.Select(
                attrs={
                    "class": "form-select",
                    "id": "id_flujo_pago",
                }
            ),
            "cuenta_pago": forms.Select(
                attrs={
                    "class": "form-select",
                    "id": "id_cuenta_pago",
                }
            ),
            "observacion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 3,
                    "placeholder": "Observación general de la venta",
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        clientes = Cliente.objects.filter(
            activo=True
        ).order_by("nombre")

        vendedores = Vendedor.objects.filter(
            activo=True
        ).order_by("nombre")

        zonas = Zona.objects.filter(
            activo=True
        ).order_by("nombre")

        flujos = FlujoPago.objects.filter(
            activo=True
        ).order_by("nombre")

        cuentas = CuentaPago.objects.filter(
            activo=True
        ).order_by("banco", "titular")

        if self.instance and self.instance.pk:
            if self.instance.cliente_id:
                clientes = (
                    Cliente.objects.filter(activo=True)
                    | Cliente.objects.filter(
                        pk=self.instance.cliente_id
                    )
                ).distinct().order_by("nombre")

            if self.instance.vendedor_id:
                vendedores = (
                    Vendedor.objects.filter(activo=True)
                    | Vendedor.objects.filter(
                        pk=self.instance.vendedor_id
                    )
                ).distinct().order_by("nombre")

            if self.instance.zona_id:
                zonas = (
                    Zona.objects.filter(activo=True)
                    | Zona.objects.filter(
                        pk=self.instance.zona_id
                    )
                ).distinct().order_by("nombre")

            if self.instance.flujo_pago_id:
                flujos = (
                    FlujoPago.objects.filter(activo=True)
                    | FlujoPago.objects.filter(
                        pk=self.instance.flujo_pago_id
                    )
                ).distinct().order_by("nombre")

            if self.instance.cuenta_pago_id:
                cuentas = (
                    CuentaPago.objects.filter(activo=True)
                    | CuentaPago.objects.filter(
                        pk=self.instance.cuenta_pago_id
                    )
                ).distinct().order_by(
                    "banco",
                    "titular",
                )

        self.fields["cliente"].queryset = clientes
        self.fields["vendedor"].queryset = vendedores
        self.fields["zona"].queryset = zonas
        self.fields["flujo_pago"].queryset = flujos
        self.fields["cuenta_pago"].queryset = cuentas

        self.fields["cliente"].empty_label = "Selecciona un cliente"
        self.fields["vendedor"].empty_label = "Selecciona un vendedor"
        self.fields["zona"].empty_label = "Selecciona una zona"
        self.fields["flujo_pago"].empty_label = "Sin flujo de pago"
        self.fields["cuenta_pago"].empty_label = "Sin cuenta de pago"

        self.fields["flujo_pago"].required = False
        self.fields["cuenta_pago"].required = False
        self.fields["observacion"].required = False

    def clean(self):
        cleaned_data = super().clean()

        tipo = cleaned_data.get("tipo")
        flujo_pago = cleaned_data.get("flujo_pago")

        if (
            tipo == Venta.TipoVenta.CONTADO
            and flujo_pago is None
        ):
            self.add_error(
                "flujo_pago",
                "Las ventas de contado requieren un flujo de pago.",
            )

        return cleaned_data


class VentaItemForm(forms.ModelForm):
    class Meta:
        model = VentaItem

        fields = [
            "producto",
            "centro_costo",
            "cantidad",
            "precio_unitario",
            "observacion",
        ]

        widgets = {
            "producto": forms.Select(
                attrs={
                    "class": "form-select item-producto",
                }
            ),
            "centro_costo": forms.Select(
                attrs={
                    "class": "form-select item-centro",
                }
            ),
            "cantidad": forms.NumberInput(
                attrs={
                    "class": "form-control item-cantidad",
                    "min": "0.001",
                    "step": "0.001",
                }
            ),
            "precio_unitario": forms.NumberInput(
                attrs={
                    "class": "form-control item-precio",
                    "min": "0",
                    "step": "0.01",
                }
            ),
            "observacion": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Observación opcional",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        productos = Producto.objects.filter(
            activo=True
        ).select_related(
            "centro_costo"
        ).order_by("nombre")

        centros = CentroCosto.objects.filter(
            activo=True
        ).order_by(
            "prioridad",
            "nombre",
        )

        if self.instance and self.instance.pk:
            if self.instance.producto_id:
                productos = (
                    Producto.objects.filter(activo=True)
                    | Producto.objects.filter(
                        pk=self.instance.producto_id
                    )
                ).distinct().order_by("nombre")

            if self.instance.centro_costo_id:
                centros = (
                    CentroCosto.objects.filter(activo=True)
                    | CentroCosto.objects.filter(
                        pk=self.instance.centro_costo_id
                    )
                ).distinct().order_by(
                    "prioridad",
                    "nombre",
                )

        self.fields["producto"].queryset = productos
        self.fields["centro_costo"].queryset = centros

        self.fields["producto"].empty_label = "Selecciona un producto"
        self.fields["centro_costo"].empty_label = "Selecciona un centro"

        self.fields["observacion"].required = False

    def clean_cantidad(self):
        cantidad = self.cleaned_data.get("cantidad")

        if cantidad is None or cantidad <= 0:
            raise forms.ValidationError(
                "La cantidad debe ser superior a cero."
            )

        return cantidad

    def clean_precio_unitario(self):
        precio = self.cleaned_data.get("precio_unitario")

        if precio is None or precio < 0:
            raise forms.ValidationError(
                "El precio no puede ser negativo."
            )

        return precio


VentaItemFormSet = inlineformset_factory(
    Venta,
    VentaItem,
    form=VentaItemForm,
    extra=1,
    can_delete=True,
    min_num=1,
    validate_min=True,
)

class AbonoForm(forms.ModelForm):
    class Meta:
        model = Abono

        fields = [
            "fecha",
            "valor",
            "flujo_pago",
            "cuenta_pago",
            "referencia",
            "observacion",
            "activo",
        ]

        widgets = {
            "fecha": forms.DateInput(
                attrs={
                    "class": "form-control",
                    "type": "date",
                }
            ),
            "valor": forms.NumberInput(
                attrs={
                    "class": "form-control",
                    "min": "0.01",
                    "step": "0.01",
                    "placeholder": "Valor recibido",
                }
            ),
            "flujo_pago": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "cuenta_pago": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "referencia": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": (
                        "Opcional: número de comprobante "
                        "o referencia"
                    ),
                    "autocomplete": "off",
                }
            ),
            "observacion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 3,
                    "placeholder": "Observación opcional",
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def __init__(self, *args, venta=None, **kwargs):
        super().__init__(*args, **kwargs)

        self.venta = venta

        flujos = FlujoPago.objects.filter(
            activo=True
        ).order_by("nombre")

        cuentas = CuentaPago.objects.filter(
            activo=True
        ).order_by(
            "banco",
            "titular",
        )

        if self.instance and self.instance.pk:
            if self.instance.flujo_pago_id:
                flujos = (
                    FlujoPago.objects.filter(activo=True)
                    | FlujoPago.objects.filter(
                        pk=self.instance.flujo_pago_id
                    )
                ).distinct().order_by("nombre")

            if self.instance.cuenta_pago_id:
                cuentas = (
                    CuentaPago.objects.filter(activo=True)
                    | CuentaPago.objects.filter(
                        pk=self.instance.cuenta_pago_id
                    )
                ).distinct().order_by(
                    "banco",
                    "titular",
                )

        self.fields["flujo_pago"].queryset = flujos
        self.fields["cuenta_pago"].queryset = cuentas

        self.fields["flujo_pago"].empty_label = (
            "Selecciona un flujo de pago"
        )

        self.fields["cuenta_pago"].empty_label = (
            "Sin cuenta de pago"
        )

        self.fields["cuenta_pago"].required = False
        self.fields["referencia"].required = False
        self.fields["observacion"].required = False

    def clean_valor(self):
        valor = self.cleaned_data.get("valor")

        if valor is None or valor <= 0:
            raise forms.ValidationError(
                "El valor del abono debe ser superior a cero."
            )

        venta = self.venta

        if venta is None and self.instance.pk:
            venta = self.instance.venta

        if venta is None:
            return valor

        abonos_anteriores = venta.abonos.filter(
            activo=True
        )

        if self.instance.pk:
            abonos_anteriores = abonos_anteriores.exclude(
                pk=self.instance.pk
            )

        total_abonado = sum(
            (
                abono.valor
                for abono in abonos_anteriores
            ),
            Decimal("0.00"),
        )

        saldo_disponible = (
            venta.valor_total
            - total_abonado
        )

        if valor > saldo_disponible:
            raise forms.ValidationError(
                "El valor del abono no puede superar "
                f"el saldo disponible de "
                f"${saldo_disponible:,.2f}."
            )

        return valor
    
class MovimientoCajaForm(forms.ModelForm):
    class Meta:
        model = MovimientoCaja

        fields = [
            "fecha",
            "tipo",
            "concepto",
            "valor",
            "flujo_pago",
            "cuenta_pago",
            "referencia",
            "observacion",
            "activo",
        ]

        widgets = {
            "fecha": forms.DateInput(
                attrs={
                    "class": "form-control",
                    "type": "date",
                }
            ),
            "tipo": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "concepto": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": "Ejemplo: Pago de transporte",
                    "autocomplete": "off",
                }
            ),
            "valor": forms.NumberInput(
                attrs={
                    "class": "form-control",
                    "min": "0.01",
                    "step": "0.01",
                    "placeholder": "Valor del movimiento",
                }
            ),
            "flujo_pago": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "cuenta_pago": forms.Select(
                attrs={
                    "class": "form-select",
                }
            ),
            "referencia": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "placeholder": (
                        "Opcional: comprobante, factura "
                        "o número de referencia"
                    ),
                    "autocomplete": "off",
                }
            ),
            "observacion": forms.Textarea(
                attrs={
                    "class": "form-control",
                    "rows": 4,
                    "placeholder": "Información adicional opcional",
                }
            ),
            "activo": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        flujos = FlujoPago.objects.filter(
            activo=True
        ).order_by("nombre")

        cuentas = CuentaPago.objects.filter(
            activo=True
        ).order_by(
            "banco",
            "titular",
        )

        if self.instance and self.instance.pk:
            if self.instance.flujo_pago_id:
                flujos = (
                    FlujoPago.objects.filter(activo=True)
                    | FlujoPago.objects.filter(
                        pk=self.instance.flujo_pago_id
                    )
                ).distinct().order_by("nombre")

            if self.instance.cuenta_pago_id:
                cuentas = (
                    CuentaPago.objects.filter(activo=True)
                    | CuentaPago.objects.filter(
                        pk=self.instance.cuenta_pago_id
                    )
                ).distinct().order_by(
                    "banco",
                    "titular",
                )

        self.fields["flujo_pago"].queryset = flujos
        self.fields["cuenta_pago"].queryset = cuentas

        self.fields["flujo_pago"].empty_label = (
            "Selecciona un flujo de pago"
        )

        self.fields["cuenta_pago"].empty_label = (
            "Sin cuenta de pago"
        )

        self.fields["cuenta_pago"].required = False
        self.fields["referencia"].required = False
        self.fields["observacion"].required = False

    def clean_concepto(self):
        concepto = self.cleaned_data["concepto"].strip()

        if not concepto:
            raise forms.ValidationError(
                "El concepto es obligatorio."
            )

        return concepto

    def clean_valor(self):
        valor = self.cleaned_data.get("valor")

        if valor is None or valor <= 0:
            raise forms.ValidationError(
                "El valor debe ser superior a cero."
            )

        return valor
    
class UsuarioCrearForm(UserCreationForm):
    first_name = forms.CharField(
        label="Nombres",
        max_length=150,
        required=True,
        widget=forms.TextInput(
            attrs={
                "class": "form-control",
                "autocomplete": "given-name",
            }
        ),
    )

    last_name = forms.CharField(
        label="Apellidos",
        max_length=150,
        required=True,
        widget=forms.TextInput(
            attrs={
                "class": "form-control",
                "autocomplete": "family-name",
            }
        ),
    )

    email = forms.EmailField(
        label="Correo electrónico",
        required=False,
        widget=forms.EmailInput(
            attrs={
                "class": "form-control",
                "autocomplete": "email",
            }
        ),
    )

    rol = forms.ModelChoiceField(
        label="Rol",
        queryset=Group.objects.none(),
        required=True,
        empty_label="Selecciona un rol",
        widget=forms.Select(
            attrs={
                "class": "form-select",
            }
        ),
    )

    class Meta:
        model = User

        fields = [
            "username",
            "first_name",
            "last_name",
            "email",
            "rol",
            "password1",
            "password2",
            "is_active",
        ]

        widgets = {
            "username": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "autocomplete": "username",
                }
            ),
            "is_active": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        self.fields["rol"].queryset = Group.objects.order_by(
            "name"
        )

        self.fields["password1"].widget.attrs.update(
            {
                "class": "form-control",
                "autocomplete": "new-password",
            }
        )

        self.fields["password2"].widget.attrs.update(
            {
                "class": "form-control",
                "autocomplete": "new-password",
            }
        )

        self.fields["is_active"].initial = True

    def clean_email(self):
        email = self.cleaned_data.get(
            "email",
            "",
        ).strip().lower()

        if email and User.objects.filter(
            email__iexact=email
        ).exists():
            raise forms.ValidationError(
                "Ya existe un usuario con este correo."
            )

        return email

    def save(self, commit=True):
        usuario = super().save(
            commit=False
        )

        usuario.first_name = self.cleaned_data[
            "first_name"
        ].strip()

        usuario.last_name = self.cleaned_data[
            "last_name"
        ].strip()

        usuario.email = self.cleaned_data.get(
            "email",
            "",
        ).strip().lower()

        if commit:
            usuario.save()

            usuario.groups.set(
                [
                    self.cleaned_data["rol"]
                ]
            )

        return usuario


class UsuarioEditarForm(forms.ModelForm):
    rol = forms.ModelChoiceField(
        label="Rol",
        queryset=Group.objects.none(),
        required=True,
        empty_label="Selecciona un rol",
        widget=forms.Select(
            attrs={
                "class": "form-select",
            }
        ),
    )

    class Meta:
        model = User

        fields = [
            "username",
            "first_name",
            "last_name",
            "email",
            "rol",
            "is_active",
        ]

        widgets = {
            "username": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "autocomplete": "username",
                }
            ),
            "first_name": forms.TextInput(
                attrs={
                    "class": "form-control",
                }
            ),
            "last_name": forms.TextInput(
                attrs={
                    "class": "form-control",
                }
            ),
            "email": forms.EmailInput(
                attrs={
                    "class": "form-control",
                }
            ),
            "is_active": forms.CheckboxInput(
                attrs={
                    "class": "form-check-input",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        self.fields["rol"].queryset = Group.objects.order_by(
            "name"
        )

        grupo_actual = self.instance.groups.first()

        if grupo_actual:
            self.fields["rol"].initial = grupo_actual

        self.fields["first_name"].required = True
        self.fields["last_name"].required = True
        self.fields["email"].required = False

    def clean_email(self):
        email = self.cleaned_data.get(
            "email",
            "",
        ).strip().lower()

        consulta = User.objects.filter(
            email__iexact=email
        ).exclude(
            pk=self.instance.pk
        )

        if email and consulta.exists():
            raise forms.ValidationError(
                "Ya existe otro usuario con este correo."
            )

        return email

    def save(self, commit=True):
        usuario = super().save(
            commit=False
        )

        usuario.first_name = usuario.first_name.strip()
        usuario.last_name = usuario.last_name.strip()
        usuario.email = usuario.email.strip().lower()

        if commit:
            usuario.save()

            usuario.groups.set(
                [
                    self.cleaned_data["rol"]
                ]
            )

        return usuario


class UsuarioCambiarPasswordForm(SetPasswordForm):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        self.fields["new_password1"].widget.attrs.update(
            {
                "class": "form-control",
                "autocomplete": "new-password",
            }
        )

        self.fields["new_password2"].widget.attrs.update(
            {
                "class": "form-control",
                "autocomplete": "new-password",
            }
        )

class MiPerfilForm(forms.ModelForm):
    class Meta:
        model = User

        fields = [
            "first_name",
            "last_name",
            "email",
        ]

        widgets = {
            "first_name": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "autocomplete": "given-name",
                    "placeholder": "Nombres",
                }
            ),
            "last_name": forms.TextInput(
                attrs={
                    "class": "form-control",
                    "autocomplete": "family-name",
                    "placeholder": "Apellidos",
                }
            ),
            "email": forms.EmailInput(
                attrs={
                    "class": "form-control",
                    "autocomplete": "email",
                    "placeholder": "Correo electrónico",
                }
            ),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        self.fields["first_name"].required = True
        self.fields["last_name"].required = True
        self.fields["email"].required = False

    def clean_first_name(self):
        nombre = self.cleaned_data["first_name"].strip()

        if not nombre:
            raise forms.ValidationError(
                "Los nombres son obligatorios."
            )

        return nombre

    def clean_last_name(self):
        apellido = self.cleaned_data["last_name"].strip()

        if not apellido:
            raise forms.ValidationError(
                "Los apellidos son obligatorios."
            )

        return apellido

    def clean_email(self):
        correo = self.cleaned_data.get(
            "email",
            "",
        ).strip().lower()

        if correo:
            existe = User.objects.filter(
                email__iexact=correo
            ).exclude(
                pk=self.instance.pk
            ).exists()

            if existe:
                raise forms.ValidationError(
                    "Este correo ya está registrado "
                    "por otro usuario."
                )

        return correo


class MiPasswordChangeForm(PasswordChangeForm):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        self.fields[
            "old_password"
        ].widget.attrs.update(
            {
                "class": "form-control",
                "autocomplete": "current-password",
                "placeholder": "Contraseña actual",
            }
        )

        self.fields[
            "new_password1"
        ].widget.attrs.update(
            {
                "class": "form-control",
                "autocomplete": "new-password",
                "placeholder": "Nueva contraseña",
            }
        )

        self.fields[
            "new_password2"
        ].widget.attrs.update(
            {
                "class": "form-control",
                "autocomplete": "new-password",
                "placeholder": "Confirmar nueva contraseña",
            }
        )