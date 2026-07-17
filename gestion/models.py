from decimal import Decimal

from django.core.exceptions import ValidationError
from django.core.validators import MinValueValidator
from django.db import models

class ModeloBase(models.Model):
    """
    Campos comunes para los catálogos del sistema.
    """

    activo = models.BooleanField(
        default=True,
        verbose_name="Activo",
    )

    creado_en = models.DateTimeField(
        auto_now_add=True,
        verbose_name="Fecha de creación",
    )

    actualizado_en = models.DateTimeField(
        auto_now=True,
        verbose_name="Última actualización",
    )

    class Meta:
        abstract = True


class Vendedor(ModeloBase):
    nombre = models.CharField(
        max_length=255,
        unique=True,
        verbose_name="Nombre",
    )

    descripcion = models.TextField(
        blank=True,
        verbose_name="Descripción",
    )

    class Meta:
        ordering = ["nombre"]
        verbose_name = "Vendedor"
        verbose_name_plural = "Vendedores"

    def __str__(self):
        return self.nombre


class Zona(ModeloBase):
    nombre = models.CharField(
        max_length=255,
        unique=True,
        verbose_name="Nombre",
    )

    descripcion = models.TextField(
        blank=True,
        verbose_name="Descripción",
    )

    class Meta:
        ordering = ["nombre"]
        verbose_name = "Zona"
        verbose_name_plural = "Zonas"

    def __str__(self):
        return self.nombre


class CentroCosto(ModeloBase):
    nombre = models.CharField(
        max_length=255,
        unique=True,
        verbose_name="Nombre",
    )

    codigo = models.CharField(
        max_length=50,
        unique=True,
        verbose_name="Código",
    )

    prioridad = models.PositiveIntegerField(
        default=1,
        verbose_name="Prioridad",
    )

    color = models.CharField(
        max_length=20,
        default="#FDBD16",
        verbose_name="Color",
    )

    aplicar_auto_en_pagos = models.BooleanField(
        default=False,
        verbose_name="Aplicar automáticamente en abonos",
    )

    descripcion = models.TextField(
        blank=True,
        verbose_name="Descripción",
    )

    class Meta:
        ordering = ["prioridad", "nombre"]
        verbose_name = "Centro de costo"
        verbose_name_plural = "Centros de costo"

    def __str__(self):
        return f"{self.nombre} ({self.codigo})"


class Producto(ModeloBase):
    nombre = models.CharField(
        max_length=255,
        verbose_name="Nombre",
    )

    centro_costo = models.ForeignKey(
        CentroCosto,
        on_delete=models.PROTECT,
        related_name="productos",
        verbose_name="Centro de costo",
    )

    descripcion = models.TextField(
        blank=True,
        verbose_name="Descripción",
    )

    class Meta:
        ordering = ["nombre"]
        verbose_name = "Producto"
        verbose_name_plural = "Productos"

        constraints = [
            models.UniqueConstraint(
                fields=["nombre", "centro_costo"],
                name="producto_unico_por_centro_costo",
            ),
        ]

    def __str__(self):
        return self.nombre


class Proveedor(ModeloBase):
    nombre = models.CharField(
        max_length=255,
        unique=True,
        verbose_name="Nombre",
    )

    telefono = models.CharField(
        max_length=50,
        blank=True,
        verbose_name="Teléfono",
    )

    direccion = models.TextField(
        blank=True,
        verbose_name="Dirección",
    )

    observacion = models.TextField(
        blank=True,
        verbose_name="Observación",
    )

    class Meta:
        ordering = ["nombre"]
        verbose_name = "Proveedor"
        verbose_name_plural = "Proveedores"

    def __str__(self):
        return self.nombre


class FlujoPago(ModeloBase):
    nombre = models.CharField(
        max_length=255,
        unique=True,
        verbose_name="Nombre",
    )

    descripcion = models.TextField(
        blank=True,
        verbose_name="Descripción",
    )

    class Meta:
        ordering = ["nombre"]
        verbose_name = "Flujo de pago"
        verbose_name_plural = "Flujos de pago"

    def __str__(self):
        return self.nombre


class CuentaPago(ModeloBase):
    banco = models.CharField(
        max_length=255,
        verbose_name="Banco",
    )

    titular = models.CharField(
        max_length=255,
        verbose_name="Titular",
    )

    numero_cuenta = models.CharField(
        max_length=100,
        verbose_name="Número de cuenta",
    )

    numero_documento = models.CharField(
        max_length=100,
        blank=True,
        verbose_name="Número de documento",
    )

    telefono_soporte = models.CharField(
        max_length=50,
        blank=True,
        verbose_name="Teléfono de soporte",
    )

    notas_pago = models.TextField(
        blank=True,
        verbose_name="Notas de pago",
    )

    class Meta:
        ordering = ["banco", "titular"]
        verbose_name = "Cuenta de pago"
        verbose_name_plural = "Cuentas de pago"

        constraints = [
            models.UniqueConstraint(
                fields=["banco", "numero_cuenta"],
                name="cuenta_bancaria_unica",
            ),
        ]

    def __str__(self):
        ultimos_digitos = self.numero_cuenta[-4:]
        return f"{self.banco} •••• {ultimos_digitos}"


class Cliente(ModeloBase):
    nombre = models.CharField(
        max_length=255,
        verbose_name="Nombre",
    )

    telefono = models.CharField(
        max_length=50,
        blank=True,
        verbose_name="Teléfono",
    )

    direccion = models.TextField(
        blank=True,
        verbose_name="Dirección",
    )

    zona = models.ForeignKey(
        Zona,
        on_delete=models.PROTECT,
        related_name="clientes",
        verbose_name="Zona",
    )

    vendedor = models.ForeignKey(
        Vendedor,
        on_delete=models.PROTECT,
        related_name="clientes",
        verbose_name="Vendedor",
    )

    cuenta_pago = models.ForeignKey(
        CuentaPago,
        on_delete=models.SET_NULL,
        related_name="clientes",
        null=True,
        blank=True,
        verbose_name="Cuenta de pago",
    )

    observacion = models.TextField(
        blank=True,
        verbose_name="Observación",
    )

    class Meta:
        ordering = ["nombre"]
        verbose_name = "Cliente"
        verbose_name_plural = "Clientes"

    def __str__(self):
        return self.nombre


class DescripcionCompra(ModeloBase):
    nombre = models.CharField(
        max_length=255,
        verbose_name="Nombre",
    )

    departamento = models.CharField(
        max_length=255,
        verbose_name="Departamento",
    )

    fuente = models.CharField(
        max_length=255,
        verbose_name="Fuente",
    )

    centro_costo_predeterminado = models.ForeignKey(
        CentroCosto,
        on_delete=models.PROTECT,
        related_name="descripciones_compra",
        verbose_name="Centro de costo predeterminado",
    )

    descripcion = models.TextField(
        blank=True,
        verbose_name="Descripción adicional",
    )

    class Meta:
        ordering = ["nombre"]
        verbose_name = "Descripción de compra"
        verbose_name_plural = "Descripciones de compra"

        constraints = [
            models.UniqueConstraint(
                fields=[
                    "nombre",
                    "departamento",
                    "fuente",
                    "centro_costo_predeterminado",
                ],
                name="descripcion_compra_unica",
            ),
        ]

    def __str__(self):
        return self.nombre

from decimal import Decimal

from django.core.validators import MinValueValidator
from django.db import models


class Compra(ModeloBase):
    numero_compra = models.CharField(
        max_length=50,
        unique=True,
        verbose_name="Número de compra",
    )

    fecha = models.DateField(
        verbose_name="Fecha",
    )

    proveedor = models.ForeignKey(
        Proveedor,
        on_delete=models.PROTECT,
        related_name="compras",
        verbose_name="Proveedor",
    )

    numero_factura = models.CharField(
        max_length=100,
        blank=True,
        verbose_name="Número de factura",
    )

    flujo_pago = models.ForeignKey(
        FlujoPago,
        on_delete=models.PROTECT,
        related_name="compras",
        verbose_name="Flujo de pago",
    )

    cuenta_pago = models.ForeignKey(
        CuentaPago,
        on_delete=models.SET_NULL,
        related_name="compras",
        null=True,
        blank=True,
        verbose_name="Cuenta de pago",
    )

    observacion = models.TextField(
        blank=True,
        verbose_name="Observación",
    )

    valor_total = models.DecimalField(
        max_digits=14,
        decimal_places=2,
        default=Decimal("0.00"),
        validators=[
            MinValueValidator(Decimal("0.00")),
        ],
        verbose_name="Valor total",
    )

    class Meta:
        ordering = [
            "-fecha",
            "-id",
        ]

        verbose_name = "Compra"
        verbose_name_plural = "Compras"

    def __str__(self):
        return self.numero_compra

    def calcular_total(self):
        total = sum(
            (
                item.valor_total
                for item in self.items.all()
            ),
            Decimal("0.00"),
        )

        self.valor_total = total

        self.save(
            update_fields=[
                "valor_total",
                "actualizado_en",
            ]
        )

        return total


class CompraItem(models.Model):
    compra = models.ForeignKey(
        Compra,
        on_delete=models.CASCADE,
        related_name="items",
        verbose_name="Compra",
    )

    descripcion_compra = models.ForeignKey(
        DescripcionCompra,
        on_delete=models.PROTECT,
        related_name="items_compra",
        verbose_name="Concepto de compra",
    )

    centro_costo = models.ForeignKey(
        CentroCosto,
        on_delete=models.PROTECT,
        related_name="items_compra",
        verbose_name="Centro de costo",
    )

    unidad = models.CharField(
        max_length=50,
        blank=True,
        verbose_name="Unidad",
    )

    cantidad = models.DecimalField(
        max_digits=14,
        decimal_places=3,
        default=Decimal("1.000"),
        validators=[
            MinValueValidator(Decimal("0.001")),
        ],
        verbose_name="Cantidad",
    )

    precio_unitario = models.DecimalField(
        max_digits=14,
        decimal_places=2,
        validators=[
            MinValueValidator(Decimal("0.00")),
        ],
        verbose_name="Precio unitario",
    )

    valor_total = models.DecimalField(
        max_digits=14,
        decimal_places=2,
        default=Decimal("0.00"),
        validators=[
            MinValueValidator(Decimal("0.00")),
        ],
        verbose_name="Valor total",
    )

    observacion = models.TextField(
        blank=True,
        verbose_name="Observación",
    )

    class Meta:
        ordering = ["id"]

        verbose_name = "Detalle de compra"
        verbose_name_plural = "Detalles de compra"

    def __str__(self):
        return (
            f"{self.compra.numero_compra} - "
            f"{self.descripcion_compra.nombre}"
        )

    def save(self, *args, **kwargs):
        cantidad = self.cantidad or Decimal("0.00")
        precio = self.precio_unitario or Decimal("0.00")

        self.valor_total = cantidad * precio

        super().save(*args, **kwargs)

class Venta(ModeloBase):
    class TipoVenta(models.TextChoices):
        CONTADO = "CONTADO", "Contado"
        CREDITO = "CREDITO", "Crédito"

    numero_venta = models.CharField(
        max_length=50,
        unique=True,
        verbose_name="Número de venta",
    )

    fecha = models.DateField(
        verbose_name="Fecha",
    )

    tipo = models.CharField(
        max_length=10,
        choices=TipoVenta.choices,
        default=TipoVenta.CONTADO,
        verbose_name="Tipo de venta",
    )

    cliente = models.ForeignKey(
        Cliente,
        on_delete=models.PROTECT,
        related_name="ventas",
        verbose_name="Cliente",
    )

    vendedor = models.ForeignKey(
        Vendedor,
        on_delete=models.PROTECT,
        related_name="ventas",
        verbose_name="Vendedor",
    )

    zona = models.ForeignKey(
        Zona,
        on_delete=models.PROTECT,
        related_name="ventas",
        verbose_name="Zona",
    )

    flujo_pago = models.ForeignKey(
        FlujoPago,
        on_delete=models.PROTECT,
        related_name="ventas",
        null=True,
        blank=True,
        verbose_name="Flujo de pago",
    )

    cuenta_pago = models.ForeignKey(
        CuentaPago,
        on_delete=models.SET_NULL,
        related_name="ventas",
        null=True,
        blank=True,
        verbose_name="Cuenta de pago",
    )

    observacion = models.TextField(
        blank=True,
        verbose_name="Observación",
    )

    valor_total = models.DecimalField(
        max_digits=14,
        decimal_places=2,
        default=Decimal("0.00"),
        validators=[
            MinValueValidator(Decimal("0.00")),
        ],
        verbose_name="Valor total",
    )

    class Meta:
        ordering = [
            "-fecha",
            "-id",
        ]

        verbose_name = "Venta"
        verbose_name_plural = "Ventas"

    def __str__(self):
        return self.numero_venta

    def calcular_total(self):
        total = sum(
            (
                item.valor_total
                for item in self.items.all()
            ),
            Decimal("0.00"),
        )

        self.valor_total = total

        self.save(
            update_fields=[
                "valor_total",
                "actualizado_en",
            ]
        )

        return total

    @property
    def total_abonado(self):
        return sum(
            (
                abono.valor
                for abono in self.abonos.filter(
                    activo=True
                )
            ),
            Decimal("0.00"),
        )

    @property
    def saldo_pendiente(self):
        saldo = (
            self.valor_total
            - self.total_abonado
        )

        return max(
            saldo,
            Decimal("0.00"),
        )

    @property
    def estado_cartera(self):
        if self.tipo != self.TipoVenta.CREDITO:
            return "NO_APLICA"

        if self.saldo_pendiente <= Decimal("0.00"):
            return "PAGADA"

        if self.total_abonado > Decimal("0.00"):
            return "PARCIAL"

        return "PENDIENTE"
    

class VentaItem(models.Model):
    venta = models.ForeignKey(
        Venta,
        on_delete=models.CASCADE,
        related_name="items",
        verbose_name="Venta",
    )

    producto = models.ForeignKey(
        Producto,
        on_delete=models.PROTECT,
        related_name="items_venta",
        verbose_name="Producto",
    )

    centro_costo = models.ForeignKey(
        CentroCosto,
        on_delete=models.PROTECT,
        related_name="items_venta",
        verbose_name="Centro de costo",
    )

    cantidad = models.DecimalField(
        max_digits=14,
        decimal_places=3,
        default=Decimal("1.000"),
        validators=[
            MinValueValidator(Decimal("0.001")),
        ],
        verbose_name="Cantidad",
    )

    precio_unitario = models.DecimalField(
        max_digits=14,
        decimal_places=2,
        validators=[
            MinValueValidator(Decimal("0.00")),
        ],
        verbose_name="Precio unitario",
    )

    valor_total = models.DecimalField(
        max_digits=14,
        decimal_places=2,
        default=Decimal("0.00"),
        validators=[
            MinValueValidator(Decimal("0.00")),
        ],
        verbose_name="Valor total",
    )

    observacion = models.TextField(
        blank=True,
        verbose_name="Observación",
    )

    class Meta:
        ordering = ["id"]

        verbose_name = "Detalle de venta"
        verbose_name_plural = "Detalles de venta"

    def __str__(self):
        return (
            f"{self.venta.numero_venta} - "
            f"{self.producto.nombre}"
        )

    def save(self, *args, **kwargs):
        cantidad = self.cantidad or Decimal("0.00")
        precio = self.precio_unitario or Decimal("0.00")

        self.valor_total = cantidad * precio

        if self.producto_id and not self.centro_costo_id:
            self.centro_costo = self.producto.centro_costo

        super().save(*args, **kwargs)

class Abono(ModeloBase):
    venta = models.ForeignKey(
        Venta,
        on_delete=models.PROTECT,
        related_name="abonos",
        verbose_name="Venta",
    )

    fecha = models.DateField(
        verbose_name="Fecha",
    )

    valor = models.DecimalField(
        max_digits=14,
        decimal_places=2,
        validators=[
            MinValueValidator(Decimal("0.01")),
        ],
        verbose_name="Valor del abono",
    )

    flujo_pago = models.ForeignKey(
        FlujoPago,
        on_delete=models.PROTECT,
        related_name="abonos",
        verbose_name="Flujo de pago",
    )

    cuenta_pago = models.ForeignKey(
        CuentaPago,
        on_delete=models.SET_NULL,
        related_name="abonos",
        null=True,
        blank=True,
        verbose_name="Cuenta de pago",
    )

    referencia = models.CharField(
        max_length=150,
        blank=True,
        verbose_name="Referencia del pago",
    )

    observacion = models.TextField(
        blank=True,
        verbose_name="Observación",
    )

    class Meta:
        ordering = [
            "-fecha",
            "-id",
        ]

        verbose_name = "Abono"
        verbose_name_plural = "Abonos"

    def __str__(self):
        return (
            f"Abono a {self.venta.numero_venta} "
            f"por ${self.valor}"
        )

    def clean(self):
        super().clean()

        if not self.venta_id:
            return

        if self.venta.tipo != Venta.TipoVenta.CREDITO:
            raise ValidationError(
                {
                    "venta": (
                        "Solo se pueden registrar abonos "
                        "en ventas a crédito."
                    )
                }
            )

        if self.valor is None:
            return

        saldo_disponible = self.venta.valor_total

        abonos_anteriores = self.venta.abonos.filter(
            activo=True
        )

        if self.pk:
            abonos_anteriores = abonos_anteriores.exclude(
                pk=self.pk
            )

        total_anterior = sum(
            (
                abono.valor
                for abono in abonos_anteriores
            ),
            Decimal("0.00"),
        )

        saldo_disponible -= total_anterior

        if self.valor > saldo_disponible:
            raise ValidationError(
                {
                    "valor": (
                        "El valor del abono no puede superar "
                        f"el saldo pendiente de ${saldo_disponible:,.2f}."
                    )
                }
            )
class MovimientoCaja(ModeloBase):
    class TipoMovimiento(models.TextChoices):
        INGRESO = "INGRESO", "Ingreso"
        EGRESO = "EGRESO", "Egreso"

    class OrigenMovimiento(models.TextChoices):
        VENTA = "VENTA", "Venta"
        ABONO = "ABONO", "Abono"
        COMPRA = "COMPRA", "Compra"
        MANUAL = "MANUAL", "Manual"

    fecha = models.DateField(
        verbose_name="Fecha",
    )

    tipo = models.CharField(
        max_length=10,
        choices=TipoMovimiento.choices,
        verbose_name="Tipo de movimiento",
    )

    origen = models.CharField(
        max_length=10,
        choices=OrigenMovimiento.choices,
        default=OrigenMovimiento.MANUAL,
        verbose_name="Origen",
    )

    concepto = models.CharField(
        max_length=200,
        verbose_name="Concepto",
    )

    valor = models.DecimalField(
        max_digits=14,
        decimal_places=2,
        validators=[
            MinValueValidator(Decimal("0.01")),
        ],
        verbose_name="Valor",
    )

    flujo_pago = models.ForeignKey(
        FlujoPago,
        on_delete=models.PROTECT,
        related_name="movimientos_caja",
        verbose_name="Flujo de pago",
    )

    cuenta_pago = models.ForeignKey(
        CuentaPago,
        on_delete=models.SET_NULL,
        related_name="movimientos_caja",
        null=True,
        blank=True,
        verbose_name="Cuenta de pago",
    )

    venta = models.ForeignKey(
        Venta,
        on_delete=models.PROTECT,
        related_name="movimientos_caja",
        null=True,
        blank=True,
        verbose_name="Venta relacionada",
    )

    abono = models.ForeignKey(
        Abono,
        on_delete=models.PROTECT,
        related_name="movimientos_caja",
        null=True,
        blank=True,
        verbose_name="Abono relacionado",
    )

    compra = models.ForeignKey(
        Compra,
        on_delete=models.PROTECT,
        related_name="movimientos_caja",
        null=True,
        blank=True,
        verbose_name="Compra relacionada",
    )

    referencia = models.CharField(
        max_length=150,
        blank=True,
        verbose_name="Referencia",
    )

    observacion = models.TextField(
        blank=True,
        verbose_name="Observación",
    )

    class Meta:
        ordering = [
            "-fecha",
            "-id",
        ]

        verbose_name = "Movimiento de caja"
        verbose_name_plural = "Movimientos de caja"

        constraints = [
            models.UniqueConstraint(
                fields=["venta"],
                name="movimiento_unico_por_venta",
            ),
            models.UniqueConstraint(
                fields=["abono"],
                name="movimiento_unico_por_abono",
            ),
            models.UniqueConstraint(
                fields=["compra"],
                name="movimiento_unico_por_compra",
            ),
        ]

    def __str__(self):
        return (
            f"{self.get_tipo_display()} - "
            f"{self.concepto} - "
            f"${self.valor}"
        )

    def clean(self):
        super().clean()

        if self.valor is not None and self.valor <= 0:
            raise ValidationError(
                {
                    "valor": (
                        "El valor del movimiento debe ser "
                        "superior a cero."
                    )
                }
            )

        relaciones = [
            self.venta_id,
            self.abono_id,
            self.compra_id,
        ]

        cantidad_relaciones = sum(
            1
            for relacion in relaciones
            if relacion is not None
        )

        if cantidad_relaciones > 1:
            raise ValidationError(
                "Un movimiento solamente puede estar relacionado "
                "con una venta, un abono o una compra."
            )

        if self.origen == self.OrigenMovimiento.VENTA:
            if not self.venta_id:
                raise ValidationError(
                    {
                        "venta": (
                            "Debes seleccionar la venta "
                            "que originó el movimiento."
                        )
                    }
                )

            if self.tipo != self.TipoMovimiento.INGRESO:
                raise ValidationError(
                    {
                        "tipo": (
                            "Los movimientos originados por ventas "
                            "deben ser ingresos."
                        )
                    }
                )

        elif self.origen == self.OrigenMovimiento.ABONO:
            if not self.abono_id:
                raise ValidationError(
                    {
                        "abono": (
                            "Debes seleccionar el abono "
                            "que originó el movimiento."
                        )
                    }
                )

            if self.tipo != self.TipoMovimiento.INGRESO:
                raise ValidationError(
                    {
                        "tipo": (
                            "Los movimientos originados por abonos "
                            "deben ser ingresos."
                        )
                    }
                )

        elif self.origen == self.OrigenMovimiento.COMPRA:
            if not self.compra_id:
                raise ValidationError(
                    {
                        "compra": (
                            "Debes seleccionar la compra "
                            "que originó el movimiento."
                        )
                    }
                )

            if self.tipo != self.TipoMovimiento.EGRESO:
                raise ValidationError(
                    {
                        "tipo": (
                            "Los movimientos originados por compras "
                            "deben ser egresos."
                        )
                    }
                )

        elif self.origen == self.OrigenMovimiento.MANUAL:
            if cantidad_relaciones > 0:
                raise ValidationError(
                    "Un movimiento manual no debe estar relacionado "
                    "con una venta, abono o compra."
                )

    def save(self, *args, **kwargs):
        self.full_clean()
        super().save(*args, **kwargs)

class RegistroActividad(models.Model):
    class TipoAccion(models.TextChoices):
        CREAR = "CREAR", "Crear"
        EDITAR = "EDITAR", "Editar"
        CAMBIAR_ESTADO = (
            "CAMBIAR_ESTADO",
            "Cambiar estado",
        )
        ELIMINAR = "ELIMINAR", "Eliminar"
        ACCEDER = "ACCEDER", "Acceder"
        OTRA = "OTRA", "Otra"

    usuario = models.ForeignKey(
        "auth.User",
        on_delete=models.SET_NULL,
        related_name="registros_actividad",
        null=True,
        blank=True,
        verbose_name="Usuario",
    )

    fecha_hora = models.DateTimeField(
        auto_now_add=True,
        db_index=True,
        verbose_name="Fecha y hora",
    )

    tipo_accion = models.CharField(
        max_length=20,
        choices=TipoAccion.choices,
        default=TipoAccion.OTRA,
        db_index=True,
        verbose_name="Tipo de acción",
    )

    metodo = models.CharField(
        max_length=10,
        verbose_name="Método HTTP",
    )

    nombre_ruta = models.CharField(
        max_length=150,
        blank=True,
        db_index=True,
        verbose_name="Nombre de la ruta",
    )

    ruta = models.CharField(
        max_length=500,
        verbose_name="Ruta",
    )

    modulo = models.CharField(
        max_length=100,
        blank=True,
        db_index=True,
        verbose_name="Módulo",
    )

    descripcion = models.CharField(
        max_length=500,
        blank=True,
        verbose_name="Descripción",
    )

    codigo_respuesta = models.PositiveSmallIntegerField(
        default=200,
        verbose_name="Código de respuesta",
    )

    exitoso = models.BooleanField(
        default=True,
        db_index=True,
        verbose_name="Operación exitosa",
    )

    direccion_ip = models.GenericIPAddressField(
        null=True,
        blank=True,
        verbose_name="Dirección IP",
    )

    agente_usuario = models.TextField(
        blank=True,
        verbose_name="Navegador o dispositivo",
    )

    class Meta:
        ordering = [
            "-fecha_hora",
            "-id",
        ]

        verbose_name = "Registro de actividad"
        verbose_name_plural = "Registros de actividad"

        indexes = [
            models.Index(
                fields=[
                    "usuario",
                    "fecha_hora",
                ],
                name="actividad_usuario_fecha_idx",
            ),
            models.Index(
                fields=[
                    "modulo",
                    "tipo_accion",
                ],
                name="actividad_modulo_tipo_idx",
            ),
        ]

    def __str__(self):
        usuario = (
            self.usuario.username
            if self.usuario
            else "Usuario desconocido"
        )

        return (
            f"{usuario} - "
            f"{self.get_tipo_accion_display()} - "
            f"{self.fecha_hora:%d/%m/%Y %H:%M}"
        )