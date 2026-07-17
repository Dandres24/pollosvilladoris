from django.contrib import admin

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
    RegistroActividad,
    Vendedor,
    Venta,
    VentaItem,
    Zona,
)


@admin.register(Vendedor)
class VendedorAdmin(admin.ModelAdmin):
    list_display = (
        "nombre",
        "activo",
        "actualizado_en",
    )

    list_filter = (
        "activo",
    )

    search_fields = (
        "nombre",
        "descripcion",
    )


@admin.register(Zona)
class ZonaAdmin(admin.ModelAdmin):
    list_display = (
        "nombre",
        "activo",
        "actualizado_en",
    )

    list_filter = (
        "activo",
    )

    search_fields = (
        "nombre",
        "descripcion",
    )


@admin.register(CentroCosto)
class CentroCostoAdmin(admin.ModelAdmin):
    list_display = (
        "nombre",
        "codigo",
        "prioridad",
        "color",
        "aplicar_auto_en_pagos",
        "activo",
    )

    list_filter = (
        "activo",
        "aplicar_auto_en_pagos",
    )

    search_fields = (
        "nombre",
        "codigo",
    )

    ordering = (
        "prioridad",
        "nombre",
    )


@admin.register(Producto)
class ProductoAdmin(admin.ModelAdmin):
    list_display = (
        "nombre",
        "centro_costo",
        "activo",
    )

    list_filter = (
        "activo",
        "centro_costo",
    )

    search_fields = (
        "nombre",
        "descripcion",
    )

    autocomplete_fields = (
        "centro_costo",
    )


@admin.register(Proveedor)
class ProveedorAdmin(admin.ModelAdmin):
    list_display = (
        "nombre",
        "telefono",
        "activo",
    )

    list_filter = (
        "activo",
    )

    search_fields = (
        "nombre",
        "telefono",
        "direccion",
    )


@admin.register(FlujoPago)
class FlujoPagoAdmin(admin.ModelAdmin):
    list_display = (
        "nombre",
        "activo",
    )

    list_filter = (
        "activo",
    )

    search_fields = (
        "nombre",
        "descripcion",
    )


@admin.register(CuentaPago)
class CuentaPagoAdmin(admin.ModelAdmin):
    list_display = (
        "banco",
        "titular",
        "cuenta_enmascarada",
        "activo",
    )

    list_filter = (
        "activo",
        "banco",
    )

    search_fields = (
        "banco",
        "titular",
        "numero_cuenta",
    )

    @admin.display(description="Cuenta")
    def cuenta_enmascarada(self, obj):
        ultimos_digitos = obj.numero_cuenta[-4:]
        return f"•••• {ultimos_digitos}"


@admin.register(Cliente)
class ClienteAdmin(admin.ModelAdmin):
    list_display = (
        "nombre",
        "telefono",
        "zona",
        "vendedor",
        "activo",
    )

    list_filter = (
        "activo",
        "zona",
        "vendedor",
    )

    search_fields = (
        "nombre",
        "telefono",
        "direccion",
    )

    autocomplete_fields = (
        "zona",
        "vendedor",
        "cuenta_pago",
    )


@admin.register(DescripcionCompra)
class DescripcionCompraAdmin(admin.ModelAdmin):
    list_display = (
        "nombre",
        "departamento",
        "fuente",
        "centro_costo_predeterminado",
        "activo",
    )

    list_filter = (
        "activo",
        "departamento",
        "fuente",
        "centro_costo_predeterminado",
    )

    search_fields = (
        "nombre",
        "departamento",
        "fuente",
    )

    autocomplete_fields = (
        "centro_costo_predeterminado",
    )


admin.site.site_header = "Pollos Villa Doris"
admin.site.site_title = "Administración"
admin.site.index_title = "Control de gestión"

class CompraItemInline(admin.TabularInline):
    model = CompraItem
    extra = 1

    fields = (
        "descripcion_compra",
        "centro_costo",
        "unidad",
        "cantidad",
        "precio_unitario",
        "valor_total",
        "observacion",
    )

    readonly_fields = (
        "valor_total",
    )


@admin.register(Compra)
class CompraAdmin(admin.ModelAdmin):
    list_display = (
        "numero_compra",
        "fecha",
        "proveedor",
        "numero_factura",
        "flujo_pago",
        "valor_total",
        "activo",
    )

    list_filter = (
        "activo",
        "fecha",
        "flujo_pago",
        "proveedor",
    )

    search_fields = (
        "numero_compra",
        "numero_factura",
        "proveedor__nombre",
        "observacion",
    )

    autocomplete_fields = (
        "proveedor",
        "flujo_pago",
        "cuenta_pago",
    )

    readonly_fields = (
        "valor_total",
        "creado_en",
        "actualizado_en",
    )

    date_hierarchy = "fecha"

    inlines = [
        CompraItemInline,
    ]

class VentaItemInline(admin.TabularInline):
    model = VentaItem
    extra = 1

    fields = (
        "producto",
        "centro_costo",
        "cantidad",
        "precio_unitario",
        "valor_total",
        "observacion",
    )

    readonly_fields = (
        "valor_total",
    )

    autocomplete_fields = (
        "producto",
        "centro_costo",
    )


class VentaItemInline(admin.TabularInline):
    model = VentaItem
    extra = 1

    fields = (
        "producto",
        "centro_costo",
        "cantidad",
        "precio_unitario",
        "valor_total",
        "observacion",
    )

    readonly_fields = (
        "valor_total",
    )

    autocomplete_fields = (
        "producto",
        "centro_costo",
    )


class AbonoInline(admin.TabularInline):
    model = Abono
    extra = 0

    fields = (
        "fecha",
        "valor",
        "flujo_pago",
        "cuenta_pago",
        "referencia",
        "activo",
    )

    autocomplete_fields = (
        "flujo_pago",
        "cuenta_pago",
    )


@admin.register(Venta)
class VentaAdmin(admin.ModelAdmin):
    list_display = (
        "numero_venta",
        "fecha",
        "tipo",
        "cliente",
        "vendedor",
        "zona",
        "valor_total",
        "mostrar_total_abonado",
        "mostrar_saldo",
        "activo",
    )

    list_filter = (
        "activo",
        "tipo",
        "fecha",
        "vendedor",
        "zona",
        "flujo_pago",
    )

    search_fields = (
        "numero_venta",
        "cliente__nombre",
        "cliente__telefono",
        "vendedor__nombre",
        "zona__nombre",
        "observacion",
    )

    autocomplete_fields = (
        "cliente",
        "vendedor",
        "zona",
        "flujo_pago",
        "cuenta_pago",
    )

    readonly_fields = (
        "valor_total",
        "creado_en",
        "actualizado_en",
    )

    date_hierarchy = "fecha"

    inlines = [
        VentaItemInline,
        AbonoInline,
    ]

    @admin.display(
        description="Total abonado"
    )
    def mostrar_total_abonado(self, obj):
        return obj.total_abonado

    @admin.display(
        description="Saldo pendiente"
    )
    def mostrar_saldo(self, obj):
        return obj.saldo_pendiente


@admin.register(Abono)
class AbonoAdmin(admin.ModelAdmin):
    list_display = (
        "venta",
        "fecha",
        "cliente",
        "valor",
        "flujo_pago",
        "cuenta_pago",
        "activo",
    )

    list_filter = (
        "activo",
        "fecha",
        "flujo_pago",
        "cuenta_pago",
    )

    search_fields = (
        "venta__numero_venta",
        "venta__cliente__nombre",
        "venta__cliente__telefono",
        "referencia",
        "observacion",
    )

    autocomplete_fields = (
        "venta",
        "flujo_pago",
        "cuenta_pago",
    )

    date_hierarchy = "fecha"

    readonly_fields = (
        "creado_en",
        "actualizado_en",
    )

    @admin.display(
        description="Cliente"
    )
    def cliente(self, obj):
        return obj.venta.cliente.nombre
    
@admin.register(MovimientoCaja)
class MovimientoCajaAdmin(admin.ModelAdmin):
    list_display = (
        "fecha",
        "tipo",
        "origen",
        "concepto",
        "valor",
        "flujo_pago",
        "cuenta_pago",
        "activo",
    )

    list_filter = (
        "activo",
        "tipo",
        "origen",
        "fecha",
        "flujo_pago",
        "cuenta_pago",
    )

    search_fields = (
        "concepto",
        "referencia",
        "observacion",
        "venta__numero_venta",
        "abono__venta__numero_venta",
        "compra__numero_compra",
    )

    autocomplete_fields = (
        "flujo_pago",
        "cuenta_pago",
        "venta",
        "abono",
        "compra",
    )

    readonly_fields = (
        "creado_en",
        "actualizado_en",
    )

    date_hierarchy = "fecha"

    fieldsets = (
        (
            "Información principal",
            {
                "fields": (
                    "fecha",
                    "tipo",
                    "origen",
                    "concepto",
                    "valor",
                )
            },
        ),
        (
            "Medio de pago",
            {
                "fields": (
                    "flujo_pago",
                    "cuenta_pago",
                )
            },
        ),
        (
            "Documento relacionado",
            {
                "fields": (
                    "venta",
                    "abono",
                    "compra",
                )
            },
        ),
        (
            "Información adicional",
            {
                "fields": (
                    "referencia",
                    "observacion",
                    "activo",
                )
            },
        ),
        (
            "Auditoría",
            {
                "fields": (
                    "creado_en",
                    "actualizado_en",
                )
            },
        ),
    )

@admin.register(RegistroActividad)
class RegistroActividadAdmin(admin.ModelAdmin):
    list_display = (
        "fecha_hora",
        "usuario",
        "tipo_accion",
        "modulo",
        "metodo",
        "codigo_respuesta",
        "exitoso",
        "direccion_ip",
    )

    list_filter = (
        "exitoso",
        "tipo_accion",
        "metodo",
        "modulo",
        "fecha_hora",
    )

    search_fields = (
        "usuario__username",
        "usuario__first_name",
        "usuario__last_name",
        "ruta",
        "nombre_ruta",
        "modulo",
        "descripcion",
        "direccion_ip",
    )

    readonly_fields = (
        "usuario",
        "fecha_hora",
        "tipo_accion",
        "metodo",
        "nombre_ruta",
        "ruta",
        "modulo",
        "descripcion",
        "codigo_respuesta",
        "exitoso",
        "direccion_ip",
        "agente_usuario",
    )

    date_hierarchy = "fecha_hora"

    ordering = (
        "-fecha_hora",
    )

    def has_add_permission(
        self,
        request,
    ):
        return False

    def has_change_permission(
        self,
        request,
        obj=None,
    ):
        return False

    def has_delete_permission(
        self,
        request,
        obj=None,
    ):
        return request.user.is_superuser