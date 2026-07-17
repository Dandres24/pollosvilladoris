from django.contrib.auth.models import Group, Permission
from django.core.management.base import BaseCommand


ROLES_PERMISOS = {
    "Administrador": [
        "*",
    ],
    "Ventas": [
        "view_cliente",
        "add_cliente",
        "change_cliente",
        "view_producto",
        "view_vendedor",
        "view_zona",
        "view_venta",
        "add_venta",
        "change_venta",
        "view_ventaitem",
        "add_ventaitem",
        "change_ventaitem",
    ],
    "Compras": [
        "view_proveedor",
        "add_proveedor",
        "change_proveedor",
        "view_descripcioncompra",
        "add_descripcioncompra",
        "change_descripcioncompra",
        "view_centrocosto",
        "view_compra",
        "add_compra",
        "change_compra",
        "view_compraitem",
        "add_compraitem",
        "change_compraitem",
    ],
    "Cartera": [
        "view_cliente",
        "view_vendedor",
        "view_zona",
        "view_venta",
        "view_ventaitem",
        "view_abono",
        "add_abono",
        "change_abono",
        "view_flujopago",
        "view_cuentapago",
    ],
    "Caja": [
        "view_movimientocaja",
        "add_movimientocaja",
        "change_movimientocaja",
        "view_flujopago",
        "view_cuentapago",
        "view_venta",
        "view_compra",
        "view_abono",
    ],
    "Reportes": [
        "view_cliente",
        "view_producto",
        "view_vendedor",
        "view_zona",
        "view_proveedor",
        "view_centrocosto",
        "view_venta",
        "view_ventaitem",
        "view_compra",
        "view_compraitem",
        "view_abono",
        "view_movimientocaja",
        "view_flujopago",
        "view_cuentapago",
    ],
}


class Command(BaseCommand):
    help = "Crea o actualiza los roles y permisos del sistema."

    def handle(self, *args, **options):
        permisos_gestion = Permission.objects.filter(
            content_type__app_label="gestion"
        )

        for nombre_rol, codigos_permisos in ROLES_PERMISOS.items():
            grupo, creado = Group.objects.get_or_create(
                name=nombre_rol
            )

            grupo.permissions.clear()

            if "*" in codigos_permisos:
                grupo.permissions.set(
                    permisos_gestion
                )
            else:
                permisos = permisos_gestion.filter(
                    codename__in=codigos_permisos
                )

                grupo.permissions.set(
                    permisos
                )

            accion = (
                "creado"
                if creado
                else "actualizado"
            )

            self.stdout.write(
                self.style.SUCCESS(
                    f"Rol {nombre_rol} {accion} correctamente."
                )
            )

        self.stdout.write(
            self.style.SUCCESS(
                "Configuración de roles terminada."
            )
        )