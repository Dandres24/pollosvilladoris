from decimal import Decimal

from django.db import transaction
from django.db.models.signals import post_save
from django.dispatch import receiver

from .models import (
    Abono,
    Compra,
    MovimientoCaja,
    Venta,
)


def inactivar_movimientos(queryset):
    queryset.filter(
        activo=True
    ).update(
        activo=False
    )


@transaction.atomic
def sincronizar_movimiento_venta(venta):
    movimientos = MovimientoCaja.objects.filter(
        venta=venta
    )

    debe_generar = (
        venta.activo
        and venta.tipo == Venta.TipoVenta.CONTADO
        and venta.flujo_pago_id is not None
        and venta.valor_total > Decimal("0.00")
    )

    if not debe_generar:
        inactivar_movimientos(movimientos)
        return

    movimiento = movimientos.first()

    datos = {
        "fecha": venta.fecha,
        "tipo": MovimientoCaja.TipoMovimiento.INGRESO,
        "origen": MovimientoCaja.OrigenMovimiento.VENTA,
        "concepto": (
            f"Venta de contado {venta.numero_venta}"
        ),
        "valor": venta.valor_total,
        "flujo_pago": venta.flujo_pago,
        "cuenta_pago": venta.cuenta_pago,
        "venta": venta,
        "abono": None,
        "compra": None,
        "referencia": venta.numero_venta,
        "observacion": (
            f"Ingreso automático generado por la venta "
            f"{venta.numero_venta} al cliente "
            f"{venta.cliente.nombre}."
        ),
        "activo": True,
    }

    if movimiento:
        for campo, valor in datos.items():
            setattr(
                movimiento,
                campo,
                valor,
            )

        movimiento.save()

    else:
        MovimientoCaja.objects.create(
            **datos
        )


@transaction.atomic
def sincronizar_movimiento_compra(compra):
    movimientos = MovimientoCaja.objects.filter(
        compra=compra
    )

    debe_generar = (
        compra.activo
        and compra.flujo_pago_id is not None
        and compra.valor_total > Decimal("0.00")
    )

    if not debe_generar:
        inactivar_movimientos(movimientos)
        return

    movimiento = movimientos.first()

    datos = {
        "fecha": compra.fecha,
        "tipo": MovimientoCaja.TipoMovimiento.EGRESO,
        "origen": MovimientoCaja.OrigenMovimiento.COMPRA,
        "concepto": (
            f"Compra {compra.numero_compra}"
        ),
        "valor": compra.valor_total,
        "flujo_pago": compra.flujo_pago,
        "cuenta_pago": compra.cuenta_pago,
        "venta": None,
        "abono": None,
        "compra": compra,
        "referencia": (
            compra.numero_factura
            or compra.numero_compra
        ),
        "observacion": (
            f"Egreso automático generado por la compra "
            f"{compra.numero_compra} al proveedor "
            f"{compra.proveedor.nombre}."
        ),
        "activo": True,
    }

    if movimiento:
        for campo, valor in datos.items():
            setattr(
                movimiento,
                campo,
                valor,
            )

        movimiento.save()

    else:
        MovimientoCaja.objects.create(
            **datos
        )


@transaction.atomic
def sincronizar_movimiento_abono(abono):
    movimientos = MovimientoCaja.objects.filter(
        abono=abono
    )

    debe_generar = (
        abono.activo
        and abono.flujo_pago_id is not None
        and abono.valor > Decimal("0.00")
    )

    if not debe_generar:
        inactivar_movimientos(movimientos)
        return

    movimiento = movimientos.first()

    venta = abono.venta

    datos = {
        "fecha": abono.fecha,
        "tipo": MovimientoCaja.TipoMovimiento.INGRESO,
        "origen": MovimientoCaja.OrigenMovimiento.ABONO,
        "concepto": (
            f"Abono de {venta.cliente.nombre}"
        ),
        "valor": abono.valor,
        "flujo_pago": abono.flujo_pago,
        "cuenta_pago": abono.cuenta_pago,
        "venta": None,
        "abono": abono,
        "compra": None,
        "referencia": (
            abono.referencia
            or venta.numero_venta
        ),
        "observacion": (
            f"Ingreso automático generado por un abono "
            f"a la venta {venta.numero_venta}."
        ),
        "activo": True,
    }

    if movimiento:
        for campo, valor in datos.items():
            setattr(
                movimiento,
                campo,
                valor,
            )

        movimiento.save()

    else:
        MovimientoCaja.objects.create(
            **datos
        )


@receiver(
    post_save,
    sender=Venta,
)
def crear_movimiento_desde_venta(
    sender,
    instance,
    **kwargs,
):
    sincronizar_movimiento_venta(
        instance
    )


@receiver(
    post_save,
    sender=Compra,
)
def crear_movimiento_desde_compra(
    sender,
    instance,
    **kwargs,
):
    sincronizar_movimiento_compra(
        instance
    )


@receiver(
    post_save,
    sender=Abono,
)
def crear_movimiento_desde_abono(
    sender,
    instance,
    **kwargs,
):
    sincronizar_movimiento_abono(
        instance
    )