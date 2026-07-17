from datetime import date, datetime, timedelta
from decimal import Decimal

from django.contrib import messages
from django.contrib.auth import authenticate, login, logout
from django.contrib.auth.decorators import login_required
from django.core.paginator import Paginator
from django.db import transaction
from django.db.models import (
    Avg,
    Count,
    DecimalField,
    ExpressionWrapper,
    F,
    Q,
    Sum,
    Value,
)

from django.db.models.functions import Coalesce
from django.shortcuts import get_object_or_404, redirect, render
from django.views.decorators.http import require_POST
from django.contrib.auth import update_session_auth_hash

# ============================================================
# IMPORTACIONES DE EXCEL
# ============================================================
from io import BytesIO

from django.http import HttpResponse
from django.utils import timezone

from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from django.core.exceptions import ValidationError

# ============================================================
#  IMPORTACIONES DE USUARIOS Y PERMISOS
# ============================================================

from django.contrib.auth.models import Group, User

from .decorators import (
    alguno_de_los_permisos,
    permiso_requerido,
    solo_administrador,
)

# ============================================================
#  FORMS Y MODELOS DEL SISTEMA
# ============================================================
from .forms import (
    AbonoForm,
    CentroCostoForm,
    ClienteForm,
    CompraForm,
    CompraItemFormSet,
    CuentaPagoForm,
    DescripcionCompraForm,
    FlujoPagoForm,
    MovimientoCajaForm,
    ProductoForm,
    ProveedorForm,
    UsuarioCambiarPasswordForm,
    UsuarioCrearForm,
    UsuarioEditarForm,
    VendedorForm,
    VentaForm,
    VentaItemFormSet,
    ZonaForm,
    MiPasswordChangeForm,
    MiPerfilForm,
)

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

# ============================================================
# UTILIDADES
# ============================================================

# ============================================================
# AUTENTICACIÓN
# ============================================================


def iniciar_sesion(request):
    if request.user.is_authenticated:
        return redirect("gestion:dashboard")

    if request.method == "POST":
        usuario = request.POST.get("username", "").strip()
        contrasena = request.POST.get("password", "")

        user = authenticate(
            request,
            username=usuario,
            password=contrasena,
        )

        if user is not None:
            login(request, user)

            siguiente = request.GET.get("next")

            if siguiente:
                return redirect(siguiente)

            return redirect("gestion:dashboard")

        messages.error(
            request,
            "El usuario o la contraseña son incorrectos.",
        )

    return render(
        request,
        "gestion/login.html",
        {
            "titulo": "Iniciar sesión",
        },
    )


@login_required
def cerrar_sesion(request):
    logout(request)

    return redirect("gestion:login")


# ============================================================
# DASHBOARD
# ============================================================

@login_required
def dashboard(request):
    hoy = date.today()
    inicio_mes = hoy.replace(day=1)
    inicio_periodo = hoy - timedelta(days=6)

    campo_decimal = DecimalField(
        max_digits=14,
        decimal_places=2,
    )

    cero_decimal = Value(
        Decimal("0.00"),
        output_field=campo_decimal,
    )

    # ========================================================
    # VENTAS DEL MES
    # ========================================================

    ventas_mes = Venta.objects.filter(
        activo=True,
        fecha__gte=inicio_mes,
        fecha__lte=hoy,
    )

    resumen_ventas = ventas_mes.aggregate(
        total=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        ),
        cantidad=Count("id"),
    )

    total_ventas_mes = resumen_ventas["total"]
    cantidad_ventas_mes = resumen_ventas["cantidad"]

    ventas_contado_mes = ventas_mes.filter(
        tipo=Venta.TipoVenta.CONTADO
    ).aggregate(
        total=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        )
    )["total"]

    ventas_credito_mes = ventas_mes.filter(
        tipo=Venta.TipoVenta.CREDITO
    ).aggregate(
        total=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        )
    )["total"]

    # ========================================================
    # COMPRAS DEL MES
    # ========================================================

    compras_mes = Compra.objects.filter(
        activo=True,
        fecha__gte=inicio_mes,
        fecha__lte=hoy,
    )

    resumen_compras = compras_mes.aggregate(
        total=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        ),
        cantidad=Count("id"),
    )

    total_compras_mes = resumen_compras["total"]
    cantidad_compras_mes = resumen_compras["cantidad"]

    # ========================================================
    # MOVIMIENTOS DE CAJA DEL MES
    # ========================================================

    movimientos_mes = MovimientoCaja.objects.filter(
        activo=True,
        fecha__gte=inicio_mes,
        fecha__lte=hoy,
    )

    resumen_caja_mes = movimientos_mes.aggregate(
        ingresos=Coalesce(
            Sum(
                "valor",
                filter=Q(
                    tipo=MovimientoCaja.TipoMovimiento.INGRESO
                ),
            ),
            cero_decimal,
            output_field=campo_decimal,
        ),
        egresos=Coalesce(
            Sum(
                "valor",
                filter=Q(
                    tipo=MovimientoCaja.TipoMovimiento.EGRESO
                ),
            ),
            cero_decimal,
            output_field=campo_decimal,
        ),
    )

    ingresos_mes = resumen_caja_mes["ingresos"]
    egresos_mes = resumen_caja_mes["egresos"]
    saldo_mes = ingresos_mes - egresos_mes

    # ========================================================
    # SALDO HISTÓRICO DE CAJA
    # ========================================================

    resumen_caja_general = MovimientoCaja.objects.filter(
        activo=True
    ).aggregate(
        ingresos=Coalesce(
            Sum(
                "valor",
                filter=Q(
                    tipo=MovimientoCaja.TipoMovimiento.INGRESO
                ),
            ),
            cero_decimal,
            output_field=campo_decimal,
        ),
        egresos=Coalesce(
            Sum(
                "valor",
                filter=Q(
                    tipo=MovimientoCaja.TipoMovimiento.EGRESO
                ),
            ),
            cero_decimal,
            output_field=campo_decimal,
        ),
    )

    ingresos_generales = resumen_caja_general["ingresos"]
    egresos_generales = resumen_caja_general["egresos"]
    saldo_general = ingresos_generales - egresos_generales

    # ========================================================
    # CARTERA
    # ========================================================

    ventas_credito = Venta.objects.filter(
        activo=True,
        tipo=Venta.TipoVenta.CREDITO,
    ).select_related(
        "cliente",
        "vendedor",
        "zona",
    ).annotate(
        abonado_calculado=Coalesce(
            Sum(
                "abonos__valor",
                filter=Q(abonos__activo=True),
            ),
            cero_decimal,
            output_field=campo_decimal,
        )
    )

    cartera_pendiente = Decimal("0.00")
    cuentas_pendientes = 0
    cuentas_pagadas = 0

    for venta in ventas_credito:
        saldo_venta = (
            venta.valor_total
            - venta.abonado_calculado
        )

        if saldo_venta > Decimal("0.00"):
            cartera_pendiente += saldo_venta
            cuentas_pendientes += 1
        else:
            cuentas_pagadas += 1

    # ========================================================
    # ÚLTIMOS REGISTROS
    # ========================================================

    ventas_recientes = Venta.objects.filter(
        activo=True
    ).select_related(
        "cliente",
        "vendedor",
        "zona",
    ).order_by(
        "-fecha",
        "-id",
    )[:5]

    compras_recientes = Compra.objects.filter(
        activo=True
    ).select_related(
        "proveedor",
        "flujo_pago",
    ).order_by(
        "-fecha",
        "-id",
    )[:5]

    movimientos_recientes = MovimientoCaja.objects.filter(
        activo=True
    ).select_related(
        "flujo_pago",
        "cuenta_pago",
    ).order_by(
        "-fecha",
        "-id",
    )[:6]

    cuentas_cobrar_recientes = []

    for venta in ventas_credito.order_by(
        "-fecha",
        "-id",
    ):
        saldo = (
            venta.valor_total
            - venta.abonado_calculado
        )

        if saldo > Decimal("0.00"):
            venta.saldo_dashboard = saldo
            cuentas_cobrar_recientes.append(venta)

        if len(cuentas_cobrar_recientes) == 5:
            break

    # ========================================================
    # GRÁFICA DE LOS ÚLTIMOS SIETE DÍAS
    # ========================================================

    movimientos_periodo = MovimientoCaja.objects.filter(
        activo=True,
        fecha__gte=inicio_periodo,
        fecha__lte=hoy,
    ).values(
        "fecha",
        "tipo",
    ).annotate(
        total=Coalesce(
            Sum("valor"),
            cero_decimal,
            output_field=campo_decimal,
        )
    ).order_by("fecha")

    datos_por_fecha = {}

    fecha_actual = inicio_periodo

    while fecha_actual <= hoy:
        datos_por_fecha[fecha_actual] = {
            "ingresos": Decimal("0.00"),
            "egresos": Decimal("0.00"),
        }

        fecha_actual += timedelta(days=1)

    for movimiento in movimientos_periodo:
        fecha_movimiento = movimiento["fecha"]

        if (
            movimiento["tipo"]
            == MovimientoCaja.TipoMovimiento.INGRESO
        ):
            datos_por_fecha[
                fecha_movimiento
            ]["ingresos"] = movimiento["total"]

        else:
            datos_por_fecha[
                fecha_movimiento
            ]["egresos"] = movimiento["total"]

    grafica_caja = {
        "etiquetas": [
            fecha.strftime("%d/%m")
            for fecha in datos_por_fecha
        ],
        "ingresos": [
            float(valores["ingresos"])
            for valores in datos_por_fecha.values()
        ],
        "egresos": [
            float(valores["egresos"])
            for valores in datos_por_fecha.values()
        ],
    }

    contexto = {
        "titulo": "Dashboard",
        "seccion_activa": "dashboard",

        "hoy": hoy,
        "inicio_mes": inicio_mes,

        "total_ventas_mes": total_ventas_mes,
        "cantidad_ventas_mes": cantidad_ventas_mes,
        "ventas_contado_mes": ventas_contado_mes,
        "ventas_credito_mes": ventas_credito_mes,

        "total_compras_mes": total_compras_mes,
        "cantidad_compras_mes": cantidad_compras_mes,

        "ingresos_mes": ingresos_mes,
        "egresos_mes": egresos_mes,
        "saldo_mes": saldo_mes,
        "saldo_general": saldo_general,

        "cartera_pendiente": cartera_pendiente,
        "cuentas_pendientes": cuentas_pendientes,
        "cuentas_pagadas": cuentas_pagadas,

        "ventas_recientes": ventas_recientes,
        "compras_recientes": compras_recientes,
        "movimientos_recientes": movimientos_recientes,
        "cuentas_cobrar_recientes": (
            cuentas_cobrar_recientes
        ),

        "grafica_caja": grafica_caja,
    }

    return render(
        request,
        "gestion/dashboard.html",
        contexto,
    )


# ============================================================
# CENTROS DE COSTO
# ============================================================


@login_required
@permiso_requerido("gestion.view_centrocosto")
def centros_costo_lista(request):
    consulta = request.GET.get("q", "").strip()
    estado = request.GET.get("estado", "activos")

    centros = CentroCosto.objects.all()

    if consulta:
        centros = centros.filter(
            Q(nombre__icontains=consulta)
            | Q(codigo__icontains=consulta)
            | Q(descripcion__icontains=consulta)
        )

    if estado == "activos":
        centros = centros.filter(activo=True)

    elif estado == "inactivos":
        centros = centros.filter(activo=False)

    centros = centros.order_by(
        "prioridad",
        "nombre",
    )

    paginador = Paginator(
        centros,
        10,
    )

    numero_pagina = request.GET.get("page")

    pagina = paginador.get_page(numero_pagina)

    contexto = {
        "titulo": "Centros de costo",
        "seccion_activa": "centros_costo",
        "pagina": pagina,
        "consulta": consulta,
        "estado": estado,
        "total_registros": centros.count(),
    }

    return render(
        request,
        "gestion/centros_costo/lista.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.add_centrocosto")
def centro_costo_crear(request):
    if request.method == "POST":
        formulario = CentroCostoForm(request.POST)

        if formulario.is_valid():
            centro = formulario.save()

            messages.success(
                request,
                f'El centro de costo "{centro.nombre}" fue creado correctamente.',
            )

            return redirect(
                "gestion:centros_costo_lista"
            )

    else:
        formulario = CentroCostoForm(
            initial={
                "prioridad": 1,
                "color": "#FDBD16",
                "activo": True,
            }
        )

    contexto = {
        "titulo": "Nuevo centro de costo",
        "seccion_activa": "centros_costo",
        "formulario": formulario,
        "es_edicion": False,
    }

    return render(
        request,
        "gestion/centros_costo/formulario.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.change_centrocosto")
def centro_costo_editar(request, centro_id):
    centro = get_object_or_404(
        CentroCosto,
        pk=centro_id,
    )

    if request.method == "POST":
        formulario = CentroCostoForm(
            request.POST,
            instance=centro,
        )

        if formulario.is_valid():
            centro = formulario.save()

            messages.success(
                request,
                f'El centro de costo "{centro.nombre}" fue actualizado.',
            )

            return redirect(
                "gestion:centros_costo_lista"
            )

    else:
        formulario = CentroCostoForm(
            instance=centro,
        )

    contexto = {
        "titulo": "Editar centro de costo",
        "seccion_activa": "centros_costo",
        "formulario": formulario,
        "centro": centro,
        "es_edicion": True,
    }

    return render(
        request,
        "gestion/centros_costo/formulario.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.change_centrocosto")
@require_POST
def centro_costo_cambiar_estado(request, centro_id):
    centro = get_object_or_404(
        CentroCosto,
        pk=centro_id,
    )

    centro.activo = not centro.activo

    centro.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "activado"
        if centro.activo
        else "inactivado"
    )

    messages.success(
        request,
        f'El centro de costo "{centro.nombre}" fue {nuevo_estado}.',
    )

    siguiente = request.POST.get("next")

    if siguiente:
        return redirect(siguiente)

    return redirect(
        "gestion:centros_costo_lista"
    )

# ============================================================
# PRODUCTOS
# ============================================================


@login_required
@permiso_requerido("gestion.view_producto")
def productos_lista(request):
    consulta = request.GET.get("q", "").strip()
    estado = request.GET.get("estado", "activos")
    centro_costo_id = request.GET.get(
        "centro_costo",
        "",
    ).strip()

    productos = Producto.objects.select_related(
        "centro_costo"
    ).all()

    if consulta:
        productos = productos.filter(
            Q(nombre__icontains=consulta)
            | Q(descripcion__icontains=consulta)
            | Q(centro_costo__nombre__icontains=consulta)
            | Q(centro_costo__codigo__icontains=consulta)
        )

    if estado == "activos":
        productos = productos.filter(
            activo=True
        )

    elif estado == "inactivos":
        productos = productos.filter(
            activo=False
        )

    if centro_costo_id:
        productos = productos.filter(
            centro_costo_id=centro_costo_id
        )

    productos = productos.order_by(
        "nombre"
    )

    paginador = Paginator(
        productos,
        10,
    )

    numero_pagina = request.GET.get("page")
    pagina = paginador.get_page(numero_pagina)

    centros_costo = CentroCosto.objects.filter(
        activo=True
    ).order_by(
        "prioridad",
        "nombre",
    )

    contexto = {
        "titulo": "Productos",
        "seccion_activa": "productos",
        "pagina": pagina,
        "consulta": consulta,
        "estado": estado,
        "centro_costo_id": centro_costo_id,
        "centros_costo": centros_costo,
        "total_registros": productos.count(),
    }

    return render(
        request,
        "gestion/productos/lista.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.add_producto")
def producto_crear(request):
    if request.method == "POST":
        formulario = ProductoForm(
            request.POST
        )

        if formulario.is_valid():
            producto = formulario.save()

            messages.success(
                request,
                f'El producto "{producto.nombre}" fue creado correctamente.',
            )

            return redirect(
                "gestion:productos_lista"
            )

    else:
        formulario = ProductoForm(
            initial={
                "activo": True,
            }
        )

    contexto = {
        "titulo": "Nuevo producto",
        "seccion_activa": "productos",
        "formulario": formulario,
        "es_edicion": False,
    }

    return render(
        request,
        "gestion/productos/formulario.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.change_producto")
def producto_editar(request, producto_id):
    producto = get_object_or_404(
        Producto.objects.select_related(
            "centro_costo"
        ),
        pk=producto_id,
    )

    if request.method == "POST":
        formulario = ProductoForm(
            request.POST,
            instance=producto,
        )

        if formulario.is_valid():
            producto = formulario.save()

            messages.success(
                request,
                f'El producto "{producto.nombre}" fue actualizado correctamente.',
            )

            return redirect(
                "gestion:productos_lista"
            )

    else:
        formulario = ProductoForm(
            instance=producto
        )

    contexto = {
        "titulo": "Editar producto",
        "seccion_activa": "productos",
        "formulario": formulario,
        "producto": producto,
        "es_edicion": True,
    }

    return render(
        request,
        "gestion/productos/formulario.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.change_producto")
@require_POST
def producto_cambiar_estado(request, producto_id):
    producto = get_object_or_404(
        Producto,
        pk=producto_id,
    )

    producto.activo = not producto.activo

    producto.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "activado"
        if producto.activo
        else "inactivado"
    )

    messages.success(
        request,
        f'El producto "{producto.nombre}" fue {nuevo_estado}.',
    )

    siguiente = request.POST.get("next")

    if siguiente:
        return redirect(siguiente)

    return redirect(
        "gestion:productos_lista"
    )

# ============================================================
# VENDEDORES
# ============================================================


@login_required
@permiso_requerido("gestion.view_vendedor")
def vendedores_lista(request):
    consulta = request.GET.get("q", "").strip()
    estado = request.GET.get("estado", "activos")

    vendedores = Vendedor.objects.all()

    if consulta:
        vendedores = vendedores.filter(
            Q(nombre__icontains=consulta)
            | Q(descripcion__icontains=consulta)
        )

    if estado == "activos":
        vendedores = vendedores.filter(
            activo=True
        )

    elif estado == "inactivos":
        vendedores = vendedores.filter(
            activo=False
        )

    vendedores = vendedores.order_by(
        "nombre"
    )

    paginador = Paginator(
        vendedores,
        10,
    )

    numero_pagina = request.GET.get("page")
    pagina = paginador.get_page(numero_pagina)

    contexto = {
        "titulo": "Vendedores",
        "seccion_activa": "vendedores",
        "pagina": pagina,
        "consulta": consulta,
        "estado": estado,
        "total_registros": vendedores.count(),
    }

    return render(
        request,
        "gestion/vendedores/lista.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.add_vendedor")
def vendedor_crear(request):
    if request.method == "POST":
        formulario = VendedorForm(
            request.POST
        )

        if formulario.is_valid():
            vendedor = formulario.save()

            messages.success(
                request,
                f'El vendedor "{vendedor.nombre}" '
                "fue creado correctamente.",
            )

            return redirect(
                "gestion:vendedores_lista"
            )

    else:
        formulario = VendedorForm(
            initial={
                "activo": True,
            }
        )

    contexto = {
        "titulo": "Nuevo vendedor",
        "seccion_activa": "vendedores",
        "formulario": formulario,
        "es_edicion": False,
    }

    return render(
        request,
        "gestion/vendedores/formulario.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.change_vendedor")
def vendedor_editar(request, vendedor_id):
    vendedor = get_object_or_404(
        Vendedor,
        pk=vendedor_id,
    )

    if request.method == "POST":
        formulario = VendedorForm(
            request.POST,
            instance=vendedor,
        )

        if formulario.is_valid():
            vendedor = formulario.save()

            messages.success(
                request,
                f'El vendedor "{vendedor.nombre}" '
                "fue actualizado correctamente.",
            )

            return redirect(
                "gestion:vendedores_lista"
            )

    else:
        formulario = VendedorForm(
            instance=vendedor
        )

    contexto = {
        "titulo": "Editar vendedor",
        "seccion_activa": "vendedores",
        "formulario": formulario,
        "vendedor": vendedor,
        "es_edicion": True,
    }

    return render(
        request,
        "gestion/vendedores/formulario.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.change_vendedor")
@require_POST
def vendedor_cambiar_estado(request, vendedor_id):
    vendedor = get_object_or_404(
        Vendedor,
        pk=vendedor_id,
    )

    vendedor.activo = not vendedor.activo

    vendedor.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "activado"
        if vendedor.activo
        else "inactivado"
    )

    messages.success(
        request,
        f'El vendedor "{vendedor.nombre}" '
        f"fue {nuevo_estado}.",
    )

    siguiente = request.POST.get("next")

    if siguiente:
        return redirect(siguiente)

    return redirect(
        "gestion:vendedores_lista"
    )

# ============================================================
# ZONAS
# ============================================================


@login_required
@permiso_requerido("gestion.view_zona")
def zonas_lista(request):
    consulta = request.GET.get("q", "").strip()
    estado = request.GET.get("estado", "activos")

    zonas = Zona.objects.all()

    if consulta:
        zonas = zonas.filter(
            Q(nombre__icontains=consulta)
            | Q(descripcion__icontains=consulta)
        )

    if estado == "activos":
        zonas = zonas.filter(
            activo=True
        )

    elif estado == "inactivos":
        zonas = zonas.filter(
            activo=False
        )

    zonas = zonas.order_by(
        "nombre"
    )

    paginador = Paginator(
        zonas,
        10,
    )

    numero_pagina = request.GET.get("page")
    pagina = paginador.get_page(numero_pagina)

    contexto = {
        "titulo": "Zonas",
        "seccion_activa": "zonas",
        "pagina": pagina,
        "consulta": consulta,
        "estado": estado,
        "total_registros": zonas.count(),
    }

    return render(
        request,
        "gestion/zonas/lista.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.add_zona")
def zona_crear(request):
    if request.method == "POST":
        formulario = ZonaForm(
            request.POST
        )

        if formulario.is_valid():
            zona = formulario.save()

            messages.success(
                request,
                f'La zona "{zona.nombre}" fue creada correctamente.',
            )

            return redirect(
                "gestion:zonas_lista"
            )

    else:
        formulario = ZonaForm(
            initial={
                "activo": True,
            }
        )

    contexto = {
        "titulo": "Nueva zona",
        "seccion_activa": "zonas",
        "formulario": formulario,
        "es_edicion": False,
    }

    return render(
        request,
        "gestion/zonas/formulario.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.change_zona")
def zona_editar(request, zona_id):
    zona = get_object_or_404(
        Zona,
        pk=zona_id,
    )

    if request.method == "POST":
        formulario = ZonaForm(
            request.POST,
            instance=zona,
        )

        if formulario.is_valid():
            zona = formulario.save()

            messages.success(
                request,
                f'La zona "{zona.nombre}" fue actualizada correctamente.',
            )

            return redirect(
                "gestion:zonas_lista"
            )

    else:
        formulario = ZonaForm(
            instance=zona
        )

    contexto = {
        "titulo": "Editar zona",
        "seccion_activa": "zonas",
        "formulario": formulario,
        "zona": zona,
        "es_edicion": True,
    }

    return render(
        request,
        "gestion/zonas/formulario.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.change_zona")
@require_POST
def zona_cambiar_estado(request, zona_id):
    zona = get_object_or_404(
        Zona,
        pk=zona_id,
    )

    zona.activo = not zona.activo

    zona.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "activada"
        if zona.activo
        else "inactivada"
    )

    messages.success(
        request,
        f'La zona "{zona.nombre}" fue {nuevo_estado}.',
    )

    siguiente = request.POST.get("next")

    if siguiente:
        return redirect(siguiente)

    return redirect(
        "gestion:zonas_lista"
    )

# ============================================================
# CLIENTES
# ============================================================


@login_required
@permiso_requerido("gestion.view_cliente")
def clientes_lista(request):
    consulta = request.GET.get("q", "").strip()
    estado = request.GET.get("estado", "activos")
    zona_id = request.GET.get("zona", "").strip()
    vendedor_id = request.GET.get("vendedor", "").strip()

    clientes = Cliente.objects.select_related(
        "zona",
        "vendedor",
        "cuenta_pago",
    ).all()

    if consulta:
        clientes = clientes.filter(
            Q(nombre__icontains=consulta)
            | Q(telefono__icontains=consulta)
            | Q(direccion__icontains=consulta)
            | Q(observacion__icontains=consulta)
            | Q(zona__nombre__icontains=consulta)
            | Q(vendedor__nombre__icontains=consulta)
        )

    if estado == "activos":
        clientes = clientes.filter(activo=True)

    elif estado == "inactivos":
        clientes = clientes.filter(activo=False)

    if zona_id:
        clientes = clientes.filter(zona_id=zona_id)

    if vendedor_id:
        clientes = clientes.filter(vendedor_id=vendedor_id)

    clientes = clientes.order_by("nombre")

    paginador = Paginator(clientes, 10)
    pagina = paginador.get_page(
        request.GET.get("page")
    )

    zonas = Zona.objects.filter(
        activo=True
    ).order_by("nombre")

    vendedores = Vendedor.objects.filter(
        activo=True
    ).order_by("nombre")

    contexto = {
        "titulo": "Clientes",
        "seccion_activa": "clientes",
        "pagina": pagina,
        "consulta": consulta,
        "estado": estado,
        "zona_id": zona_id,
        "vendedor_id": vendedor_id,
        "zonas": zonas,
        "vendedores": vendedores,
        "total_registros": clientes.count(),
    }

    return render(
        request,
        "gestion/clientes/lista.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.add_cliente")
def cliente_crear(request):
    if request.method == "POST":
        formulario = ClienteForm(request.POST)

        if formulario.is_valid():
            cliente = formulario.save()

            messages.success(
                request,
                f'El cliente "{cliente.nombre}" '
                "fue creado correctamente.",
            )

            return redirect(
                "gestion:clientes_lista"
            )

    else:
        formulario = ClienteForm(
            initial={
                "activo": True,
            }
        )

    return render(
        request,
        "gestion/clientes/formulario.html",
        {
            "titulo": "Nuevo cliente",
            "seccion_activa": "clientes",
            "formulario": formulario,
            "es_edicion": False,
        },
    )


@login_required
@permiso_requerido("gestion.change_cliente")
def cliente_editar(request, cliente_id):
    cliente = get_object_or_404(
        Cliente.objects.select_related(
            "zona",
            "vendedor",
            "cuenta_pago",
        ),
        pk=cliente_id,
    )

    if request.method == "POST":
        formulario = ClienteForm(
            request.POST,
            instance=cliente,
        )

        if formulario.is_valid():
            cliente = formulario.save()

            messages.success(
                request,
                f'El cliente "{cliente.nombre}" '
                "fue actualizado correctamente.",
            )

            return redirect(
                "gestion:clientes_lista"
            )

    else:
        formulario = ClienteForm(
            instance=cliente
        )

    return render(
        request,
        "gestion/clientes/formulario.html",
        {
            "titulo": "Editar cliente",
            "seccion_activa": "clientes",
            "formulario": formulario,
            "cliente": cliente,
            "es_edicion": True,
        },
    )


@login_required
@permiso_requerido("gestion.change_cliente")
@require_POST
def cliente_cambiar_estado(request, cliente_id):
    cliente = get_object_or_404(
        Cliente,
        pk=cliente_id,
    )

    cliente.activo = not cliente.activo

    cliente.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "activado"
        if cliente.activo
        else "inactivado"
    )

    messages.success(
        request,
        f'El cliente "{cliente.nombre}" '
        f"fue {nuevo_estado}.",
    )

    siguiente = request.POST.get("next")

    if siguiente:
        return redirect(siguiente)

    return redirect(
        "gestion:clientes_lista"
    )

# ============================================================
# CUENTAS DE PAGO
# ============================================================


@login_required
@permiso_requerido("gestion.view_cuentapago")
def cuentas_pago_lista(request):
    consulta = request.GET.get("q", "").strip()
    estado = request.GET.get("estado", "activos")

    cuentas = CuentaPago.objects.all()

    if consulta:
        cuentas = cuentas.filter(
            Q(banco__icontains=consulta)
            | Q(titular__icontains=consulta)
            | Q(numero_cuenta__icontains=consulta)
            | Q(numero_documento__icontains=consulta)
            | Q(telefono_soporte__icontains=consulta)
            | Q(notas_pago__icontains=consulta)
        )

    if estado == "activos":
        cuentas = cuentas.filter(
            activo=True
        )

    elif estado == "inactivos":
        cuentas = cuentas.filter(
            activo=False
        )

    cuentas = cuentas.order_by(
        "banco",
        "titular",
    )

    paginador = Paginator(
        cuentas,
        10,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    contexto = {
        "titulo": "Cuentas de pago",
        "seccion_activa": "cuentas_pago",
        "pagina": pagina,
        "consulta": consulta,
        "estado": estado,
        "total_registros": cuentas.count(),
    }

    return render(
        request,
        "gestion/cuentas_pago/lista.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.add_cuentapago")
def cuenta_pago_crear(request):
    if request.method == "POST":
        formulario = CuentaPagoForm(
            request.POST
        )

        if formulario.is_valid():
            cuenta = formulario.save()

            messages.success(
                request,
                f'La cuenta de "{cuenta.titular}" '
                "fue creada correctamente.",
            )

            return redirect(
                "gestion:cuentas_pago_lista"
            )

    else:
        formulario = CuentaPagoForm(
            initial={
                "activo": True,
            }
        )

    return render(
        request,
        "gestion/cuentas_pago/formulario.html",
        {
            "titulo": "Nueva cuenta de pago",
            "seccion_activa": "cuentas_pago",
            "formulario": formulario,
            "es_edicion": False,
        },
    )


@login_required
@permiso_requerido("gestion.change_cuentapago")
def cuenta_pago_editar(request, cuenta_id):
    cuenta = get_object_or_404(
        CuentaPago,
        pk=cuenta_id,
    )

    if request.method == "POST":
        formulario = CuentaPagoForm(
            request.POST,
            instance=cuenta,
        )

        if formulario.is_valid():
            cuenta = formulario.save()

            messages.success(
                request,
                f'La cuenta de "{cuenta.titular}" '
                "fue actualizada correctamente.",
            )

            return redirect(
                "gestion:cuentas_pago_lista"
            )

    else:
        formulario = CuentaPagoForm(
            instance=cuenta
        )

    return render(
        request,
        "gestion/cuentas_pago/formulario.html",
        {
            "titulo": "Editar cuenta de pago",
            "seccion_activa": "cuentas_pago",
            "formulario": formulario,
            "cuenta": cuenta,
            "es_edicion": True,
        },
    )


@login_required
@permiso_requerido("gestion.change_cuentapago")
@require_POST
def cuenta_pago_cambiar_estado(request, cuenta_id):
    cuenta = get_object_or_404(
        CuentaPago,
        pk=cuenta_id,
    )

    cuenta.activo = not cuenta.activo

    cuenta.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "activada"
        if cuenta.activo
        else "inactivada"
    )

    messages.success(
        request,
        f'La cuenta de "{cuenta.titular}" '
        f"fue {nuevo_estado}.",
    )

    siguiente = request.POST.get("next")

    if siguiente:
        return redirect(siguiente)

    return redirect(
        "gestion:cuentas_pago_lista"
    )

# ============================================================
# PROVEEDORES
# ============================================================


@login_required
@permiso_requerido("gestion.view_proveedor")
def proveedores_lista(request):
    consulta = request.GET.get("q", "").strip()
    estado = request.GET.get("estado", "activos")

    proveedores = Proveedor.objects.all()

    if consulta:
        proveedores = proveedores.filter(
            Q(nombre__icontains=consulta)
            | Q(telefono__icontains=consulta)
            | Q(direccion__icontains=consulta)
            | Q(observacion__icontains=consulta)
        )

    if estado == "activos":
        proveedores = proveedores.filter(
            activo=True
        )

    elif estado == "inactivos":
        proveedores = proveedores.filter(
            activo=False
        )

    proveedores = proveedores.order_by(
        "nombre"
    )

    paginador = Paginator(
        proveedores,
        10,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    contexto = {
        "titulo": "Proveedores",
        "seccion_activa": "proveedores",
        "pagina": pagina,
        "consulta": consulta,
        "estado": estado,
        "total_registros": proveedores.count(),
    }

    return render(
        request,
        "gestion/proveedores/lista.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.add_proveedor")
def proveedor_crear(request):
    if request.method == "POST":
        formulario = ProveedorForm(
            request.POST
        )

        if formulario.is_valid():
            proveedor = formulario.save()

            messages.success(
                request,
                f'El proveedor "{proveedor.nombre}" '
                "fue creado correctamente.",
            )

            return redirect(
                "gestion:proveedores_lista"
            )

    else:
        formulario = ProveedorForm(
            initial={
                "activo": True,
            }
        )

    contexto = {
        "titulo": "Nuevo proveedor",
        "seccion_activa": "proveedores",
        "formulario": formulario,
        "es_edicion": False,
    }

    return render(
        request,
        "gestion/proveedores/formulario.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.change_proveedor")
def proveedor_editar(request, proveedor_id):
    proveedor = get_object_or_404(
        Proveedor,
        pk=proveedor_id,
    )

    if request.method == "POST":
        formulario = ProveedorForm(
            request.POST,
            instance=proveedor,
        )

        if formulario.is_valid():
            proveedor = formulario.save()

            messages.success(
                request,
                f'El proveedor "{proveedor.nombre}" '
                "fue actualizado correctamente.",
            )

            return redirect(
                "gestion:proveedores_lista"
            )

    else:
        formulario = ProveedorForm(
            instance=proveedor
        )

    contexto = {
        "titulo": "Editar proveedor",
        "seccion_activa": "proveedores",
        "formulario": formulario,
        "proveedor": proveedor,
        "es_edicion": True,
    }

    return render(
        request,
        "gestion/proveedores/formulario.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.change_proveedor")
@require_POST
def proveedor_cambiar_estado(request, proveedor_id):
    proveedor = get_object_or_404(
        Proveedor,
        pk=proveedor_id,
    )

    proveedor.activo = not proveedor.activo

    proveedor.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "activado"
        if proveedor.activo
        else "inactivado"
    )

    messages.success(
        request,
        f'El proveedor "{proveedor.nombre}" '
        f"fue {nuevo_estado}.",
    )

    siguiente = request.POST.get("next")

    if siguiente:
        return redirect(siguiente)

    return redirect(
        "gestion:proveedores_lista"
    )

# ============================================================
# FLUJOS DE PAGO
# ============================================================


@login_required
@permiso_requerido("gestion.view_flujopago")
def flujos_pago_lista(request):
    consulta = request.GET.get("q", "").strip()
    estado = request.GET.get("estado", "activos")

    flujos = FlujoPago.objects.all()

    if consulta:
        flujos = flujos.filter(
            Q(nombre__icontains=consulta)
            | Q(descripcion__icontains=consulta)
        )

    if estado == "activos":
        flujos = flujos.filter(
            activo=True
        )

    elif estado == "inactivos":
        flujos = flujos.filter(
            activo=False
        )

    flujos = flujos.order_by("nombre")

    paginador = Paginator(
        flujos,
        10,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    contexto = {
        "titulo": "Flujos de pago",
        "seccion_activa": "flujos_pago",
        "pagina": pagina,
        "consulta": consulta,
        "estado": estado,
        "total_registros": flujos.count(),
    }

    return render(
        request,
        "gestion/flujos_pago/lista.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.add_flujopago")
def flujo_pago_crear(request):
    if request.method == "POST":
        formulario = FlujoPagoForm(
            request.POST
        )

        if formulario.is_valid():
            flujo = formulario.save()

            messages.success(
                request,
                f'El flujo de pago "{flujo.nombre}" '
                "fue creado correctamente.",
            )

            return redirect(
                "gestion:flujos_pago_lista"
            )

    else:
        formulario = FlujoPagoForm(
            initial={
                "activo": True,
            }
        )

    return render(
        request,
        "gestion/flujos_pago/formulario.html",
        {
            "titulo": "Nuevo flujo de pago",
            "seccion_activa": "flujos_pago",
            "formulario": formulario,
            "es_edicion": False,
        },
    )


@login_required
@permiso_requerido("gestion.change_flujopago")
def flujo_pago_editar(request, flujo_id):
    flujo = get_object_or_404(
        FlujoPago,
        pk=flujo_id,
    )

    if request.method == "POST":
        formulario = FlujoPagoForm(
            request.POST,
            instance=flujo,
        )

        if formulario.is_valid():
            flujo = formulario.save()

            messages.success(
                request,
                f'El flujo de pago "{flujo.nombre}" '
                "fue actualizado correctamente.",
            )

            return redirect(
                "gestion:flujos_pago_lista"
            )

    else:
        formulario = FlujoPagoForm(
            instance=flujo
        )

    return render(
        request,
        "gestion/flujos_pago/formulario.html",
        {
            "titulo": "Editar flujo de pago",
            "seccion_activa": "flujos_pago",
            "formulario": formulario,
            "flujo": flujo,
            "es_edicion": True,
        },
    )


@login_required
@permiso_requerido("gestion.change_flujopago")
@require_POST
def flujo_pago_cambiar_estado(request, flujo_id):
    flujo = get_object_or_404(
        FlujoPago,
        pk=flujo_id,
    )

    flujo.activo = not flujo.activo

    flujo.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "activado"
        if flujo.activo
        else "inactivado"
    )

    messages.success(
        request,
        f'El flujo de pago "{flujo.nombre}" '
        f"fue {nuevo_estado}.",
    )

    siguiente = request.POST.get("next")

    if siguiente:
        return redirect(siguiente)

    return redirect(
        "gestion:flujos_pago_lista"
    )

# ============================================================
# DESCRIPCIONES DE COMPRA
# ============================================================


@login_required
def descripciones_compra_lista(request):
    consulta = request.GET.get("q", "").strip()
    estado = request.GET.get("estado", "activos")
    centro_costo_id = request.GET.get(
        "centro_costo",
        "",
    ).strip()

    descripciones = DescripcionCompra.objects.select_related(
        "centro_costo_predeterminado"
    ).all()

    if consulta:
        descripciones = descripciones.filter(
            Q(nombre__icontains=consulta)
            | Q(departamento__icontains=consulta)
            | Q(fuente__icontains=consulta)
            | Q(descripcion__icontains=consulta)
            | Q(
                centro_costo_predeterminado__nombre__icontains=consulta
            )
        )

    if estado == "activos":
        descripciones = descripciones.filter(
            activo=True
        )

    elif estado == "inactivos":
        descripciones = descripciones.filter(
            activo=False
        )

    if centro_costo_id:
        descripciones = descripciones.filter(
            centro_costo_predeterminado_id=centro_costo_id
        )

    descripciones = descripciones.order_by(
        "nombre"
    )

    paginador = Paginator(
        descripciones,
        10,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    centros_costo = CentroCosto.objects.filter(
        activo=True
    ).order_by(
        "prioridad",
        "nombre",
    )

    contexto = {
        "titulo": "Descripciones de compra",
        "seccion_activa": "descripciones_compra",
        "pagina": pagina,
        "consulta": consulta,
        "estado": estado,
        "centro_costo_id": centro_costo_id,
        "centros_costo": centros_costo,
        "total_registros": descripciones.count(),
    }

    return render(
        request,
        "gestion/descripciones_compra/lista.html",
        contexto,
    )


@login_required
def descripcion_compra_crear(request):
    if request.method == "POST":
        formulario = DescripcionCompraForm(
            request.POST
        )

        if formulario.is_valid():
            descripcion = formulario.save()

            messages.success(
                request,
                f'La descripción "{descripcion.nombre}" '
                "fue creada correctamente.",
            )

            return redirect(
                "gestion:descripciones_compra_lista"
            )

    else:
        formulario = DescripcionCompraForm(
            initial={
                "activo": True,
            }
        )

    return render(
        request,
        "gestion/descripciones_compra/formulario.html",
        {
            "titulo": "Nueva descripción de compra",
            "seccion_activa": "descripciones_compra",
            "formulario": formulario,
            "es_edicion": False,
        },
    )


@login_required
def descripcion_compra_editar(
    request,
    descripcion_id,
):
    descripcion = get_object_or_404(
        DescripcionCompra.objects.select_related(
            "centro_costo_predeterminado"
        ),
        pk=descripcion_id,
    )

    if request.method == "POST":
        formulario = DescripcionCompraForm(
            request.POST,
            instance=descripcion,
        )

        if formulario.is_valid():
            descripcion = formulario.save()

            messages.success(
                request,
                f'La descripción "{descripcion.nombre}" '
                "fue actualizada correctamente.",
            )

            return redirect(
                "gestion:descripciones_compra_lista"
            )

    else:
        formulario = DescripcionCompraForm(
            instance=descripcion
        )

    return render(
        request,
        "gestion/descripciones_compra/formulario.html",
        {
            "titulo": "Editar descripción de compra",
            "seccion_activa": "descripciones_compra",
            "formulario": formulario,
            "descripcion_compra": descripcion,
            "es_edicion": True,
        },
    )


@login_required
@require_POST
def descripcion_compra_cambiar_estado(
    request,
    descripcion_id,
):
    descripcion = get_object_or_404(
        DescripcionCompra,
        pk=descripcion_id,
    )

    descripcion.activo = not descripcion.activo

    descripcion.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "activada"
        if descripcion.activo
        else "inactivada"
    )

    messages.success(
        request,
        f'La descripción "{descripcion.nombre}" '
        f"fue {nuevo_estado}.",
    )

    siguiente = request.POST.get("next")

    if siguiente:
        return redirect(siguiente)

    return redirect(
        "gestion:descripciones_compra_lista"
    )

# ============================================================
# COMPRAS
# ============================================================


def generar_numero_compra():
    hoy = date.today()
    prefijo = f"COMP-{hoy.strftime('%Y%m%d')}"

    cantidad = Compra.objects.filter(
        numero_compra__startswith=prefijo
    ).count()

    consecutivo = cantidad + 1

    numero = f"{prefijo}-{consecutivo:04d}"

    while Compra.objects.filter(
        numero_compra=numero
    ).exists():
        consecutivo += 1
        numero = f"{prefijo}-{consecutivo:04d}"

    return numero


@login_required
@permiso_requerido("gestion.view_compra")
def compras_lista(request):
    consulta = request.GET.get("q", "").strip()
    estado = request.GET.get("estado", "activos")
    proveedor_id = request.GET.get(
        "proveedor",
        "",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    compras = Compra.objects.select_related(
        "proveedor",
        "flujo_pago",
        "cuenta_pago",
    ).all()

    if consulta:
        compras = compras.filter(
            Q(numero_compra__icontains=consulta)
            | Q(numero_factura__icontains=consulta)
            | Q(proveedor__nombre__icontains=consulta)
            | Q(observacion__icontains=consulta)
        )

    if estado == "activos":
        compras = compras.filter(activo=True)

    elif estado == "inactivos":
        compras = compras.filter(activo=False)

    if proveedor_id:
        compras = compras.filter(
            proveedor_id=proveedor_id
        )

    if fecha_inicio:
        compras = compras.filter(
            fecha__gte=fecha_inicio
        )

    if fecha_fin:
        compras = compras.filter(
            fecha__lte=fecha_fin
        )

    compras = compras.order_by(
        "-fecha",
        "-id",
    )

    paginador = Paginator(compras, 10)

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    proveedores = Proveedor.objects.filter(
        activo=True
    ).order_by("nombre")

    contexto = {
        "titulo": "Compras",
        "seccion_activa": "compras",
        "pagina": pagina,
        "consulta": consulta,
        "estado": estado,
        "proveedor_id": proveedor_id,
        "fecha_inicio": fecha_inicio,
        "fecha_fin": fecha_fin,
        "proveedores": proveedores,
        "total_registros": compras.count(),
    }

    return render(
        request,
        "gestion/compras/lista.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.add_compra")
def compra_crear(request):
    compra_temporal = Compra(
        numero_compra=generar_numero_compra()
    )

    if request.method == "POST":
        formulario = CompraForm(
            request.POST,
            instance=compra_temporal,
        )

        formset = CompraItemFormSet(
            request.POST,
            instance=compra_temporal,
            prefix="items",
        )

        if formulario.is_valid() and formset.is_valid():
            with transaction.atomic():
                compra = formulario.save(
                    commit=False
                )

                compra.numero_compra = (
                    generar_numero_compra()
                )

                compra.save()

                formset.instance = compra
                formset.save()

                compra.calcular_total()

            messages.success(
                request,
                f'La compra "{compra.numero_compra}" '
                "fue registrada correctamente.",
            )

            return redirect(
                "gestion:compras_lista"
            )

    else:
        formulario = CompraForm(
            instance=compra_temporal,
            initial={
                "fecha": date.today(),
                "activo": True,
            },
        )

        formset = CompraItemFormSet(
            instance=compra_temporal,
            prefix="items",
        )

    contexto = {
        "titulo": "Nueva compra",
        "seccion_activa": "compras",
        "formulario": formulario,
        "formset": formset,
        "numero_compra": compra_temporal.numero_compra,
        "es_edicion": False,
    }

    return render(
        request,
        "gestion/compras/formulario.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.change_compra")
def compra_editar(request, compra_id):
    compra = get_object_or_404(
        Compra.objects.select_related(
            "proveedor",
            "flujo_pago",
            "cuenta_pago",
        ),
        pk=compra_id,
    )

    if request.method == "POST":
        formulario = CompraForm(
            request.POST,
            instance=compra,
        )

        formset = CompraItemFormSet(
            request.POST,
            instance=compra,
            prefix="items",
        )

        if formulario.is_valid() and formset.is_valid():
            with transaction.atomic():
                compra = formulario.save()
                formset.save()
                compra.calcular_total()

            messages.success(
                request,
                f'La compra "{compra.numero_compra}" '
                "fue actualizada correctamente.",
            )

            return redirect(
                "gestion:compras_lista"
            )

    else:
        formulario = CompraForm(
            instance=compra
        )

        formset = CompraItemFormSet(
            instance=compra,
            prefix="items",
        )

    contexto = {
        "titulo": "Editar compra",
        "seccion_activa": "compras",
        "formulario": formulario,
        "formset": formset,
        "compra": compra,
        "numero_compra": compra.numero_compra,
        "es_edicion": True,
    }

    return render(
        request,
        "gestion/compras/formulario.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.view_compra")
def compra_detalle(request, compra_id):
    compra = get_object_or_404(
        Compra.objects.select_related(
            "proveedor",
            "flujo_pago",
            "cuenta_pago",
        ).prefetch_related(
            "items__descripcion_compra",
            "items__centro_costo",
        ),
        pk=compra_id,
    )

    return render(
        request,
        "gestion/compras/detalle.html",
        {
            "titulo": compra.numero_compra,
            "seccion_activa": "compras",
            "compra": compra,
        },
    )


@login_required
@permiso_requerido("gestion.change_compra")
@require_POST
def compra_cambiar_estado(request, compra_id):
    compra = get_object_or_404(
        Compra,
        pk=compra_id,
    )

    compra.activo = not compra.activo

    compra.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "activada"
        if compra.activo
        else "inactivada"
    )

    messages.success(
        request,
        f'La compra "{compra.numero_compra}" '
        f"fue {nuevo_estado}.",
    )

    siguiente = request.POST.get("next")

    if siguiente:
        return redirect(siguiente)

    return redirect(
        "gestion:compras_lista"
    )

# ============================================================
# VENTAS
# ============================================================


def generar_numero_venta():
    hoy = date.today()
    prefijo = f"VENT-{hoy.strftime('%Y%m%d')}"

    cantidad = Venta.objects.filter(
        numero_venta__startswith=prefijo
    ).count()

    consecutivo = cantidad + 1
    numero = f"{prefijo}-{consecutivo:04d}"

    while Venta.objects.filter(
        numero_venta=numero
    ).exists():
        consecutivo += 1
        numero = f"{prefijo}-{consecutivo:04d}"

    return numero


@login_required
@permiso_requerido("gestion.view_venta")
def ventas_lista(request):
    consulta = request.GET.get("q", "").strip()
    estado = request.GET.get("estado", "activos")
    tipo = request.GET.get("tipo", "").strip()
    cliente_id = request.GET.get("cliente", "").strip()
    vendedor_id = request.GET.get("vendedor", "").strip()
    fecha_inicio = request.GET.get("fecha_inicio", "").strip()
    fecha_fin = request.GET.get("fecha_fin", "").strip()

    ventas = Venta.objects.select_related(
        "cliente",
        "vendedor",
        "zona",
        "flujo_pago",
        "cuenta_pago",
    ).all()

    if consulta:
        ventas = ventas.filter(
            Q(numero_venta__icontains=consulta)
            | Q(cliente__nombre__icontains=consulta)
            | Q(cliente__telefono__icontains=consulta)
            | Q(vendedor__nombre__icontains=consulta)
            | Q(zona__nombre__icontains=consulta)
            | Q(observacion__icontains=consulta)
        )

    if estado == "activos":
        ventas = ventas.filter(activo=True)

    elif estado == "inactivos":
        ventas = ventas.filter(activo=False)

    if tipo:
        ventas = ventas.filter(tipo=tipo)

    if cliente_id:
        ventas = ventas.filter(cliente_id=cliente_id)

    if vendedor_id:
        ventas = ventas.filter(vendedor_id=vendedor_id)

    if fecha_inicio:
        ventas = ventas.filter(fecha__gte=fecha_inicio)

    if fecha_fin:
        ventas = ventas.filter(fecha__lte=fecha_fin)

    ventas = ventas.order_by("-fecha", "-id")

    paginador = Paginator(ventas, 10)

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    clientes = Cliente.objects.filter(
        activo=True
    ).order_by("nombre")

    vendedores = Vendedor.objects.filter(
        activo=True
    ).order_by("nombre")

    contexto = {
        "titulo": "Ventas",
        "seccion_activa": "ventas",
        "pagina": pagina,
        "consulta": consulta,
        "estado": estado,
        "tipo": tipo,
        "cliente_id": cliente_id,
        "vendedor_id": vendedor_id,
        "fecha_inicio": fecha_inicio,
        "fecha_fin": fecha_fin,
        "clientes": clientes,
        "vendedores": vendedores,
        "tipos_venta": Venta.TipoVenta.choices,
        "total_registros": ventas.count(),
    }

    return render(
        request,
        "gestion/ventas/lista.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.add_venta")
def venta_crear(request):
    venta_temporal = Venta(
        numero_venta=generar_numero_venta()
    )

    if request.method == "POST":
        formulario = VentaForm(
            request.POST,
            instance=venta_temporal,
        )

        formset = VentaItemFormSet(
            request.POST,
            instance=venta_temporal,
            prefix="items",
        )

        if formulario.is_valid() and formset.is_valid():
            with transaction.atomic():
                venta = formulario.save(commit=False)
                venta.numero_venta = generar_numero_venta()
                venta.save()

                formset.instance = venta
                items = formset.save(commit=False)

                for item in items:
                    if not item.centro_costo_id:
                        item.centro_costo = (
                            item.producto.centro_costo
                        )

                    item.save()

                for item in formset.deleted_objects:
                    item.delete()

                venta.calcular_total()

            messages.success(
                request,
                f'La venta "{venta.numero_venta}" '
                "fue registrada correctamente.",
            )

            return redirect(
                "gestion:ventas_lista"
            )

    else:
        formulario = VentaForm(
            instance=venta_temporal,
            initial={
                "fecha": date.today(),
                "tipo": Venta.TipoVenta.CONTADO,
                "activo": True,
            },
        )

        formset = VentaItemFormSet(
            instance=venta_temporal,
            prefix="items",
        )

    clientes_data = {
        str(cliente.id): {
            "vendedor_id": cliente.vendedor_id,
            "zona_id": cliente.zona_id,
        }
        for cliente in Cliente.objects.filter(
            activo=True
        ).select_related(
            "vendedor",
            "zona",
        )
    }

    productos_data = {
        str(producto.id): {
            "centro_costo_id": producto.centro_costo_id,
        }
        for producto in Producto.objects.filter(
            activo=True
        ).select_related(
            "centro_costo"
        )
    }

    return render(
        request,
        "gestion/ventas/formulario.html",
        {
            "titulo": "Nueva venta",
            "seccion_activa": "ventas",
            "formulario": formulario,
            "formset": formset,
            "numero_venta": venta_temporal.numero_venta,
            "clientes_data": clientes_data,
            "productos_data": productos_data,
            "es_edicion": False,
        },
    )


@login_required
@permiso_requerido("gestion.change_venta")
def venta_editar(request, venta_id):
    venta = get_object_or_404(
        Venta.objects.select_related(
            "cliente",
            "vendedor",
            "zona",
            "flujo_pago",
            "cuenta_pago",
        ),
        pk=venta_id,
    )

    if request.method == "POST":
        formulario = VentaForm(
            request.POST,
            instance=venta,
        )

        formset = VentaItemFormSet(
            request.POST,
            instance=venta,
            prefix="items",
        )

        if formulario.is_valid() and formset.is_valid():
            with transaction.atomic():
                venta = formulario.save()

                items = formset.save(commit=False)

                for item in items:
                    if not item.centro_costo_id:
                        item.centro_costo = (
                            item.producto.centro_costo
                        )

                    item.save()

                for item in formset.deleted_objects:
                    item.delete()

                venta.calcular_total()

            messages.success(
                request,
                f'La venta "{venta.numero_venta}" '
                "fue actualizada correctamente.",
            )

            return redirect(
                "gestion:ventas_lista"
            )

    else:
        formulario = VentaForm(instance=venta)

        formset = VentaItemFormSet(
            instance=venta,
            prefix="items",
        )

    clientes_data = {
        str(cliente.id): {
            "vendedor_id": cliente.vendedor_id,
            "zona_id": cliente.zona_id,
        }
        for cliente in Cliente.objects.filter(
            activo=True
        ).select_related(
            "vendedor",
            "zona",
        )
    }

    productos_data = {
        str(producto.id): {
            "centro_costo_id": producto.centro_costo_id,
        }
        for producto in Producto.objects.filter(
            activo=True
        ).select_related(
            "centro_costo"
        )
    }

    return render(
        request,
        "gestion/ventas/formulario.html",
        {
            "titulo": "Editar venta",
            "seccion_activa": "ventas",
            "formulario": formulario,
            "formset": formset,
            "venta": venta,
            "numero_venta": venta.numero_venta,
            "clientes_data": clientes_data,
            "productos_data": productos_data,
            "es_edicion": True,
        },
    )


@login_required
@permiso_requerido("gestion.view_venta")
def venta_detalle(
    request,
    venta_id,
):
    venta = get_object_or_404(
        Venta.objects.select_related(
            "cliente",
            "vendedor",
            "zona",
            "flujo_pago",
            "cuenta_pago",
        ).prefetch_related(
            "items__producto",
            "items__centro_costo",
        ),
        pk=venta_id,
    )

    return render(
        request,
        "gestion/ventas/detalle.html",
        {
            "titulo": venta.numero_venta,
            "seccion_activa": "ventas",
            "venta": venta,
        },
    )


@login_required
@permiso_requerido("gestion.change_venta")
@require_POST
def venta_cambiar_estado(request, venta_id):
    venta = get_object_or_404(
        Venta,
        pk=venta_id,
    )

    venta.activo = not venta.activo

    venta.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "activada"
        if venta.activo
        else "inactivada"
    )

    messages.success(
        request,
        f'La venta "{venta.numero_venta}" '
        f"fue {nuevo_estado}.",
    )

    siguiente = request.POST.get("next")

    if siguiente:
        return redirect(siguiente)

    return redirect("gestion:ventas_lista")

# ============================================================
# CUENTAS POR COBRAR Y ABONOS
# ============================================================


@login_required
@permiso_requerido("gestion.view_abono")
def cuentas_cobrar_lista(request):
    consulta = request.GET.get("q", "").strip()
    cliente_id = request.GET.get("cliente", "").strip()
    vendedor_id = request.GET.get("vendedor", "").strip()
    estado_cartera = request.GET.get(
        "estado_cartera",
        "pendientes",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    ventas = Venta.objects.filter(
        tipo=Venta.TipoVenta.CREDITO,
        activo=True,
    ).select_related(
        "cliente",
        "vendedor",
        "zona",
    ).annotate(
        total_abonado_db=Coalesce(
            Sum(
                "abonos__valor",
                filter=Q(abonos__activo=True),
            ),
            Decimal("0.00"),
        )
    )

    if consulta:
        ventas = ventas.filter(
            Q(numero_venta__icontains=consulta)
            | Q(cliente__nombre__icontains=consulta)
            | Q(cliente__telefono__icontains=consulta)
            | Q(vendedor__nombre__icontains=consulta)
            | Q(zona__nombre__icontains=consulta)
            | Q(observacion__icontains=consulta)
        )

    if cliente_id:
        ventas = ventas.filter(
            cliente_id=cliente_id
        )

    if vendedor_id:
        ventas = ventas.filter(
            vendedor_id=vendedor_id
        )

    if fecha_inicio:
        ventas = ventas.filter(
            fecha__gte=fecha_inicio
        )

    if fecha_fin:
        ventas = ventas.filter(
            fecha__lte=fecha_fin
        )

    if estado_cartera == "pendientes":
        ventas = ventas.filter(
            total_abonado_db__lt=F("valor_total")
        )

    elif estado_cartera == "sin_abonos":
        ventas = ventas.filter(
            total_abonado_db=Decimal("0.00")
        )

    elif estado_cartera == "parciales":
        ventas = ventas.filter(
            total_abonado_db__gt=Decimal("0.00"),
            total_abonado_db__lt=F("valor_total"),
        )

    elif estado_cartera == "pagadas":
        ventas = ventas.filter(
            total_abonado_db__gte=F("valor_total")
        )

    ventas = ventas.order_by(
        "-fecha",
        "-id",
    )

    resumen = ventas.aggregate(
        total_credito=Coalesce(
            Sum("valor_total"),
            Decimal("0.00"),
        ),
        total_abonado=Coalesce(
            Sum("total_abonado_db"),
            Decimal("0.00"),
        ),
    )

    total_credito = resumen["total_credito"]
    total_abonado = resumen["total_abonado"]
    total_pendiente = total_credito - total_abonado

    paginador = Paginator(
        ventas,
        10,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    clientes = Cliente.objects.filter(
        activo=True
    ).order_by("nombre")

    vendedores = Vendedor.objects.filter(
        activo=True
    ).order_by("nombre")

    contexto = {
        "titulo": "Cuentas por cobrar",
        "seccion_activa": "cuentas_cobrar",
        "pagina": pagina,
        "consulta": consulta,
        "cliente_id": cliente_id,
        "vendedor_id": vendedor_id,
        "estado_cartera": estado_cartera,
        "fecha_inicio": fecha_inicio,
        "fecha_fin": fecha_fin,
        "clientes": clientes,
        "vendedores": vendedores,
        "total_registros": ventas.count(),
        "total_credito": total_credito,
        "total_abonado": total_abonado,
        "total_pendiente": total_pendiente,
    }

    return render(
        request,
        "gestion/cuentas_cobrar/lista.html",
        contexto,
    )


@login_required
@permiso_requerido("gestion.view_abono")
def cuenta_cobrar_detalle(request, venta_id):
    venta = get_object_or_404(
        Venta.objects.select_related(
            "cliente",
            "vendedor",
            "zona",
        ).prefetch_related(
            "abonos__flujo_pago",
            "abonos__cuenta_pago",
            "items__producto",
        ),
        pk=venta_id,
        tipo=Venta.TipoVenta.CREDITO,
    )

    return render(
        request,
        "gestion/cuentas_cobrar/detalle.html",
        {
            "titulo": f"Cartera {venta.numero_venta}",
            "seccion_activa": "cuentas_cobrar",
            "venta": venta,
        },
    )


@login_required
@permiso_requerido("gestion.add_abono")
def abono_crear(request, venta_id):
    venta = get_object_or_404(
        Venta.objects.select_related(
            "cliente",
            "vendedor",
            "zona",
        ),
        pk=venta_id,
        tipo=Venta.TipoVenta.CREDITO,
        activo=True,
    )

    if venta.saldo_pendiente <= Decimal("0.00"):
        messages.warning(
            request,
            "Esta venta ya está completamente pagada.",
        )

        return redirect(
            "gestion:cuenta_cobrar_detalle",
            venta_id=venta.id,
        )

    if request.method == "POST":
        formulario = AbonoForm(
            request.POST,
            venta=venta,
        )

        if formulario.is_valid():
            with transaction.atomic():
                abono = formulario.save(
                    commit=False
                )

                abono.venta = venta
                abono.full_clean()
                abono.save()

            messages.success(
                request,
                f"Se registró un abono de "
                f"${abono.valor:,.2f} para "
                f"{venta.numero_venta}.",
            )

            return redirect(
                "gestion:cuenta_cobrar_detalle",
                venta_id=venta.id,
            )

    else:
        formulario = AbonoForm(
            venta=venta,
            initial={
                "fecha": date.today(),
                "valor": venta.saldo_pendiente,
                "activo": True,
            },
        )

    return render(
        request,
        "gestion/cuentas_cobrar/formulario_abono.html",
        {
            "titulo": "Registrar abono",
            "seccion_activa": "cuentas_cobrar",
            "formulario": formulario,
            "venta": venta,
            "es_edicion": False,
        },
    )


@login_required
@permiso_requerido("gestion.change_abono")
def abono_editar(request, abono_id):
    abono = get_object_or_404(
        Abono.objects.select_related(
            "venta__cliente",
            "venta__vendedor",
            "venta__zona",
            "flujo_pago",
            "cuenta_pago",
        ),
        pk=abono_id,
    )

    venta = abono.venta

    if request.method == "POST":
        formulario = AbonoForm(
            request.POST,
            instance=abono,
            venta=venta,
        )

        if formulario.is_valid():
            with transaction.atomic():
                abono = formulario.save(
                    commit=False
                )

                abono.venta = venta
                abono.full_clean()
                abono.save()

            messages.success(
                request,
                "El abono fue actualizado correctamente.",
            )

            return redirect(
                "gestion:cuenta_cobrar_detalle",
                venta_id=venta.id,
            )

    else:
        formulario = AbonoForm(
            instance=abono,
            venta=venta,
        )

    return render(
        request,
        "gestion/cuentas_cobrar/formulario_abono.html",
        {
            "titulo": "Editar abono",
            "seccion_activa": "cuentas_cobrar",
            "formulario": formulario,
            "venta": venta,
            "abono": abono,
            "es_edicion": True,
        },
    )


@login_required
@permiso_requerido("gestion.change_abono")
@require_POST
def abono_cambiar_estado(request, abono_id):
    abono = get_object_or_404(
        Abono.objects.select_related(
            "venta"
        ),
        pk=abono_id,
    )

    abono.activo = not abono.activo

    abono.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "reactivado"
        if abono.activo
        else "inactivado"
    )

    messages.success(
        request,
        f"El abono fue {nuevo_estado}.",
    )

    return redirect(
        "gestion:cuenta_cobrar_detalle",
        venta_id=abono.venta_id,
    )

# ============================================================
# MOVIMIENTOS DE CAJA
# ============================================================


@login_required
@permiso_requerido(
    "gestion.view_movimientocaja"
)
def movimientos_caja_lista(request):
    consulta = request.GET.get("q", "").strip()
    tipo = request.GET.get("tipo", "").strip()
    origen = request.GET.get("origen", "").strip()
    estado = request.GET.get("estado", "activos")
    flujo_id = request.GET.get("flujo", "").strip()
    cuenta_id = request.GET.get("cuenta", "").strip()
    fecha_inicio = request.GET.get("fecha_inicio", "").strip()
    fecha_fin = request.GET.get("fecha_fin", "").strip()

    movimientos = MovimientoCaja.objects.select_related(
        "flujo_pago",
        "cuenta_pago",
        "venta",
        "abono__venta",
        "compra",
    ).all()

    if consulta:
        movimientos = movimientos.filter(
            Q(concepto__icontains=consulta)
            | Q(referencia__icontains=consulta)
            | Q(observacion__icontains=consulta)
            | Q(venta__numero_venta__icontains=consulta)
            | Q(
                abono__venta__numero_venta__icontains=consulta
            )
            | Q(compra__numero_compra__icontains=consulta)
        )

    if tipo:
        movimientos = movimientos.filter(
            tipo=tipo
        )

    if origen:
        movimientos = movimientos.filter(
            origen=origen
        )

    if flujo_id:
        movimientos = movimientos.filter(
            flujo_pago_id=flujo_id
        )

    if cuenta_id:
        movimientos = movimientos.filter(
            cuenta_pago_id=cuenta_id
        )

    if fecha_inicio:
        movimientos = movimientos.filter(
            fecha__gte=fecha_inicio
        )

    if fecha_fin:
        movimientos = movimientos.filter(
            fecha__lte=fecha_fin
        )

    if estado == "activos":
        movimientos = movimientos.filter(
            activo=True
        )

    elif estado == "inactivos":
        movimientos = movimientos.filter(
            activo=False
        )

    movimientos = movimientos.order_by(
        "-fecha",
        "-id",
    )

    resumen = movimientos.aggregate(
        total_ingresos=Coalesce(
            Sum(
                "valor",
                filter=Q(
                    tipo=MovimientoCaja.TipoMovimiento.INGRESO,
                    activo=True,
                ),
            ),
            Decimal("0.00"),
        ),
        total_egresos=Coalesce(
            Sum(
                "valor",
                filter=Q(
                    tipo=MovimientoCaja.TipoMovimiento.EGRESO,
                    activo=True,
                ),
            ),
            Decimal("0.00"),
        ),
    )

    total_ingresos = resumen["total_ingresos"]
    total_egresos = resumen["total_egresos"]
    saldo = total_ingresos - total_egresos

    paginador = Paginator(
        movimientos,
        15,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    flujos = FlujoPago.objects.filter(
        activo=True
    ).order_by("nombre")

    cuentas = CuentaPago.objects.filter(
        activo=True
    ).order_by(
        "banco",
        "titular",
    )

    contexto = {
        "titulo": "Movimientos de caja",
        "seccion_activa": "movimientos_caja",
        "pagina": pagina,
        "consulta": consulta,
        "tipo": tipo,
        "origen": origen,
        "estado": estado,
        "flujo_id": flujo_id,
        "cuenta_id": cuenta_id,
        "fecha_inicio": fecha_inicio,
        "fecha_fin": fecha_fin,
        "flujos": flujos,
        "cuentas": cuentas,
        "tipos_movimiento": (
            MovimientoCaja.TipoMovimiento.choices
        ),
        "origenes_movimiento": (
            MovimientoCaja.OrigenMovimiento.choices
        ),
        "total_registros": movimientos.count(),
        "total_ingresos": total_ingresos,
        "total_egresos": total_egresos,
        "saldo": saldo,
    }

    return render(
        request,
        "gestion/movimientos_caja/lista.html",
        contexto,
    )


@login_required
@permiso_requerido(
    "gestion.add_movimientocaja"
)
def movimiento_caja_crear(request):
    if request.method == "POST":
        formulario = MovimientoCajaForm(
            request.POST
        )

        if formulario.is_valid():
            with transaction.atomic():
                movimiento = formulario.save(
                    commit=False
                )

                movimiento.origen = (
                    MovimientoCaja.OrigenMovimiento.MANUAL
                )

                movimiento.venta = None
                movimiento.abono = None
                movimiento.compra = None

                movimiento.save()

            messages.success(
                request,
                "El movimiento manual fue registrado "
                "correctamente.",
            )

            return redirect(
                "gestion:movimientos_caja_lista"
            )

    else:
        formulario = MovimientoCajaForm(
            initial={
                "fecha": date.today(),
                "tipo": (
                    MovimientoCaja.TipoMovimiento.EGRESO
                ),
                "activo": True,
            }
        )

    return render(
        request,
        "gestion/movimientos_caja/formulario.html",
        {
            "titulo": "Nuevo movimiento",
            "seccion_activa": "movimientos_caja",
            "formulario": formulario,
            "es_edicion": False,
        },
    )


@login_required
@permiso_requerido(
    "gestion.change_movimientocaja"
)
def movimiento_caja_editar(
    request,
    movimiento_id,
):
    movimiento = get_object_or_404(
        MovimientoCaja.objects.select_related(
            "flujo_pago",
            "cuenta_pago",
        ),
        pk=movimiento_id,
    )

    if (
        movimiento.origen
        != MovimientoCaja.OrigenMovimiento.MANUAL
    ):
        messages.warning(
            request,
            "Los movimientos automáticos deben modificarse "
            "desde el documento que los originó.",
        )

        return redirect(
            "gestion:movimiento_caja_detalle",
            movimiento_id=movimiento.id,
        )

    if request.method == "POST":
        formulario = MovimientoCajaForm(
            request.POST,
            instance=movimiento,
        )

        if formulario.is_valid():
            with transaction.atomic():
                movimiento = formulario.save(
                    commit=False
                )

                movimiento.origen = (
                    MovimientoCaja.OrigenMovimiento.MANUAL
                )

                movimiento.venta = None
                movimiento.abono = None
                movimiento.compra = None

                movimiento.save()

            messages.success(
                request,
                "El movimiento fue actualizado correctamente.",
            )

            return redirect(
                "gestion:movimientos_caja_lista"
            )

    else:
        formulario = MovimientoCajaForm(
            instance=movimiento
        )

    return render(
        request,
        "gestion/movimientos_caja/formulario.html",
        {
            "titulo": "Editar movimiento",
            "seccion_activa": "movimientos_caja",
            "formulario": formulario,
            "movimiento": movimiento,
            "es_edicion": True,
        },
    )


@login_required
@permiso_requerido(
    "gestion.view_movimientocaja"
)
def movimiento_caja_detalle(
    request,
    movimiento_id,
):
    movimiento = get_object_or_404(
        MovimientoCaja.objects.select_related(
            "flujo_pago",
            "cuenta_pago",
            "venta__cliente",
            "abono__venta__cliente",
            "compra__proveedor",
        ),
        pk=movimiento_id,
    )

    return render(
        request,
        "gestion/movimientos_caja/detalle.html",
        {
            "titulo": "Detalle del movimiento",
            "seccion_activa": "movimientos_caja",
            "movimiento": movimiento,
        },
    )


@login_required
@require_POST
def movimiento_caja_cambiar_estado(
    request,
    movimiento_id,
):
    movimiento = get_object_or_404(
        MovimientoCaja,
        pk=movimiento_id,
    )

    if (
        movimiento.origen
        != MovimientoCaja.OrigenMovimiento.MANUAL
    ):
        messages.warning(
            request,
            "Los movimientos automáticos deben cambiarse "
            "desde la venta, compra o abono que los originó.",
        )

        siguiente = request.POST.get("next")

        if siguiente:
            return redirect(siguiente)

        return redirect(
            "gestion:movimiento_caja_detalle",
            movimiento_id=movimiento.id,
        )

    movimiento.activo = not movimiento.activo

    movimiento.save(
        update_fields=[
            "activo",
            "actualizado_en",
        ]
    )

    nuevo_estado = (
        "reactivado"
        if movimiento.activo
        else "inactivado"
    )

    messages.success(
        request,
        f"El movimiento fue {nuevo_estado}.",
    )

    siguiente = request.POST.get("next")

    if siguiente:
        return redirect(siguiente)

    return redirect(
        "gestion:movimientos_caja_lista"
    )

# ============================================================
# REPORTES
# ============================================================


def obtener_ventas_reporte(request):
    consulta = request.GET.get("q", "").strip()
    tipo = request.GET.get("tipo", "").strip()
    cliente_id = request.GET.get("cliente", "").strip()
    vendedor_id = request.GET.get("vendedor", "").strip()
    zona_id = request.GET.get("zona", "").strip()
    estado = request.GET.get("estado", "activos").strip()
    estado_cartera = request.GET.get(
        "estado_cartera",
        "",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    campo_decimal = DecimalField(
        max_digits=14,
        decimal_places=2,
    )

    cero_decimal = Value(
        Decimal("0.00"),
        output_field=campo_decimal,
    )

    ventas = Venta.objects.select_related(
        "cliente",
        "vendedor",
        "zona",
        "flujo_pago",
        "cuenta_pago",
    ).annotate(
        abonado_reporte=Coalesce(
            Sum(
                "abonos__valor",
                filter=Q(abonos__activo=True),
            ),
            cero_decimal,
            output_field=campo_decimal,
        )
    )

    if consulta:
        ventas = ventas.filter(
            Q(numero_venta__icontains=consulta)
            | Q(cliente__nombre__icontains=consulta)
            | Q(cliente__telefono__icontains=consulta)
            | Q(vendedor__nombre__icontains=consulta)
            | Q(zona__nombre__icontains=consulta)
            | Q(observacion__icontains=consulta)
        )

    if tipo:
        ventas = ventas.filter(tipo=tipo)

    if cliente_id:
        ventas = ventas.filter(cliente_id=cliente_id)

    if vendedor_id:
        ventas = ventas.filter(vendedor_id=vendedor_id)

    if zona_id:
        ventas = ventas.filter(zona_id=zona_id)

    if fecha_inicio:
        ventas = ventas.filter(fecha__gte=fecha_inicio)

    if fecha_fin:
        ventas = ventas.filter(fecha__lte=fecha_fin)

    if estado == "activos":
        ventas = ventas.filter(activo=True)

    elif estado == "inactivos":
        ventas = ventas.filter(activo=False)

    if estado_cartera == "pendientes":
        ventas = ventas.filter(
            tipo=Venta.TipoVenta.CREDITO,
            abonado_reporte__lt=F("valor_total"),
        )

    elif estado_cartera == "parciales":
        ventas = ventas.filter(
            tipo=Venta.TipoVenta.CREDITO,
            abonado_reporte__gt=Decimal("0.00"),
            abonado_reporte__lt=F("valor_total"),
        )

    elif estado_cartera == "pagadas":
        ventas = ventas.filter(
            tipo=Venta.TipoVenta.CREDITO,
            abonado_reporte__gte=F("valor_total"),
        )

    elif estado_cartera == "sin_abonos":
        ventas = ventas.filter(
            tipo=Venta.TipoVenta.CREDITO,
            abonado_reporte=Decimal("0.00"),
        )

    return ventas.order_by(
        "-fecha",
        "-id",
    )

PERMISOS_REPORTES = [
    "gestion.view_venta",
    "gestion.view_compra",
    "gestion.view_abono",
    "gestion.view_movimientocaja",
]


@login_required
@permiso_requerido("gestion.view_venta")
def reporte_ventas(request):
    ventas = obtener_ventas_reporte(request)

    consulta = request.GET.get("q", "").strip()
    tipo = request.GET.get("tipo", "").strip()
    cliente_id = request.GET.get("cliente", "").strip()
    vendedor_id = request.GET.get("vendedor", "").strip()
    zona_id = request.GET.get("zona", "").strip()
    estado = request.GET.get("estado", "activos").strip()

    estado_cartera = request.GET.get(
        "estado_cartera",
        "",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    campo_decimal = DecimalField(
        max_digits=14,
        decimal_places=2,
    )

    cero_decimal = Value(
        Decimal("0.00"),
        output_field=campo_decimal,
    )

    resumen = ventas.aggregate(
        total_ventas=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        ),
        total_abonado=Coalesce(
            Sum("abonado_reporte"),
            cero_decimal,
            output_field=campo_decimal,
        ),
        cantidad=Count("id"),
    )

    total_ventas = resumen["total_ventas"]
    total_abonado = resumen["total_abonado"]

    total_saldo = (
        total_ventas
        - total_abonado
    )

    total_contado = ventas.filter(
        tipo=Venta.TipoVenta.CONTADO
    ).aggregate(
        total=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        )
    )["total"]

    total_credito = ventas.filter(
        tipo=Venta.TipoVenta.CREDITO
    ).aggregate(
        total=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        )
    )["total"]

    paginador = Paginator(
        ventas,
        20,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    clientes = Cliente.objects.filter(
        activo=True
    ).order_by("nombre")

    vendedores = Vendedor.objects.filter(
        activo=True
    ).order_by("nombre")

    zonas = Zona.objects.filter(
        activo=True
    ).order_by("nombre")

    contexto = {
        "titulo": "Reporte de ventas",
        "seccion_activa": "reportes",
        "pagina": pagina,

        "consulta": consulta,
        "tipo": tipo,
        "cliente_id": cliente_id,
        "vendedor_id": vendedor_id,
        "zona_id": zona_id,
        "estado": estado,
        "estado_cartera": estado_cartera,
        "fecha_inicio": fecha_inicio,
        "fecha_fin": fecha_fin,

        "clientes": clientes,
        "vendedores": vendedores,
        "zonas": zonas,
        "tipos_venta": Venta.TipoVenta.choices,

        "cantidad_ventas": resumen["cantidad"],
        "total_ventas": total_ventas,
        "total_contado": total_contado,
        "total_credito": total_credito,
        "total_abonado": total_abonado,
        "total_saldo": total_saldo,
    }

    return render(
        request,
        "gestion/reportes/ventas.html",
        contexto,
    )

@login_required
@permiso_requerido("gestion.view_venta")
def reporte_ventas_excel(request):
    ventas = obtener_ventas_reporte(request)

    libro = Workbook()
    hoja = libro.active
    hoja.title = "Reporte de ventas"

    encabezados = [
        "Número de venta",
        "Fecha",
        "Cliente",
        "Teléfono",
        "Vendedor",
        "Zona",
        "Tipo",
        "Flujo de pago",
        "Cuenta de pago",
        "Valor total",
        "Total abonado",
        "Saldo pendiente",
        "Estado de cartera",
        "Estado del registro",
        "Observación",
    ]

    relleno_encabezado = PatternFill(
        fill_type="solid",
        fgColor="F2C94C",
    )

    fuente_encabezado = Font(
        bold=True,
        color="3B2C00",
    )

    for columna, encabezado in enumerate(
        encabezados,
        start=1,
    ):
        celda = hoja.cell(
            row=1,
            column=columna,
            value=encabezado,
        )

        celda.fill = relleno_encabezado
        celda.font = fuente_encabezado
        celda.alignment = Alignment(
            horizontal="center",
            vertical="center",
        )

    fila_actual = 2

    total_general = Decimal("0.00")
    total_abonado_general = Decimal("0.00")
    total_saldo_general = Decimal("0.00")

    for venta in ventas.iterator():
        total = venta.valor_total
        abonado = venta.abonado_reporte

        if venta.tipo == Venta.TipoVenta.CREDITO:
            saldo = max(
                total - abonado,
                Decimal("0.00"),
            )

            if saldo <= Decimal("0.00"):
                estado_cartera = "Pagada"

            elif abonado > Decimal("0.00"):
                estado_cartera = "Parcial"

            else:
                estado_cartera = "Pendiente"

        else:
            saldo = Decimal("0.00")
            estado_cartera = "No aplica"

        cuenta = (
            str(venta.cuenta_pago)
            if venta.cuenta_pago
            else ""
        )

        flujo = (
            venta.flujo_pago.nombre
            if venta.flujo_pago
            else ""
        )

        valores = [
            venta.numero_venta,
            venta.fecha,
            venta.cliente.nombre,
            venta.cliente.telefono or "",
            venta.vendedor.nombre,
            venta.zona.nombre,
            venta.get_tipo_display(),
            flujo,
            cuenta,
            float(total),
            float(abonado),
            float(saldo),
            estado_cartera,
            "Activo" if venta.activo else "Inactivo",
            venta.observacion or "",
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            celda = hoja.cell(
                row=fila_actual,
                column=columna,
                value=valor,
            )

            celda.alignment = Alignment(
                vertical="top",
            )

        for columna_moneda in (
            10,
            11,
            12,
        ):
            hoja.cell(
                row=fila_actual,
                column=columna_moneda,
            ).number_format = '$ #,##0.00'

        hoja.cell(
            row=fila_actual,
            column=2,
        ).number_format = "dd/mm/yyyy"

        total_general += total
        total_abonado_general += abonado
        total_saldo_general += saldo

        fila_actual += 1

    fila_total = fila_actual + 1

    hoja.cell(
        row=fila_total,
        column=9,
        value="TOTALES",
    ).font = Font(bold=True)

    hoja.cell(
        row=fila_total,
        column=10,
        value=float(total_general),
    )

    hoja.cell(
        row=fila_total,
        column=11,
        value=float(total_abonado_general),
    )

    hoja.cell(
        row=fila_total,
        column=12,
        value=float(total_saldo_general),
    )

    for columna_moneda in (
        10,
        11,
        12,
    ):
        celda = hoja.cell(
            row=fila_total,
            column=columna_moneda,
        )

        celda.font = Font(bold=True)
        celda.number_format = '$ #,##0.00'

    anchos = {
        1: 24,
        2: 13,
        3: 30,
        4: 17,
        5: 25,
        6: 20,
        7: 14,
        8: 20,
        9: 30,
        10: 17,
        11: 17,
        12: 17,
        13: 18,
        14: 17,
        15: 40,
    }

    for numero_columna, ancho in anchos.items():
        letra = get_column_letter(
            numero_columna
        )

        hoja.column_dimensions[
            letra
        ].width = ancho

    hoja.freeze_panes = "A2"
    hoja.auto_filter.ref = (
        f"A1:O{max(fila_actual - 1, 1)}"
    )

    archivo = BytesIO()
    libro.save(archivo)
    archivo.seek(0)

    fecha_archivo = timezone.localdate().strftime(
        "%Y-%m-%d"
    )

    respuesta = HttpResponse(
        archivo.getvalue(),
        content_type=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        ),
    )

    respuesta[
        "Content-Disposition"
    ] = (
        f'attachment; filename="'
        f'reporte_ventas_{fecha_archivo}.xlsx"'
    )

    return respuesta

def obtener_compras_reporte(request):
    consulta = request.GET.get("q", "").strip()
    proveedor_id = request.GET.get("proveedor", "").strip()
    flujo_id = request.GET.get("flujo", "").strip()
    cuenta_id = request.GET.get("cuenta", "").strip()
    centro_costo_id = request.GET.get(
        "centro_costo",
        "",
    ).strip()

    estado = request.GET.get(
        "estado",
        "activos",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    compras = Compra.objects.select_related(
        "proveedor",
        "flujo_pago",
        "cuenta_pago",
    ).prefetch_related(
        "items__descripcion_compra",
        "items__centro_costo",
    )

    if consulta:
        compras = compras.filter(
            Q(numero_compra__icontains=consulta)
            | Q(numero_factura__icontains=consulta)
            | Q(proveedor__nombre__icontains=consulta)
            | Q(observacion__icontains=consulta)
            | Q(
                items__descripcion_compra__nombre__icontains=consulta
            )
            | Q(
                items__centro_costo__nombre__icontains=consulta
            )
        )

    if proveedor_id:
        compras = compras.filter(
            proveedor_id=proveedor_id
        )

    if flujo_id:
        compras = compras.filter(
            flujo_pago_id=flujo_id
        )

    if cuenta_id:
        compras = compras.filter(
            cuenta_pago_id=cuenta_id
        )

    if centro_costo_id:
        compras = compras.filter(
            items__centro_costo_id=centro_costo_id
        )

    if fecha_inicio:
        compras = compras.filter(
            fecha__gte=fecha_inicio
        )

    if fecha_fin:
        compras = compras.filter(
            fecha__lte=fecha_fin
        )

    if estado == "activos":
        compras = compras.filter(
            activo=True
        )

    elif estado == "inactivos":
        compras = compras.filter(
            activo=False
        )

    return compras.distinct().order_by(
        "-fecha",
        "-id",
    )
@login_required
@permiso_requerido("gestion.view_compra")
def reporte_compras(request):
    compras = obtener_compras_reporte(request)

    consulta = request.GET.get("q", "").strip()
    proveedor_id = request.GET.get(
        "proveedor",
        "",
    ).strip()

    flujo_id = request.GET.get(
        "flujo",
        "",
    ).strip()

    cuenta_id = request.GET.get(
        "cuenta",
        "",
    ).strip()

    centro_costo_id = request.GET.get(
        "centro_costo",
        "",
    ).strip()

    estado = request.GET.get(
        "estado",
        "activos",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    campo_decimal = DecimalField(
        max_digits=14,
        decimal_places=2,
    )

    cero_decimal = Value(
        Decimal("0.00"),
        output_field=campo_decimal,
    )

    resumen = compras.aggregate(
        total_compras=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        ),
        promedio_compra=Coalesce(
            Avg("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        ),
        cantidad=Count(
            "id",
            distinct=True,
        ),
    )

    compras_activas = compras.filter(
        activo=True
    ).count()

    compras_inactivas = compras.filter(
        activo=False
    ).count()

    ids_compras = compras.values_list(
        "id",
        flat=True,
    )

    resumen_proveedores = (
        Compra.objects.filter(
            id__in=ids_compras
        )
        .values(
            "proveedor__id",
            "proveedor__nombre",
        )
        .annotate(
            cantidad=Count("id"),
            total=Coalesce(
                Sum("valor_total"),
                cero_decimal,
                output_field=campo_decimal,
            ),
        )
        .order_by("-total")[:5]
    )

    resumen_centros = (
        CompraItem.objects.filter(
            compra_id__in=ids_compras
        )
        .values(
            "centro_costo__id",
            "centro_costo__nombre",
            "centro_costo__color",
        )
        .annotate(
            cantidad_items=Count("id"),
            total=Coalesce(
                Sum("valor_total"),
                cero_decimal,
                output_field=campo_decimal,
            ),
        )
        .order_by("-total")
    )

    paginador = Paginator(
        compras,
        20,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    proveedores = Proveedor.objects.filter(
        activo=True
    ).order_by("nombre")

    flujos = FlujoPago.objects.filter(
        activo=True
    ).order_by("nombre")

    cuentas = CuentaPago.objects.filter(
        activo=True
    ).order_by(
        "banco",
        "titular",
    )

    centros_costo = CentroCosto.objects.filter(
        activo=True
    ).order_by(
        "prioridad",
        "nombre",
    )

    contexto = {
        "titulo": "Reporte de compras",
        "seccion_activa": "reportes",

        "pagina": pagina,
        "consulta": consulta,
        "proveedor_id": proveedor_id,
        "flujo_id": flujo_id,
        "cuenta_id": cuenta_id,
        "centro_costo_id": centro_costo_id,
        "estado": estado,
        "fecha_inicio": fecha_inicio,
        "fecha_fin": fecha_fin,

        "proveedores": proveedores,
        "flujos": flujos,
        "cuentas": cuentas,
        "centros_costo": centros_costo,

        "cantidad_compras": resumen["cantidad"],
        "total_compras": resumen["total_compras"],
        "promedio_compra": resumen["promedio_compra"],
        "compras_activas": compras_activas,
        "compras_inactivas": compras_inactivas,

        "resumen_proveedores": resumen_proveedores,
        "resumen_centros": resumen_centros,
    }

    return render(
        request,
        "gestion/reportes/compras.html",
        contexto,
    )

@login_required
@permiso_requerido("gestion.view_compra")
def reporte_compras_excel(request):
    compras = obtener_compras_reporte(request)

    libro = Workbook()

    hoja_compras = libro.active
    hoja_compras.title = "Compras"

    hoja_detalle = libro.create_sheet(
        title="Detalle",
    )

    hoja_centros = libro.create_sheet(
        title="Resumen por centro",
    )

    relleno_encabezado = PatternFill(
        fill_type="solid",
        fgColor="F2C94C",
    )

    fuente_encabezado = Font(
        bold=True,
        color="3B2C00",
    )

    alineacion_encabezado = Alignment(
        horizontal="center",
        vertical="center",
    )

    formato_moneda = '$ #,##0.00'
    formato_cantidad = '#,##0.000'
    formato_fecha = "dd/mm/yyyy"

    # ========================================================
    # HOJA 1: COMPRAS
    # ========================================================

    encabezados_compras = [
        "ID_COMPRA",
        "Número de compra",
        "Fecha",
        "Proveedor",
        "Número de factura",
        "Flujo de pago",
        "Cuenta de pago",
        "Valor total",
        "Cantidad de conceptos",
        "Estado",
        "Observación",
    ]

    for columna, encabezado in enumerate(
        encabezados_compras,
        start=1,
    ):
        celda = hoja_compras.cell(
            row=1,
            column=columna,
            value=encabezado,
        )

        celda.fill = relleno_encabezado
        celda.font = fuente_encabezado
        celda.alignment = alineacion_encabezado

    fila_compra = 2
    total_general = Decimal("0.00")
    cantidad_general = 0

    for compra in compras.iterator():
        cuenta = (
            str(compra.cuenta_pago)
            if compra.cuenta_pago
            else ""
        )

        valores = [
            compra.id,
            compra.numero_compra,
            compra.fecha,
            compra.proveedor.nombre,
            compra.numero_factura or "",
            compra.flujo_pago.nombre,
            cuenta,
            float(compra.valor_total),
            compra.items.count(),
            "Activa" if compra.activo else "Inactiva",
            compra.observacion or "",
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            celda = hoja_compras.cell(
                row=fila_compra,
                column=columna,
                value=valor,
            )

            celda.alignment = Alignment(
                vertical="top",
            )

        hoja_compras.cell(
            row=fila_compra,
            column=3,
        ).number_format = formato_fecha

        hoja_compras.cell(
            row=fila_compra,
            column=8,
        ).number_format = formato_moneda

        total_general += compra.valor_total
        cantidad_general += 1
        fila_compra += 1

    fila_total = fila_compra + 1

    hoja_compras.cell(
        row=fila_total,
        column=6,
        value="TOTAL GENERAL",
    ).font = Font(bold=True)

    hoja_compras.cell(
        row=fila_total,
        column=8,
        value=float(total_general),
    )

    hoja_compras.cell(
        row=fila_total,
        column=8,
    ).font = Font(bold=True)

    hoja_compras.cell(
        row=fila_total,
        column=8,
    ).number_format = formato_moneda

    hoja_compras.cell(
        row=fila_total,
        column=9,
        value=f"{cantidad_general} compras",
    ).font = Font(bold=True)

    anchos_compras = {
        1: 13,
        2: 25,
        3: 13,
        4: 30,
        5: 20,
        6: 20,
        7: 30,
        8: 18,
        9: 20,
        10: 15,
        11: 45,
    }

    for numero_columna, ancho in anchos_compras.items():
        hoja_compras.column_dimensions[
            get_column_letter(numero_columna)
        ].width = ancho

    hoja_compras.column_dimensions["A"].hidden = True

    hoja_compras.freeze_panes = "A2"

    hoja_compras.auto_filter.ref = (
        f"A1:K{max(fila_compra - 1, 1)}"
    )

    # ========================================================
    # HOJA 2: DETALLE DE LAS COMPRAS
    # ========================================================

    encabezados_detalle = [
        "ID_COMPRA",
        "ID_ITEM",
        "Número de compra",
        "Fecha",
        "Proveedor",
        "Concepto",
        "Departamento",
        "Fuente",
        "Centro de costo",
        "Unidad",
        "Cantidad",
        "Precio unitario",
        "Valor total",
        "Observación",
    ]

    for columna, encabezado in enumerate(
        encabezados_detalle,
        start=1,
    ):
        celda = hoja_detalle.cell(
            row=1,
            column=columna,
            value=encabezado,
        )

        celda.fill = relleno_encabezado
        celda.font = fuente_encabezado
        celda.alignment = alineacion_encabezado

    ids_compras = list(
        compras.values_list(
            "id",
            flat=True,
        )
    )

    detalles = CompraItem.objects.filter(
        compra_id__in=ids_compras
    ).select_related(
        "compra__proveedor",
        "descripcion_compra",
        "centro_costo",
    ).order_by(
        "-compra__fecha",
        "-compra_id",
        "id",
    )

    fila_detalle = 2
    total_detalles = Decimal("0.00")

    for item in detalles.iterator():
        valores = [
            item.compra_id,
            item.id,
            item.compra.numero_compra,
            item.compra.fecha,
            item.compra.proveedor.nombre,
            item.descripcion_compra.nombre,
            item.descripcion_compra.departamento,
            item.descripcion_compra.fuente,
            item.centro_costo.nombre,
            item.unidad or "",
            float(item.cantidad),
            float(item.precio_unitario),
            float(item.valor_total),
            item.observacion or "",
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            celda = hoja_detalle.cell(
                row=fila_detalle,
                column=columna,
                value=valor,
            )

            celda.alignment = Alignment(
                vertical="top",
            )

        hoja_detalle.cell(
            row=fila_detalle,
            column=4,
        ).number_format = formato_fecha

        hoja_detalle.cell(
            row=fila_detalle,
            column=11,
        ).number_format = formato_cantidad

        hoja_detalle.cell(
            row=fila_detalle,
            column=12,
        ).number_format = formato_moneda

        hoja_detalle.cell(
            row=fila_detalle,
            column=13,
        ).number_format = formato_moneda

        total_detalles += item.valor_total
        fila_detalle += 1

    fila_total_detalle = fila_detalle + 1

    hoja_detalle.cell(
        row=fila_total_detalle,
        column=12,
        value="TOTAL",
    ).font = Font(bold=True)

    hoja_detalle.cell(
        row=fila_total_detalle,
        column=13,
        value=float(total_detalles),
    )

    hoja_detalle.cell(
        row=fila_total_detalle,
        column=13,
    ).font = Font(bold=True)

    hoja_detalle.cell(
        row=fila_total_detalle,
        column=13,
    ).number_format = formato_moneda

    anchos_detalle = {
        1: 13,
        2: 13,
        3: 25,
        4: 13,
        5: 28,
        6: 30,
        7: 20,
        8: 20,
        9: 23,
        10: 15,
        11: 14,
        12: 18,
        13: 18,
        14: 40,
    }

    for numero_columna, ancho in anchos_detalle.items():
        hoja_detalle.column_dimensions[
            get_column_letter(numero_columna)
        ].width = ancho

    hoja_detalle.column_dimensions["A"].hidden = True
    hoja_detalle.column_dimensions["B"].hidden = True

    hoja_detalle.freeze_panes = "A2"

    hoja_detalle.auto_filter.ref = (
        f"A1:N{max(fila_detalle - 1, 1)}"
    )

    # ========================================================
    # HOJA 3: RESUMEN POR CENTRO DE COSTO
    # ========================================================

    encabezados_centros = [
        "Centro de costo",
        "Cantidad de conceptos",
        "Valor total",
        "Participación",
    ]

    for columna, encabezado in enumerate(
        encabezados_centros,
        start=1,
    ):
        celda = hoja_centros.cell(
            row=1,
            column=columna,
            value=encabezado,
        )

        celda.fill = relleno_encabezado
        celda.font = fuente_encabezado
        celda.alignment = alineacion_encabezado

    campo_decimal = DecimalField(
        max_digits=14,
        decimal_places=2,
    )

    cero_decimal = Value(
        Decimal("0.00"),
        output_field=campo_decimal,
    )

    resumen_centros = (
        CompraItem.objects.filter(
            compra_id__in=ids_compras
        )
        .values(
            "centro_costo__nombre",
        )
        .annotate(
            cantidad=Count("id"),
            total=Coalesce(
                Sum("valor_total"),
                cero_decimal,
                output_field=campo_decimal,
            ),
        )
        .order_by("-total")
    )

    total_centros = sum(
        (
            registro["total"]
            for registro in resumen_centros
        ),
        Decimal("0.00"),
    )

    fila_centro = 2

    for registro in resumen_centros:
        porcentaje = Decimal("0.00")

        if total_centros > Decimal("0.00"):
            porcentaje = (
                registro["total"]
                / total_centros
            )

        hoja_centros.cell(
            row=fila_centro,
            column=1,
            value=registro[
                "centro_costo__nombre"
            ],
        )

        hoja_centros.cell(
            row=fila_centro,
            column=2,
            value=registro["cantidad"],
        )

        hoja_centros.cell(
            row=fila_centro,
            column=3,
            value=float(registro["total"]),
        ).number_format = formato_moneda

        hoja_centros.cell(
            row=fila_centro,
            column=4,
            value=float(porcentaje),
        ).number_format = "0.00%"

        fila_centro += 1

    hoja_centros.cell(
        row=fila_centro + 1,
        column=1,
        value="TOTAL",
    ).font = Font(bold=True)

    hoja_centros.cell(
        row=fila_centro + 1,
        column=3,
        value=float(total_centros),
    )

    hoja_centros.cell(
        row=fila_centro + 1,
        column=3,
    ).font = Font(bold=True)

    hoja_centros.cell(
        row=fila_centro + 1,
        column=3,
    ).number_format = formato_moneda

    hoja_centros.column_dimensions["A"].width = 30
    hoja_centros.column_dimensions["B"].width = 24
    hoja_centros.column_dimensions["C"].width = 20
    hoja_centros.column_dimensions["D"].width = 18

    hoja_centros.freeze_panes = "A2"

    # ========================================================
    # RESPUESTA
    # ========================================================

    archivo = BytesIO()
    libro.save(archivo)
    archivo.seek(0)

    fecha_archivo = timezone.localdate().strftime(
        "%Y-%m-%d"
    )

    respuesta = HttpResponse(
        archivo.getvalue(),
        content_type=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        ),
    )

    respuesta[
        "Content-Disposition"
    ] = (
        f'attachment; filename="'
        f'reporte_compras_{fecha_archivo}.xlsx"'
    )

    return respuesta

def obtener_movimientos_caja_reporte(request):
    consulta = request.GET.get(
        "q",
        "",
    ).strip()

    tipo = request.GET.get(
        "tipo",
        "",
    ).strip()

    origen = request.GET.get(
        "origen",
        "",
    ).strip()

    flujo_id = request.GET.get(
        "flujo",
        "",
    ).strip()

    cuenta_id = request.GET.get(
        "cuenta",
        "",
    ).strip()

    estado = request.GET.get(
        "estado",
        "activos",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    movimientos = MovimientoCaja.objects.select_related(
        "flujo_pago",
        "cuenta_pago",
        "venta__cliente",
        "abono__venta__cliente",
        "compra__proveedor",
    ).all()

    if consulta:
        movimientos = movimientos.filter(
            Q(concepto__icontains=consulta)
            | Q(referencia__icontains=consulta)
            | Q(observacion__icontains=consulta)
            | Q(
                venta__numero_venta__icontains=consulta
            )
            | Q(
                venta__cliente__nombre__icontains=consulta
            )
            | Q(
                abono__venta__numero_venta__icontains=consulta
            )
            | Q(
                abono__venta__cliente__nombre__icontains=consulta
            )
            | Q(
                compra__numero_compra__icontains=consulta
            )
            | Q(
                compra__proveedor__nombre__icontains=consulta
            )
        )

    if tipo:
        movimientos = movimientos.filter(
            tipo=tipo
        )

    if origen:
        movimientos = movimientos.filter(
            origen=origen
        )

    if flujo_id:
        movimientos = movimientos.filter(
            flujo_pago_id=flujo_id
        )

    if cuenta_id:
        movimientos = movimientos.filter(
            cuenta_pago_id=cuenta_id
        )

    if fecha_inicio:
        movimientos = movimientos.filter(
            fecha__gte=fecha_inicio
        )

    if fecha_fin:
        movimientos = movimientos.filter(
            fecha__lte=fecha_fin
        )

    if estado == "activos":
        movimientos = movimientos.filter(
            activo=True
        )

    elif estado == "inactivos":
        movimientos = movimientos.filter(
            activo=False
        )

    return movimientos.order_by(
        "-fecha",
        "-id",
    )

@login_required
@permiso_requerido(
    "gestion.view_movimientocaja"
)
def reporte_caja(request):
    movimientos = obtener_movimientos_caja_reporte(
        request
    )

    consulta = request.GET.get(
        "q",
        "",
    ).strip()

    tipo = request.GET.get(
        "tipo",
        "",
    ).strip()

    origen = request.GET.get(
        "origen",
        "",
    ).strip()

    flujo_id = request.GET.get(
        "flujo",
        "",
    ).strip()

    cuenta_id = request.GET.get(
        "cuenta",
        "",
    ).strip()

    estado = request.GET.get(
        "estado",
        "activos",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    campo_decimal = DecimalField(
        max_digits=14,
        decimal_places=2,
    )

    cero_decimal = Value(
        Decimal("0.00"),
        output_field=campo_decimal,
    )

    resumen = movimientos.aggregate(
        total_ingresos=Coalesce(
            Sum(
                "valor",
                filter=Q(
                    tipo=(
                        MovimientoCaja
                        .TipoMovimiento
                        .INGRESO
                    )
                ),
            ),
            cero_decimal,
            output_field=campo_decimal,
        ),
        total_egresos=Coalesce(
            Sum(
                "valor",
                filter=Q(
                    tipo=(
                        MovimientoCaja
                        .TipoMovimiento
                        .EGRESO
                    )
                ),
            ),
            cero_decimal,
            output_field=campo_decimal,
        ),
        cantidad=Count("id"),
    )

    total_ingresos = resumen["total_ingresos"]
    total_egresos = resumen["total_egresos"]
    saldo = total_ingresos - total_egresos

    ingresos_manual = movimientos.filter(
        tipo=MovimientoCaja.TipoMovimiento.INGRESO,
        origen=MovimientoCaja.OrigenMovimiento.MANUAL,
    ).aggregate(
        total=Coalesce(
            Sum("valor"),
            cero_decimal,
            output_field=campo_decimal,
        )
    )["total"]

    egresos_manual = movimientos.filter(
        tipo=MovimientoCaja.TipoMovimiento.EGRESO,
        origen=MovimientoCaja.OrigenMovimiento.MANUAL,
    ).aggregate(
        total=Coalesce(
            Sum("valor"),
            cero_decimal,
            output_field=campo_decimal,
        )
    )["total"]

    movimientos_automaticos = movimientos.exclude(
        origen=MovimientoCaja.OrigenMovimiento.MANUAL
    ).count()

    movimientos_manuales = movimientos.filter(
        origen=MovimientoCaja.OrigenMovimiento.MANUAL
    ).count()

    resumen_flujos = (
        movimientos
        .values(
            "flujo_pago__id",
            "flujo_pago__nombre",
        )
        .annotate(
            ingresos=Coalesce(
                Sum(
                    "valor",
                    filter=Q(
                        tipo=(
                            MovimientoCaja
                            .TipoMovimiento
                            .INGRESO
                        )
                    ),
                ),
                cero_decimal,
                output_field=campo_decimal,
            ),
            egresos=Coalesce(
                Sum(
                    "valor",
                    filter=Q(
                        tipo=(
                            MovimientoCaja
                            .TipoMovimiento
                            .EGRESO
                        )
                    ),
                ),
                cero_decimal,
                output_field=campo_decimal,
            ),
            cantidad=Count("id"),
        )
        .order_by(
            "flujo_pago__nombre"
        )
    )

    resumen_cuentas = (
        movimientos
        .values(
            "cuenta_pago__id",
            "cuenta_pago__banco",
            "cuenta_pago__titular",
        )
        .annotate(
            ingresos=Coalesce(
                Sum(
                    "valor",
                    filter=Q(
                        tipo=(
                            MovimientoCaja
                            .TipoMovimiento
                            .INGRESO
                        )
                    ),
                ),
                cero_decimal,
                output_field=campo_decimal,
            ),
            egresos=Coalesce(
                Sum(
                    "valor",
                    filter=Q(
                        tipo=(
                            MovimientoCaja
                            .TipoMovimiento
                            .EGRESO
                        )
                    ),
                ),
                cero_decimal,
                output_field=campo_decimal,
            ),
            cantidad=Count("id"),
        )
        .order_by(
            "cuenta_pago__banco",
            "cuenta_pago__titular",
        )
    )

    for registro in resumen_flujos:
        registro["saldo"] = (
            registro["ingresos"]
            - registro["egresos"]
        )

    for registro in resumen_cuentas:
        registro["saldo"] = (
            registro["ingresos"]
            - registro["egresos"]
        )

        if registro["cuenta_pago__id"] is None:
            registro["nombre_cuenta"] = (
                "Sin cuenta / Efectivo"
            )
        else:
            registro["nombre_cuenta"] = (
                f'{registro["cuenta_pago__banco"]} - '
                f'{registro["cuenta_pago__titular"]}'
            )

    paginador = Paginator(
        movimientos,
        25,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    flujos = FlujoPago.objects.filter(
        activo=True
    ).order_by("nombre")

    cuentas = CuentaPago.objects.filter(
        activo=True
    ).order_by(
        "banco",
        "titular",
    )

    contexto = {
        "titulo": "Reporte de caja",
        "seccion_activa": "reportes",

        "pagina": pagina,
        "consulta": consulta,
        "tipo": tipo,
        "origen": origen,
        "flujo_id": flujo_id,
        "cuenta_id": cuenta_id,
        "estado": estado,
        "fecha_inicio": fecha_inicio,
        "fecha_fin": fecha_fin,

        "flujos": flujos,
        "cuentas": cuentas,
        "tipos_movimiento": (
            MovimientoCaja
            .TipoMovimiento
            .choices
        ),
        "origenes_movimiento": (
            MovimientoCaja
            .OrigenMovimiento
            .choices
        ),

        "cantidad_movimientos": resumen["cantidad"],
        "total_ingresos": total_ingresos,
        "total_egresos": total_egresos,
        "saldo": saldo,

        "ingresos_manual": ingresos_manual,
        "egresos_manual": egresos_manual,
        "movimientos_automaticos": (
            movimientos_automaticos
        ),
        "movimientos_manuales": (
            movimientos_manuales
        ),

        "resumen_flujos": resumen_flujos,
        "resumen_cuentas": resumen_cuentas,
    }

    return render(
        request,
        "gestion/reportes/caja.html",
        contexto,
    )

@login_required
@permiso_requerido(
    "gestion.view_movimientocaja"
)
def reporte_caja_excel(request):
    movimientos = obtener_movimientos_caja_reporte(
        request
    )

    libro = Workbook()

    hoja_movimientos = libro.active
    hoja_movimientos.title = "Movimientos"

    hoja_flujos = libro.create_sheet(
        title="Resumen por flujo",
    )

    hoja_cuentas = libro.create_sheet(
        title="Resumen por cuenta",
    )

    relleno_encabezado = PatternFill(
        fill_type="solid",
        fgColor="F2C94C",
    )

    fuente_encabezado = Font(
        bold=True,
        color="3B2C00",
    )

    alineacion_encabezado = Alignment(
        horizontal="center",
        vertical="center",
    )

    formato_moneda = '$ #,##0.00'
    formato_fecha = "dd/mm/yyyy"

    # ========================================================
    # HOJA 1: MOVIMIENTOS
    # ========================================================

    encabezados = [
        "Fecha",
        "Tipo",
        "Origen",
        "Concepto",
        "Valor",
        "Flujo de pago",
        "Cuenta de pago",
        "Referencia",
        "Documento relacionado",
        "Tercero",
        "Estado",
        "Observación",
    ]

    for columna, encabezado in enumerate(
        encabezados,
        start=1,
    ):
        celda = hoja_movimientos.cell(
            row=1,
            column=columna,
            value=encabezado,
        )

        celda.fill = relleno_encabezado
        celda.font = fuente_encabezado
        celda.alignment = alineacion_encabezado

    fila = 2
    total_ingresos = Decimal("0.00")
    total_egresos = Decimal("0.00")

    for movimiento in movimientos.iterator():
        documento = ""
        tercero = ""

        if movimiento.venta:
            documento = (
                movimiento.venta.numero_venta
            )

            tercero = (
                movimiento.venta.cliente.nombre
            )

        elif movimiento.abono:
            documento = (
                movimiento
                .abono
                .venta
                .numero_venta
            )

            tercero = (
                movimiento
                .abono
                .venta
                .cliente
                .nombre
            )

        elif movimiento.compra:
            documento = (
                movimiento.compra.numero_compra
            )

            tercero = (
                movimiento.compra.proveedor.nombre
            )

        cuenta = (
            str(movimiento.cuenta_pago)
            if movimiento.cuenta_pago
            else ""
        )

        valor_excel = float(
            movimiento.valor
        )

        valores = [
            movimiento.fecha,
            movimiento.get_tipo_display(),
            movimiento.get_origen_display(),
            movimiento.concepto,
            valor_excel,
            movimiento.flujo_pago.nombre,
            cuenta,
            movimiento.referencia or "",
            documento,
            tercero,
            (
                "Activo"
                if movimiento.activo
                else "Inactivo"
            ),
            movimiento.observacion or "",
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            celda = hoja_movimientos.cell(
                row=fila,
                column=columna,
                value=valor,
            )

            celda.alignment = Alignment(
                vertical="top",
            )

        hoja_movimientos.cell(
            row=fila,
            column=1,
        ).number_format = formato_fecha

        hoja_movimientos.cell(
            row=fila,
            column=5,
        ).number_format = formato_moneda

        if (
            movimiento.tipo
            == MovimientoCaja.TipoMovimiento.INGRESO
        ):
            total_ingresos += movimiento.valor

        else:
            total_egresos += movimiento.valor

        fila += 1

    fila_resumen = fila + 1

    hoja_movimientos.cell(
        row=fila_resumen,
        column=3,
        value="TOTAL INGRESOS",
    ).font = Font(bold=True)

    hoja_movimientos.cell(
        row=fila_resumen,
        column=5,
        value=float(total_ingresos),
    )

    hoja_movimientos.cell(
        row=fila_resumen,
        column=5,
    ).number_format = formato_moneda

    hoja_movimientos.cell(
        row=fila_resumen + 1,
        column=3,
        value="TOTAL EGRESOS",
    ).font = Font(bold=True)

    hoja_movimientos.cell(
        row=fila_resumen + 1,
        column=5,
        value=float(total_egresos),
    )

    hoja_movimientos.cell(
        row=fila_resumen + 1,
        column=5,
    ).number_format = formato_moneda

    hoja_movimientos.cell(
        row=fila_resumen + 2,
        column=3,
        value="SALDO",
    ).font = Font(bold=True)

    hoja_movimientos.cell(
        row=fila_resumen + 2,
        column=5,
        value=float(
            total_ingresos
            - total_egresos
        ),
    )

    hoja_movimientos.cell(
        row=fila_resumen + 2,
        column=5,
    ).font = Font(bold=True)

    hoja_movimientos.cell(
        row=fila_resumen + 2,
        column=5,
    ).number_format = formato_moneda

    anchos = {
        1: 13,
        2: 14,
        3: 14,
        4: 35,
        5: 18,
        6: 20,
        7: 30,
        8: 24,
        9: 25,
        10: 30,
        11: 14,
        12: 45,
    }

    for numero_columna, ancho in anchos.items():
        hoja_movimientos.column_dimensions[
            get_column_letter(numero_columna)
        ].width = ancho

    hoja_movimientos.freeze_panes = "A2"

    hoja_movimientos.auto_filter.ref = (
        f"A1:L{max(fila - 1, 1)}"
    )

    # ========================================================
    # HOJA 2: RESUMEN POR FLUJO
    # ========================================================

    encabezados_flujo = [
        "Flujo de pago",
        "Cantidad de movimientos",
        "Ingresos",
        "Egresos",
        "Saldo",
    ]

    for columna, encabezado in enumerate(
        encabezados_flujo,
        start=1,
    ):
        celda = hoja_flujos.cell(
            row=1,
            column=columna,
            value=encabezado,
        )

        celda.fill = relleno_encabezado
        celda.font = fuente_encabezado
        celda.alignment = alineacion_encabezado

    campo_decimal = DecimalField(
        max_digits=14,
        decimal_places=2,
    )

    cero_decimal = Value(
        Decimal("0.00"),
        output_field=campo_decimal,
    )

    resumen_flujos = (
        movimientos
        .values(
            "flujo_pago__nombre",
        )
        .annotate(
            cantidad=Count("id"),
            ingresos=Coalesce(
                Sum(
                    "valor",
                    filter=Q(
                        tipo=(
                            MovimientoCaja
                            .TipoMovimiento
                            .INGRESO
                        )
                    ),
                ),
                cero_decimal,
                output_field=campo_decimal,
            ),
            egresos=Coalesce(
                Sum(
                    "valor",
                    filter=Q(
                        tipo=(
                            MovimientoCaja
                            .TipoMovimiento
                            .EGRESO
                        )
                    ),
                ),
                cero_decimal,
                output_field=campo_decimal,
            ),
        )
        .order_by(
            "flujo_pago__nombre"
        )
    )

    fila_flujo = 2

    for registro in resumen_flujos:
        saldo_flujo = (
            registro["ingresos"]
            - registro["egresos"]
        )

        valores = [
            registro["flujo_pago__nombre"],
            registro["cantidad"],
            float(registro["ingresos"]),
            float(registro["egresos"]),
            float(saldo_flujo),
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            hoja_flujos.cell(
                row=fila_flujo,
                column=columna,
                value=valor,
            )

        for columna_moneda in (
            3,
            4,
            5,
        ):
            hoja_flujos.cell(
                row=fila_flujo,
                column=columna_moneda,
            ).number_format = formato_moneda

        fila_flujo += 1

    hoja_flujos.column_dimensions["A"].width = 28
    hoja_flujos.column_dimensions["B"].width = 25
    hoja_flujos.column_dimensions["C"].width = 18
    hoja_flujos.column_dimensions["D"].width = 18
    hoja_flujos.column_dimensions["E"].width = 18

    hoja_flujos.freeze_panes = "A2"

    # ========================================================
    # HOJA 3: RESUMEN POR CUENTA
    # ========================================================

    encabezados_cuenta = [
        "Cuenta",
        "Cantidad de movimientos",
        "Ingresos",
        "Egresos",
        "Saldo",
    ]

    for columna, encabezado in enumerate(
        encabezados_cuenta,
        start=1,
    ):
        celda = hoja_cuentas.cell(
            row=1,
            column=columna,
            value=encabezado,
        )

        celda.fill = relleno_encabezado
        celda.font = fuente_encabezado
        celda.alignment = alineacion_encabezado

    resumen_cuentas = (
        movimientos
        .values(
            "cuenta_pago__id",
            "cuenta_pago__banco",
            "cuenta_pago__titular",
        )
        .annotate(
            cantidad=Count("id"),
            ingresos=Coalesce(
                Sum(
                    "valor",
                    filter=Q(
                        tipo=(
                            MovimientoCaja
                            .TipoMovimiento
                            .INGRESO
                        )
                    ),
                ),
                cero_decimal,
                output_field=campo_decimal,
            ),
            egresos=Coalesce(
                Sum(
                    "valor",
                    filter=Q(
                        tipo=(
                            MovimientoCaja
                            .TipoMovimiento
                            .EGRESO
                        )
                    ),
                ),
                cero_decimal,
                output_field=campo_decimal,
            ),
        )
        .order_by(
            "cuenta_pago__banco",
            "cuenta_pago__titular",
        )
    )

    fila_cuenta = 2

    for registro in resumen_cuentas:
        if registro["cuenta_pago__id"] is None:
            nombre_cuenta = (
                "Sin cuenta / Efectivo"
            )

        else:
            nombre_cuenta = (
                f'{registro["cuenta_pago__banco"]} - '
                f'{registro["cuenta_pago__titular"]}'
            )

        saldo_cuenta = (
            registro["ingresos"]
            - registro["egresos"]
        )

        valores = [
            nombre_cuenta,
            registro["cantidad"],
            float(registro["ingresos"]),
            float(registro["egresos"]),
            float(saldo_cuenta),
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            hoja_cuentas.cell(
                row=fila_cuenta,
                column=columna,
                value=valor,
            )

        for columna_moneda in (
            3,
            4,
            5,
        ):
            hoja_cuentas.cell(
                row=fila_cuenta,
                column=columna_moneda,
            ).number_format = formato_moneda

        fila_cuenta += 1

    hoja_cuentas.column_dimensions["A"].width = 38
    hoja_cuentas.column_dimensions["B"].width = 25
    hoja_cuentas.column_dimensions["C"].width = 18
    hoja_cuentas.column_dimensions["D"].width = 18
    hoja_cuentas.column_dimensions["E"].width = 18

    hoja_cuentas.freeze_panes = "A2"

    # ========================================================
    # RESPUESTA
    # ========================================================

    archivo = BytesIO()
    libro.save(archivo)
    archivo.seek(0)

    fecha_archivo = timezone.localdate().strftime(
        "%Y-%m-%d"
    )

    respuesta = HttpResponse(
        archivo.getvalue(),
        content_type=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        ),
    )

    respuesta[
        "Content-Disposition"
    ] = (
        f'attachment; filename="'
        f'reporte_caja_{fecha_archivo}.xlsx"'
    )

    return respuesta

def obtener_cartera_reporte(request):
    consulta = request.GET.get(
        "q",
        "",
    ).strip()

    cliente_id = request.GET.get(
        "cliente",
        "",
    ).strip()

    vendedor_id = request.GET.get(
        "vendedor",
        "",
    ).strip()

    zona_id = request.GET.get(
        "zona",
        "",
    ).strip()

    estado_cartera = request.GET.get(
        "estado_cartera",
        "pendientes",
    ).strip()

    estado = request.GET.get(
        "estado",
        "activos",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    campo_decimal = DecimalField(
        max_digits=14,
        decimal_places=2,
    )

    cero_decimal = Value(
        Decimal("0.00"),
        output_field=campo_decimal,
    )

    ventas = (
        Venta.objects.filter(
            tipo=Venta.TipoVenta.CREDITO
        )
        .select_related(
            "cliente",
            "vendedor",
            "zona",
            "flujo_pago",
            "cuenta_pago",
        )
        .annotate(
            abonado_reporte=Coalesce(
                Sum(
                    "abonos__valor",
                    filter=Q(
                        abonos__activo=True
                    ),
                ),
                cero_decimal,
                output_field=campo_decimal,
            )
        )
        .annotate(
            saldo_reporte=ExpressionWrapper(
                F("valor_total")
                - F("abonado_reporte"),
                output_field=campo_decimal,
            )
        )
    )

    if consulta:
        ventas = ventas.filter(
            Q(numero_venta__icontains=consulta)
            | Q(cliente__nombre__icontains=consulta)
            | Q(cliente__telefono__icontains=consulta)
            | Q(cliente__documento__icontains=consulta)
            | Q(vendedor__nombre__icontains=consulta)
            | Q(zona__nombre__icontains=consulta)
            | Q(observacion__icontains=consulta)
        )

    if cliente_id:
        ventas = ventas.filter(
            cliente_id=cliente_id
        )

    if vendedor_id:
        ventas = ventas.filter(
            vendedor_id=vendedor_id
        )

    if zona_id:
        ventas = ventas.filter(
            zona_id=zona_id
        )

    if fecha_inicio:
        ventas = ventas.filter(
            fecha__gte=fecha_inicio
        )

    if fecha_fin:
        ventas = ventas.filter(
            fecha__lte=fecha_fin
        )

    if estado == "activos":
        ventas = ventas.filter(
            activo=True
        )

    elif estado == "inactivos":
        ventas = ventas.filter(
            activo=False
        )

    if estado_cartera == "pendientes":
        ventas = ventas.filter(
            saldo_reporte__gt=Decimal("0.00")
        )

    elif estado_cartera == "sin_abonos":
        ventas = ventas.filter(
            abonado_reporte=Decimal("0.00"),
            saldo_reporte__gt=Decimal("0.00"),
        )

    elif estado_cartera == "parciales":
        ventas = ventas.filter(
            abonado_reporte__gt=Decimal("0.00"),
            saldo_reporte__gt=Decimal("0.00"),
        )

    elif estado_cartera == "pagadas":
        ventas = ventas.filter(
            saldo_reporte__lte=Decimal("0.00")
        )

    return ventas.order_by(
        "-fecha",
        "-id",
    )

@login_required
@permiso_requerido("gestion.view_abono")
def reporte_cartera(request):
    ventas = obtener_cartera_reporte(
        request
    )

    consulta = request.GET.get(
        "q",
        "",
    ).strip()

    cliente_id = request.GET.get(
        "cliente",
        "",
    ).strip()

    vendedor_id = request.GET.get(
        "vendedor",
        "",
    ).strip()

    zona_id = request.GET.get(
        "zona",
        "",
    ).strip()

    estado_cartera = request.GET.get(
        "estado_cartera",
        "pendientes",
    ).strip()

    estado = request.GET.get(
        "estado",
        "activos",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    ids_ventas = list(
        ventas.values_list(
            "id",
            flat=True,
        )
    )

    campo_decimal = DecimalField(
        max_digits=14,
        decimal_places=2,
    )

    cero_decimal = Value(
        Decimal("0.00"),
        output_field=campo_decimal,
    )

    resumen_ventas = Venta.objects.filter(
        id__in=ids_ventas
    ).aggregate(
        total_credito=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        ),
        cantidad=Count("id"),
    )

    total_abonado = Abono.objects.filter(
        activo=True,
        venta_id__in=ids_ventas,
    ).aggregate(
        total=Coalesce(
            Sum("valor"),
            cero_decimal,
            output_field=campo_decimal,
        )
    )["total"]

    total_credito = resumen_ventas[
        "total_credito"
    ]

    saldo_pendiente = max(
        total_credito - total_abonado,
        Decimal("0.00"),
    )

    ventas_sin_abonos = ventas.filter(
        abonado_reporte=Decimal("0.00"),
        saldo_reporte__gt=Decimal("0.00"),
    ).count()

    ventas_parciales = ventas.filter(
        abonado_reporte__gt=Decimal("0.00"),
        saldo_reporte__gt=Decimal("0.00"),
    ).count()

    ventas_pagadas = ventas.filter(
        saldo_reporte__lte=Decimal("0.00")
    ).count()

    clientes_resumen = {}

    for venta in ventas:
        cliente = venta.cliente

        if cliente.id not in clientes_resumen:
            clientes_resumen[cliente.id] = {
                "cliente_id": cliente.id,
                "nombre": cliente.nombre,
                "telefono": cliente.telefono,
                "cantidad": 0,
                "credito": Decimal("0.00"),
                "abonado": Decimal("0.00"),
                "saldo": Decimal("0.00"),
            }

        registro = clientes_resumen[
            cliente.id
        ]

        registro["cantidad"] += 1
        registro["credito"] += venta.valor_total
        registro["abonado"] += venta.abonado_reporte

        saldo_venta = max(
            venta.saldo_reporte,
            Decimal("0.00"),
        )

        registro["saldo"] += saldo_venta

    resumen_clientes = sorted(
        clientes_resumen.values(),
        key=lambda registro: registro["saldo"],
        reverse=True,
    )[:10]

    paginador = Paginator(
        ventas,
        20,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    clientes = Cliente.objects.filter(
        activo=True
    ).order_by("nombre")

    vendedores = Vendedor.objects.filter(
        activo=True
    ).order_by("nombre")

    zonas = Zona.objects.filter(
        activo=True
    ).order_by("nombre")

    contexto = {
        "titulo": "Reporte de cartera",
        "seccion_activa": "reportes",

        "pagina": pagina,
        "consulta": consulta,
        "cliente_id": cliente_id,
        "vendedor_id": vendedor_id,
        "zona_id": zona_id,
        "estado_cartera": estado_cartera,
        "estado": estado,
        "fecha_inicio": fecha_inicio,
        "fecha_fin": fecha_fin,

        "clientes": clientes,
        "vendedores": vendedores,
        "zonas": zonas,

        "cantidad_ventas": resumen_ventas["cantidad"],
        "total_credito": total_credito,
        "total_abonado": total_abonado,
        "saldo_pendiente": saldo_pendiente,

        "ventas_sin_abonos": ventas_sin_abonos,
        "ventas_parciales": ventas_parciales,
        "ventas_pagadas": ventas_pagadas,

        "resumen_clientes": resumen_clientes,
    }

    return render(
        request,
        "gestion/reportes/cartera.html",
        contexto,
    )

@login_required
@permiso_requerido("gestion.view_abono")
def reporte_cartera_excel(request):
    ventas = obtener_cartera_reporte(
        request
    )

    ids_ventas = list(
        ventas.values_list(
            "id",
            flat=True,
        )
    )

    libro = Workbook()

    hoja_cartera = libro.active
    hoja_cartera.title = "Cartera"

    hoja_abonos = libro.create_sheet(
        title="Abonos",
    )

    hoja_clientes = libro.create_sheet(
        title="Resumen por cliente",
    )

    relleno_encabezado = PatternFill(
        fill_type="solid",
        fgColor="F2C94C",
    )

    fuente_encabezado = Font(
        bold=True,
        color="3B2C00",
    )

    alineacion_encabezado = Alignment(
        horizontal="center",
        vertical="center",
    )

    formato_moneda = '$ #,##0.00'
    formato_fecha = "dd/mm/yyyy"

    # ========================================================
    # HOJA 1: CARTERA
    # ========================================================

    encabezados_cartera = [
        "Número de venta",
        "Fecha",
        "Cliente",
        "Documento",
        "Teléfono",
        "Vendedor",
        "Zona",
        "Valor financiado",
        "Total abonado",
        "Saldo pendiente",
        "Estado de cartera",
        "Estado del registro",
        "Observación",
    ]

    for columna, encabezado in enumerate(
        encabezados_cartera,
        start=1,
    ):
        celda = hoja_cartera.cell(
            row=1,
            column=columna,
            value=encabezado,
        )

        celda.fill = relleno_encabezado
        celda.font = fuente_encabezado
        celda.alignment = alineacion_encabezado

    fila = 2

    total_credito = Decimal("0.00")
    total_abonado = Decimal("0.00")
    total_saldo = Decimal("0.00")

    resumen_clientes = {}

    for venta in ventas.iterator():
        saldo = max(
            venta.saldo_reporte,
            Decimal("0.00"),
        )

        if saldo <= Decimal("0.00"):
            estado_cartera = "Pagada"

        elif venta.abonado_reporte > Decimal("0.00"):
            estado_cartera = "Parcial"

        else:
            estado_cartera = "Sin abonos"

        valores = [
            venta.numero_venta,
            venta.fecha,
            venta.cliente.nombre,
            venta.cliente.documento or "",
            venta.cliente.telefono or "",
            venta.vendedor.nombre,
            venta.zona.nombre,
            float(venta.valor_total),
            float(venta.abonado_reporte),
            float(saldo),
            estado_cartera,
            "Activa" if venta.activo else "Inactiva",
            venta.observacion or "",
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            celda = hoja_cartera.cell(
                row=fila,
                column=columna,
                value=valor,
            )

            celda.alignment = Alignment(
                vertical="top",
            )

        hoja_cartera.cell(
            row=fila,
            column=2,
        ).number_format = formato_fecha

        for columna_moneda in (
            8,
            9,
            10,
        ):
            hoja_cartera.cell(
                row=fila,
                column=columna_moneda,
            ).number_format = formato_moneda

        total_credito += venta.valor_total
        total_abonado += venta.abonado_reporte
        total_saldo += saldo

        cliente_id = venta.cliente_id

        if cliente_id not in resumen_clientes:
            resumen_clientes[cliente_id] = {
                "nombre": venta.cliente.nombre,
                "documento": (
                    venta.cliente.documento or ""
                ),
                "telefono": (
                    venta.cliente.telefono or ""
                ),
                "cantidad": 0,
                "credito": Decimal("0.00"),
                "abonado": Decimal("0.00"),
                "saldo": Decimal("0.00"),
            }

        registro = resumen_clientes[
            cliente_id
        ]

        registro["cantidad"] += 1
        registro["credito"] += venta.valor_total
        registro["abonado"] += venta.abonado_reporte
        registro["saldo"] += saldo

        fila += 1

    fila_total = fila + 1

    hoja_cartera.cell(
        row=fila_total,
        column=7,
        value="TOTALES",
    ).font = Font(bold=True)

    hoja_cartera.cell(
        row=fila_total,
        column=8,
        value=float(total_credito),
    )

    hoja_cartera.cell(
        row=fila_total,
        column=9,
        value=float(total_abonado),
    )

    hoja_cartera.cell(
        row=fila_total,
        column=10,
        value=float(total_saldo),
    )

    for columna_moneda in (
        8,
        9,
        10,
    ):
        celda = hoja_cartera.cell(
            row=fila_total,
            column=columna_moneda,
        )

        celda.font = Font(bold=True)
        celda.number_format = formato_moneda

    anchos_cartera = {
        1: 24,
        2: 13,
        3: 30,
        4: 18,
        5: 18,
        6: 25,
        7: 20,
        8: 19,
        9: 18,
        10: 19,
        11: 18,
        12: 18,
        13: 42,
    }

    for numero_columna, ancho in anchos_cartera.items():
        hoja_cartera.column_dimensions[
            get_column_letter(numero_columna)
        ].width = ancho

    hoja_cartera.freeze_panes = "A2"

    hoja_cartera.auto_filter.ref = (
        f"A1:M{max(fila - 1, 1)}"
    )

    # ========================================================
    # HOJA 2: ABONOS
    # ========================================================

    encabezados_abonos = [
        "ID_VENTA",
        "ID_ABONO",
        "Número de venta",
        "Fecha de venta",
        "Cliente",
        "Fecha del abono",
        "Valor del abono",
        "Flujo de pago",
        "Cuenta",
        "Referencia",
        "Estado",
        "Observación",
    ]

    for columna, encabezado in enumerate(
        encabezados_abonos,
        start=1,
    ):
        celda = hoja_abonos.cell(
            row=1,
            column=columna,
            value=encabezado,
        )

        celda.fill = relleno_encabezado
        celda.font = fuente_encabezado
        celda.alignment = alineacion_encabezado

    abonos = Abono.objects.filter(
        venta_id__in=ids_ventas
    ).select_related(
        "venta__cliente",
        "flujo_pago",
        "cuenta_pago",
    ).order_by(
        "-fecha",
        "-id",
    )

    fila_abono = 2
    total_abonos_excel = Decimal("0.00")

    for abono in abonos.iterator():
        cuenta = (
            str(abono.cuenta_pago)
            if abono.cuenta_pago
            else ""
        )

        valores = [
            abono.venta_id,
            abono.id,
            abono.venta.numero_venta,
            abono.venta.fecha,
            abono.venta.cliente.nombre,
            abono.fecha,
            float(abono.valor),
            abono.flujo_pago.nombre,
            cuenta,
            abono.referencia or "",
            "Activo" if abono.activo else "Inactivo",
            abono.observacion or "",
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            celda = hoja_abonos.cell(
                row=fila_abono,
                column=columna,
                value=valor,
            )

            celda.alignment = Alignment(
                vertical="top",
            )

        hoja_abonos.cell(
            row=fila_abono,
            column=4,
        ).number_format = formato_fecha

        hoja_abonos.cell(
            row=fila_abono,
            column=6,
        ).number_format = formato_fecha

        hoja_abonos.cell(
            row=fila_abono,
            column=7,
        ).number_format = formato_moneda

        if abono.activo:
            total_abonos_excel += abono.valor

        fila_abono += 1

    hoja_abonos.cell(
        row=fila_abono + 1,
        column=6,
        value="TOTAL ABONOS ACTIVOS",
    ).font = Font(bold=True)

    hoja_abonos.cell(
        row=fila_abono + 1,
        column=7,
        value=float(total_abonos_excel),
    )

    hoja_abonos.cell(
        row=fila_abono + 1,
        column=7,
    ).font = Font(bold=True)

    hoja_abonos.cell(
        row=fila_abono + 1,
        column=7,
    ).number_format = formato_moneda

    anchos_abonos = {
        1: 13,
        2: 13,
        3: 24,
        4: 15,
        5: 30,
        6: 15,
        7: 18,
        8: 20,
        9: 30,
        10: 22,
        11: 15,
        12: 42,
    }

    for numero_columna, ancho in anchos_abonos.items():
        hoja_abonos.column_dimensions[
            get_column_letter(numero_columna)
        ].width = ancho

    hoja_abonos.column_dimensions["A"].hidden = True
    hoja_abonos.column_dimensions["B"].hidden = True

    hoja_abonos.freeze_panes = "A2"

    hoja_abonos.auto_filter.ref = (
        f"A1:L{max(fila_abono - 1, 1)}"
    )

    # ========================================================
    # HOJA 3: RESUMEN POR CLIENTE
    # ========================================================

    encabezados_clientes = [
        "Cliente",
        "Documento",
        "Teléfono",
        "Ventas a crédito",
        "Valor financiado",
        "Total abonado",
        "Saldo pendiente",
    ]

    for columna, encabezado in enumerate(
        encabezados_clientes,
        start=1,
    ):
        celda = hoja_clientes.cell(
            row=1,
            column=columna,
            value=encabezado,
        )

        celda.fill = relleno_encabezado
        celda.font = fuente_encabezado
        celda.alignment = alineacion_encabezado

    registros_clientes = sorted(
        resumen_clientes.values(),
        key=lambda registro: registro["saldo"],
        reverse=True,
    )

    fila_cliente = 2

    for registro in registros_clientes:
        valores = [
            registro["nombre"],
            registro["documento"],
            registro["telefono"],
            registro["cantidad"],
            float(registro["credito"]),
            float(registro["abonado"]),
            float(registro["saldo"]),
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            hoja_clientes.cell(
                row=fila_cliente,
                column=columna,
                value=valor,
            )

        for columna_moneda in (
            5,
            6,
            7,
        ):
            hoja_clientes.cell(
                row=fila_cliente,
                column=columna_moneda,
            ).number_format = formato_moneda

        fila_cliente += 1

    hoja_clientes.column_dimensions["A"].width = 32
    hoja_clientes.column_dimensions["B"].width = 20
    hoja_clientes.column_dimensions["C"].width = 19
    hoja_clientes.column_dimensions["D"].width = 20
    hoja_clientes.column_dimensions["E"].width = 20
    hoja_clientes.column_dimensions["F"].width = 18
    hoja_clientes.column_dimensions["G"].width = 20

    hoja_clientes.freeze_panes = "A2"

    # ========================================================
    # RESPUESTA
    # ========================================================

    archivo = BytesIO()
    libro.save(archivo)
    archivo.seek(0)

    fecha_archivo = timezone.localdate().strftime(
        "%Y-%m-%d"
    )

    respuesta = HttpResponse(
        archivo.getvalue(),
        content_type=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        ),
    )

    respuesta[
        "Content-Disposition"
    ] = (
        f'attachment; filename="'
        f'reporte_cartera_{fecha_archivo}.xlsx"'
    )

    return respuesta

def obtener_productos_vendidos_reporte(request):
    consulta = request.GET.get(
        "q",
        "",
    ).strip()

    producto_id = request.GET.get(
        "producto",
        "",
    ).strip()

    centro_costo_id = request.GET.get(
        "centro_costo",
        "",
    ).strip()

    vendedor_id = request.GET.get(
        "vendedor",
        "",
    ).strip()

    zona_id = request.GET.get(
        "zona",
        "",
    ).strip()

    tipo_venta = request.GET.get(
        "tipo_venta",
        "",
    ).strip()

    estado = request.GET.get(
        "estado",
        "activos",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    items = VentaItem.objects.select_related(
        "venta__cliente",
        "venta__vendedor",
        "venta__zona",
        "producto",
        "producto__centro_costo",
    ).all()

    if consulta:
        items = items.filter(
            Q(
                venta__numero_venta__icontains=consulta
            )
            | Q(
                venta__cliente__nombre__icontains=consulta
            )
            | Q(
                venta__vendedor__nombre__icontains=consulta
            )
            | Q(
                venta__zona__nombre__icontains=consulta
            )
            | Q(
                producto__nombre__icontains=consulta
            )
            | Q(
                producto__centro_costo__nombre__icontains=consulta
            )
        )

    if producto_id:
        items = items.filter(
            producto_id=producto_id
        )

    if centro_costo_id:
        items = items.filter(
            producto__centro_costo_id=centro_costo_id
        )

    if vendedor_id:
        items = items.filter(
            venta__vendedor_id=vendedor_id
        )

    if zona_id:
        items = items.filter(
            venta__zona_id=zona_id
        )

    if tipo_venta:
        items = items.filter(
            venta__tipo=tipo_venta
        )

    if fecha_inicio:
        items = items.filter(
            venta__fecha__gte=fecha_inicio
        )

    if fecha_fin:
        items = items.filter(
            venta__fecha__lte=fecha_fin
        )

    if estado == "activos":
        items = items.filter(
            venta__activo=True
        )

    elif estado == "inactivos":
        items = items.filter(
            venta__activo=False
        )

    return items.order_by(
        "-venta__fecha",
        "-venta_id",
        "id",
    )

@login_required
@permiso_requerido("gestion.view_ventaitem")
def reporte_productos_vendidos(request):
    items = obtener_productos_vendidos_reporte(
        request
    )

    consulta = request.GET.get(
        "q",
        "",
    ).strip()

    producto_id = request.GET.get(
        "producto",
        "",
    ).strip()

    centro_costo_id = request.GET.get(
        "centro_costo",
        "",
    ).strip()

    vendedor_id = request.GET.get(
        "vendedor",
        "",
    ).strip()

    zona_id = request.GET.get(
        "zona",
        "",
    ).strip()

    tipo_venta = request.GET.get(
        "tipo_venta",
        "",
    ).strip()

    estado = request.GET.get(
        "estado",
        "activos",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    campo_decimal = DecimalField(
        max_digits=14,
        decimal_places=2,
    )

    campo_cantidad = DecimalField(
        max_digits=14,
        decimal_places=3,
    )

    cero_decimal = Value(
        Decimal("0.00"),
        output_field=campo_decimal,
    )

    cero_cantidad = Value(
        Decimal("0.000"),
        output_field=campo_cantidad,
    )

    resumen = items.aggregate(
        cantidad_vendida=Coalesce(
            Sum("cantidad"),
            cero_cantidad,
            output_field=campo_cantidad,
        ),
        total_vendido=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        ),
        precio_promedio=Coalesce(
            Avg("precio_unitario"),
            cero_decimal,
            output_field=campo_decimal,
        ),
        cantidad_items=Count("id"),
        cantidad_ventas=Count(
            "venta_id",
            distinct=True,
        ),
        cantidad_productos=Count(
            "producto_id",
            distinct=True,
        ),
    )

    resumen_productos = (
        items
        .values(
            "producto__id",
            "producto__nombre",
            "producto__centro_costo__nombre",
            "producto__centro_costo__color",
        )
        .annotate(
            cantidad=Coalesce(
                Sum("cantidad"),
                cero_cantidad,
                output_field=campo_cantidad,
            ),
            total=Coalesce(
                Sum("valor_total"),
                cero_decimal,
                output_field=campo_decimal,
            ),
            precio_promedio=Coalesce(
                Avg("precio_unitario"),
                cero_decimal,
                output_field=campo_decimal,
            ),
            ventas=Count(
                "venta_id",
                distinct=True,
            ),
        )
        .order_by("-total")
    )

    resumen_centros = (
        items
        .values(
            "producto__centro_costo__id",
            "producto__centro_costo__nombre",
            "producto__centro_costo__color",
        )
        .annotate(
            cantidad=Coalesce(
                Sum("cantidad"),
                cero_cantidad,
                output_field=campo_cantidad,
            ),
            total=Coalesce(
                Sum("valor_total"),
                cero_decimal,
                output_field=campo_decimal,
            ),
            productos=Count(
                "producto_id",
                distinct=True,
            ),
        )
        .order_by("-total")
    )

    resumen_vendedores = (
        items
        .values(
            "venta__vendedor__id",
            "venta__vendedor__nombre",
        )
        .annotate(
            cantidad=Coalesce(
                Sum("cantidad"),
                cero_cantidad,
                output_field=campo_cantidad,
            ),
            total=Coalesce(
                Sum("valor_total"),
                cero_decimal,
                output_field=campo_decimal,
            ),
            ventas=Count(
                "venta_id",
                distinct=True,
            ),
        )
        .order_by("-total")[:10]
    )

    paginador = Paginator(
        items,
        25,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    productos = Producto.objects.filter(
        activo=True
    ).select_related(
        "centro_costo"
    ).order_by("nombre")

    centros_costo = CentroCosto.objects.filter(
        activo=True
    ).order_by(
        "prioridad",
        "nombre",
    )

    vendedores = Vendedor.objects.filter(
        activo=True
    ).order_by("nombre")

    zonas = Zona.objects.filter(
        activo=True
    ).order_by("nombre")

    contexto = {
        "titulo": "Reporte de productos vendidos",
        "seccion_activa": "reportes",

        "pagina": pagina,
        "consulta": consulta,
        "producto_id": producto_id,
        "centro_costo_id": centro_costo_id,
        "vendedor_id": vendedor_id,
        "zona_id": zona_id,
        "tipo_venta": tipo_venta,
        "estado": estado,
        "fecha_inicio": fecha_inicio,
        "fecha_fin": fecha_fin,

        "productos": productos,
        "centros_costo": centros_costo,
        "vendedores": vendedores,
        "zonas": zonas,
        "tipos_venta": Venta.TipoVenta.choices,

        "cantidad_vendida": resumen[
            "cantidad_vendida"
        ],
        "total_vendido": resumen[
            "total_vendido"
        ],
        "precio_promedio": resumen[
            "precio_promedio"
        ],
        "cantidad_items": resumen[
            "cantidad_items"
        ],
        "cantidad_ventas": resumen[
            "cantidad_ventas"
        ],
        "cantidad_productos": resumen[
            "cantidad_productos"
        ],

        "resumen_productos": resumen_productos[:10],
        "resumen_centros": resumen_centros,
        "resumen_vendedores": resumen_vendedores,
    }

    return render(
        request,
        "gestion/reportes/productos_vendidos.html",
        contexto,
    )

@login_required
@permiso_requerido("gestion.view_ventaitem")
def reporte_productos_vendidos_excel(request):
    items = obtener_productos_vendidos_reporte(
        request
    )

    libro = Workbook()

    hoja_detalle = libro.active
    hoja_detalle.title = "Detalle de ventas"

    hoja_productos = libro.create_sheet(
        title="Resumen por producto",
    )

    hoja_centros = libro.create_sheet(
        title="Resumen por centro",
    )

    hoja_vendedores = libro.create_sheet(
        title="Resumen por vendedor",
    )

    relleno_encabezado = PatternFill(
        fill_type="solid",
        fgColor="F2C94C",
    )

    fuente_encabezado = Font(
        bold=True,
        color="3B2C00",
    )

    alineacion_encabezado = Alignment(
        horizontal="center",
        vertical="center",
    )

    formato_moneda = '$ #,##0.00'
    formato_cantidad = '#,##0.000'
    formato_fecha = "dd/mm/yyyy"

    def aplicar_encabezados(
        hoja,
        encabezados,
    ):
        for columna, encabezado in enumerate(
            encabezados,
            start=1,
        ):
            celda = hoja.cell(
                row=1,
                column=columna,
                value=encabezado,
            )

            celda.fill = relleno_encabezado
            celda.font = fuente_encabezado
            celda.alignment = alineacion_encabezado

    # ========================================================
    # HOJA 1: DETALLE
    # ========================================================

    encabezados_detalle = [
        "Número de venta",
        "Fecha",
        "Cliente",
        "Vendedor",
        "Zona",
        "Tipo de venta",
        "Producto",
        "Centro de costo",
        "Cantidad",
        "Precio unitario",
        "Valor total",
        "Estado",
    ]

    aplicar_encabezados(
        hoja_detalle,
        encabezados_detalle,
    )

    fila = 2
    total_cantidad = Decimal("0.000")
    total_valor = Decimal("0.00")

    for item in items.iterator():
        valores = [
            item.venta.numero_venta,
            item.venta.fecha,
            item.venta.cliente.nombre,
            item.venta.vendedor.nombre,
            item.venta.zona.nombre,
            item.venta.get_tipo_display(),
            item.producto.nombre,
            item.producto.centro_costo.nombre,
            float(item.cantidad),
            float(item.precio_unitario),
            float(item.valor_total),
            (
                "Activa"
                if item.venta.activo
                else "Inactiva"
            ),
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            hoja_detalle.cell(
                row=fila,
                column=columna,
                value=valor,
            ).alignment = Alignment(
                vertical="top"
            )

        hoja_detalle.cell(
            row=fila,
            column=2,
        ).number_format = formato_fecha

        hoja_detalle.cell(
            row=fila,
            column=9,
        ).number_format = formato_cantidad

        hoja_detalle.cell(
            row=fila,
            column=10,
        ).number_format = formato_moneda

        hoja_detalle.cell(
            row=fila,
            column=11,
        ).number_format = formato_moneda

        total_cantidad += item.cantidad
        total_valor += item.valor_total
        fila += 1

    fila_total = fila + 1

    hoja_detalle.cell(
        row=fila_total,
        column=8,
        value="TOTALES",
    ).font = Font(bold=True)

    hoja_detalle.cell(
        row=fila_total,
        column=9,
        value=float(total_cantidad),
    ).number_format = formato_cantidad

    hoja_detalle.cell(
        row=fila_total,
        column=11,
        value=float(total_valor),
    ).number_format = formato_moneda

    hoja_detalle.cell(
        row=fila_total,
        column=9,
    ).font = Font(bold=True)

    hoja_detalle.cell(
        row=fila_total,
        column=11,
    ).font = Font(bold=True)

    anchos_detalle = {
        1: 24,
        2: 13,
        3: 30,
        4: 25,
        5: 20,
        6: 16,
        7: 30,
        8: 25,
        9: 15,
        10: 18,
        11: 18,
        12: 15,
    }

    for numero_columna, ancho in anchos_detalle.items():
        hoja_detalle.column_dimensions[
            get_column_letter(numero_columna)
        ].width = ancho

    hoja_detalle.freeze_panes = "A2"

    hoja_detalle.auto_filter.ref = (
        f"A1:L{max(fila - 1, 1)}"
    )

    # ========================================================
    # CONSULTAS DE RESUMEN
    # ========================================================

    campo_decimal = DecimalField(
        max_digits=14,
        decimal_places=2,
    )

    campo_cantidad = DecimalField(
        max_digits=14,
        decimal_places=3,
    )

    cero_decimal = Value(
        Decimal("0.00"),
        output_field=campo_decimal,
    )

    cero_cantidad = Value(
        Decimal("0.000"),
        output_field=campo_cantidad,
    )

    resumen_productos = (
        items
        .values(
            "producto__nombre",
            "producto__centro_costo__nombre",
        )
        .annotate(
            cantidad=Coalesce(
                Sum("cantidad"),
                cero_cantidad,
                output_field=campo_cantidad,
            ),
            precio_promedio=Coalesce(
                Avg("precio_unitario"),
                cero_decimal,
                output_field=campo_decimal,
            ),
            total=Coalesce(
                Sum("valor_total"),
                cero_decimal,
                output_field=campo_decimal,
            ),
            ventas=Count(
                "venta_id",
                distinct=True,
            ),
        )
        .order_by("-total")
    )

    resumen_centros = (
        items
        .values(
            "producto__centro_costo__nombre",
        )
        .annotate(
            productos=Count(
                "producto_id",
                distinct=True,
            ),
            cantidad=Coalesce(
                Sum("cantidad"),
                cero_cantidad,
                output_field=campo_cantidad,
            ),
            total=Coalesce(
                Sum("valor_total"),
                cero_decimal,
                output_field=campo_decimal,
            ),
        )
        .order_by("-total")
    )

    resumen_vendedores = (
        items
        .values(
            "venta__vendedor__nombre",
        )
        .annotate(
            ventas=Count(
                "venta_id",
                distinct=True,
            ),
            cantidad=Coalesce(
                Sum("cantidad"),
                cero_cantidad,
                output_field=campo_cantidad,
            ),
            total=Coalesce(
                Sum("valor_total"),
                cero_decimal,
                output_field=campo_decimal,
            ),
        )
        .order_by("-total")
    )

    # ========================================================
    # HOJA 2: PRODUCTOS
    # ========================================================

    aplicar_encabezados(
        hoja_productos,
        [
            "Producto",
            "Centro de costo",
            "Ventas",
            "Cantidad vendida",
            "Precio promedio",
            "Valor total",
        ],
    )

    fila_producto = 2

    for registro in resumen_productos:
        valores = [
            registro["producto__nombre"],
            registro[
                "producto__centro_costo__nombre"
            ],
            registro["ventas"],
            float(registro["cantidad"]),
            float(registro["precio_promedio"]),
            float(registro["total"]),
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            hoja_productos.cell(
                row=fila_producto,
                column=columna,
                value=valor,
            )

        hoja_productos.cell(
            row=fila_producto,
            column=4,
        ).number_format = formato_cantidad

        hoja_productos.cell(
            row=fila_producto,
            column=5,
        ).number_format = formato_moneda

        hoja_productos.cell(
            row=fila_producto,
            column=6,
        ).number_format = formato_moneda

        fila_producto += 1

    hoja_productos.column_dimensions["A"].width = 32
    hoja_productos.column_dimensions["B"].width = 28
    hoja_productos.column_dimensions["C"].width = 14
    hoja_productos.column_dimensions["D"].width = 20
    hoja_productos.column_dimensions["E"].width = 20
    hoja_productos.column_dimensions["F"].width = 20
    hoja_productos.freeze_panes = "A2"

    # ========================================================
    # HOJA 3: CENTROS DE COSTO
    # ========================================================

    aplicar_encabezados(
        hoja_centros,
        [
            "Centro de costo",
            "Productos",
            "Cantidad vendida",
            "Valor total",
        ],
    )

    fila_centro = 2

    for registro in resumen_centros:
        valores = [
            registro[
                "producto__centro_costo__nombre"
            ],
            registro["productos"],
            float(registro["cantidad"]),
            float(registro["total"]),
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            hoja_centros.cell(
                row=fila_centro,
                column=columna,
                value=valor,
            )

        hoja_centros.cell(
            row=fila_centro,
            column=3,
        ).number_format = formato_cantidad

        hoja_centros.cell(
            row=fila_centro,
            column=4,
        ).number_format = formato_moneda

        fila_centro += 1

    hoja_centros.column_dimensions["A"].width = 32
    hoja_centros.column_dimensions["B"].width = 16
    hoja_centros.column_dimensions["C"].width = 22
    hoja_centros.column_dimensions["D"].width = 20
    hoja_centros.freeze_panes = "A2"

    # ========================================================
    # HOJA 4: VENDEDORES
    # ========================================================

    aplicar_encabezados(
        hoja_vendedores,
        [
            "Vendedor",
            "Ventas",
            "Cantidad vendida",
            "Valor total",
        ],
    )

    fila_vendedor = 2

    for registro in resumen_vendedores:
        valores = [
            registro["venta__vendedor__nombre"],
            registro["ventas"],
            float(registro["cantidad"]),
            float(registro["total"]),
        ]

        for columna, valor in enumerate(
            valores,
            start=1,
        ):
            hoja_vendedores.cell(
                row=fila_vendedor,
                column=columna,
                value=valor,
            )

        hoja_vendedores.cell(
            row=fila_vendedor,
            column=3,
        ).number_format = formato_cantidad

        hoja_vendedores.cell(
            row=fila_vendedor,
            column=4,
        ).number_format = formato_moneda

        fila_vendedor += 1

    hoja_vendedores.column_dimensions["A"].width = 32
    hoja_vendedores.column_dimensions["B"].width = 16
    hoja_vendedores.column_dimensions["C"].width = 22
    hoja_vendedores.column_dimensions["D"].width = 20
    hoja_vendedores.freeze_panes = "A2"

    archivo = BytesIO()
    libro.save(archivo)
    archivo.seek(0)

    fecha_archivo = timezone.localdate().strftime(
        "%Y-%m-%d"
    )

    respuesta = HttpResponse(
        archivo.getvalue(),
        content_type=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        ),
    )

    respuesta[
        "Content-Disposition"
    ] = (
        f'attachment; filename="'
        f'productos_vendidos_{fecha_archivo}.xlsx"'
    )

    return respuesta

@login_required
@alguno_de_los_permisos(
    PERMISOS_REPORTES
)
def reportes_inicio(request):
    hoy = timezone.localdate()
    inicio_mes = hoy.replace(day=1)

    campo_decimal = DecimalField(
        max_digits=14,
        decimal_places=2,
    )

    cero_decimal = Value(
        Decimal("0.00"),
        output_field=campo_decimal,
    )

    # ========================================================
    # VENTAS DEL MES
    # ========================================================

    resumen_ventas = Venta.objects.filter(
        activo=True,
        fecha__gte=inicio_mes,
        fecha__lte=hoy,
    ).aggregate(
        cantidad=Count("id"),
        total=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        ),
    )

    # ========================================================
    # COMPRAS DEL MES
    # ========================================================

    resumen_compras = Compra.objects.filter(
        activo=True,
        fecha__gte=inicio_mes,
        fecha__lte=hoy,
    ).aggregate(
        cantidad=Count("id"),
        total=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        ),
    )

    # ========================================================
    # CAJA DEL MES
    # ========================================================

    movimientos_mes = MovimientoCaja.objects.filter(
        activo=True,
        fecha__gte=inicio_mes,
        fecha__lte=hoy,
    )

    resumen_caja = movimientos_mes.aggregate(
        ingresos=Coalesce(
            Sum(
                "valor",
                filter=Q(
                    tipo=(
                        MovimientoCaja
                        .TipoMovimiento
                        .INGRESO
                    )
                ),
            ),
            cero_decimal,
            output_field=campo_decimal,
        ),
        egresos=Coalesce(
            Sum(
                "valor",
                filter=Q(
                    tipo=(
                        MovimientoCaja
                        .TipoMovimiento
                        .EGRESO
                    )
                ),
            ),
            cero_decimal,
            output_field=campo_decimal,
        ),
    )

    saldo_caja_mes = (
        resumen_caja["ingresos"]
        - resumen_caja["egresos"]
    )

    # ========================================================
    # CARTERA GENERAL
    # ========================================================

    ventas_credito = Venta.objects.filter(
        activo=True,
        tipo=Venta.TipoVenta.CREDITO,
    ).annotate(
        abonado_centro_reportes=Coalesce(
            Sum(
                "abonos__valor",
                filter=Q(
                    abonos__activo=True
                ),
            ),
            cero_decimal,
            output_field=campo_decimal,
        )
    )

    cartera_pendiente = Decimal("0.00")
    cuentas_pendientes = 0

    for venta in ventas_credito:
        saldo = max(
            venta.valor_total
            - venta.abonado_centro_reportes,
            Decimal("0.00"),
        )

        if saldo > Decimal("0.00"):
            cartera_pendiente += saldo
            cuentas_pendientes += 1

    # ========================================================
    # PRODUCTOS VENDIDOS DEL MES
    # ========================================================

    resumen_productos = VentaItem.objects.filter(
        venta__activo=True,
        venta__fecha__gte=inicio_mes,
        venta__fecha__lte=hoy,
    ).aggregate(
        productos_diferentes=Count(
            "producto_id",
            distinct=True,
        ),
        unidades_vendidas=Coalesce(
            Sum("cantidad"),
            Value(
                Decimal("0.000"),
                output_field=DecimalField(
                    max_digits=14,
                    decimal_places=3,
                ),
            ),
            output_field=DecimalField(
                max_digits=14,
                decimal_places=3,
            ),
        ),
        valor_total_vendido=Coalesce(
            Sum("valor_total"),
            cero_decimal,
            output_field=campo_decimal,
        ),
    )

    contexto = {
        "titulo": "Centro de reportes",
        "seccion_activa": "reportes",
        "hoy": hoy,
        "inicio_mes": inicio_mes,

        "ventas_mes": resumen_ventas["total"],
        "cantidad_ventas_mes": resumen_ventas["cantidad"],

        "compras_mes": resumen_compras["total"],
        "cantidad_compras_mes": resumen_compras["cantidad"],

        "ingresos_mes": resumen_caja["ingresos"],
        "egresos_mes": resumen_caja["egresos"],
        "saldo_caja_mes": saldo_caja_mes,

        "cartera_pendiente": cartera_pendiente,
        "cuentas_pendientes": cuentas_pendientes,

        "productos_diferentes": resumen_productos["productos_diferentes"],
        "unidades_vendidas": resumen_productos["unidades_vendidas"],
        "valor_productos_vendidos": resumen_productos["valor_total_vendido"],
    }

    return render(
        request,
        "gestion/reportes/inicio.html",
        contexto,
    )

# ============================================================
# USUARIOS
# ============================================================


@login_required
@solo_administrador
def usuarios_lista(request):
    consulta = request.GET.get(
        "q",
        "",
    ).strip()

    rol_id = request.GET.get(
        "rol",
        "",
    ).strip()

    estado = request.GET.get(
        "estado",
        "activos",
    ).strip()

    usuarios = User.objects.prefetch_related(
        "groups"
    ).all()

    if consulta:
        usuarios = usuarios.filter(
            Q(username__icontains=consulta)
            | Q(first_name__icontains=consulta)
            | Q(last_name__icontains=consulta)
            | Q(email__icontains=consulta)
        )

    if rol_id:
        usuarios = usuarios.filter(
            groups__id=rol_id
        )

    if estado == "activos":
        usuarios = usuarios.filter(
            is_active=True
        )

    elif estado == "inactivos":
        usuarios = usuarios.filter(
            is_active=False
        )

    usuarios = usuarios.distinct().order_by(
        "first_name",
        "last_name",
        "username",
    )

    paginador = Paginator(
        usuarios,
        20,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    roles = Group.objects.order_by(
        "name"
    )

    return render(
        request,
        "gestion/usuarios/lista.html",
        {
            "titulo": "Usuarios",
            "seccion_activa": "usuarios",
            "pagina": pagina,
            "consulta": consulta,
            "rol_id": rol_id,
            "estado": estado,
            "roles": roles,
            "total_usuarios": usuarios.count(),
        },
    )


@login_required
@solo_administrador
def usuario_crear(request):
    if request.method == "POST":
        formulario = UsuarioCrearForm(
            request.POST
        )

        if formulario.is_valid():
            usuario = formulario.save()

            messages.success(
                request,
                (
                    f"El usuario {usuario.username} "
                    "fue creado correctamente."
                ),
            )

            return redirect(
                "gestion:usuarios_lista"
            )

    else:
        formulario = UsuarioCrearForm()

    return render(
        request,
        "gestion/usuarios/formulario.html",
        {
            "titulo": "Nuevo usuario",
            "seccion_activa": "usuarios",
            "formulario": formulario,
            "es_edicion": False,
        },
    )


@login_required
@solo_administrador
def usuario_editar(
    request,
    usuario_id,
):
    usuario = get_object_or_404(
        User,
        pk=usuario_id,
    )

    if request.method == "POST":
        formulario = UsuarioEditarForm(
            request.POST,
            instance=usuario,
        )

        if formulario.is_valid():
            usuario = formulario.save()

            messages.success(
                request,
                (
                    f"El usuario {usuario.username} "
                    "fue actualizado correctamente."
                ),
            )

            return redirect(
                "gestion:usuarios_lista"
            )

    else:
        formulario = UsuarioEditarForm(
            instance=usuario
        )

    return render(
        request,
        "gestion/usuarios/formulario.html",
        {
            "titulo": "Editar usuario",
            "seccion_activa": "usuarios",
            "formulario": formulario,
            "usuario_editado": usuario,
            "es_edicion": True,
        },
    )


@login_required
@solo_administrador
def usuario_cambiar_password(
    request,
    usuario_id,
):
    usuario = get_object_or_404(
        User,
        pk=usuario_id,
    )

    if request.method == "POST":
        formulario = UsuarioCambiarPasswordForm(
            usuario,
            request.POST,
        )

        if formulario.is_valid():
            formulario.save()

            messages.success(
                request,
                (
                    f"La contraseña de {usuario.username} "
                    "fue actualizada correctamente."
                ),
            )

            return redirect(
                "gestion:usuarios_lista"
            )

    else:
        formulario = UsuarioCambiarPasswordForm(
            usuario
        )

    return render(
        request,
        "gestion/usuarios/cambiar_password.html",
        {
            "titulo": "Cambiar contraseña",
            "seccion_activa": "usuarios",
            "formulario": formulario,
            "usuario_editado": usuario,
        },
    )


@login_required
@solo_administrador
@require_POST
def usuario_cambiar_estado(
    request,
    usuario_id,
):
    usuario = get_object_or_404(
        User,
        pk=usuario_id,
    )

    if usuario.pk == request.user.pk:
        messages.warning(
            request,
            "No puedes inactivar tu propio usuario.",
        )

        return redirect(
            "gestion:usuarios_lista"
        )

    if usuario.is_superuser:
        messages.warning(
            request,
            "No puedes inactivar un superusuario desde esta pantalla.",
        )

        return redirect(
            "gestion:usuarios_lista"
        )

    usuario.is_active = not usuario.is_active

    usuario.save(
        update_fields=[
            "is_active",
        ]
    )

    nuevo_estado = (
        "activado"
        if usuario.is_active
        else "inactivado"
    )

    messages.success(
        request,
        f"El usuario fue {nuevo_estado}.",
    )

    return redirect(
        "gestion:usuarios_lista"
    )

@login_required
def acceso_denegado(request):
    return render(
        request,
        "gestion/acceso_denegado.html",
        {
            "titulo": "Acceso denegado",
            "seccion_activa": "",
        },
        status=403,
    )

# ============================================================
# AUDITORÍA
# ============================================================


@login_required
@solo_administrador
def auditoria_lista(request):
    consulta = request.GET.get(
        "q",
        "",
    ).strip()

    usuario_id = request.GET.get(
        "usuario",
        "",
    ).strip()

    modulo = request.GET.get(
        "modulo",
        "",
    ).strip()

    tipo_accion = request.GET.get(
        "tipo_accion",
        "",
    ).strip()

    resultado = request.GET.get(
        "resultado",
        "",
    ).strip()

    fecha_inicio = request.GET.get(
        "fecha_inicio",
        "",
    ).strip()

    fecha_fin = request.GET.get(
        "fecha_fin",
        "",
    ).strip()

    registros = (
        RegistroActividad.objects
        .select_related("usuario")
        .all()
    )

    if consulta:
        registros = registros.filter(
            Q(usuario__username__icontains=consulta)
            | Q(
                usuario__first_name__icontains=consulta
            )
            | Q(
                usuario__last_name__icontains=consulta
            )
            | Q(ruta__icontains=consulta)
            | Q(nombre_ruta__icontains=consulta)
            | Q(descripcion__icontains=consulta)
            | Q(direccion_ip__icontains=consulta)
        )

    if usuario_id:
        registros = registros.filter(
            usuario_id=usuario_id
        )

    if modulo:
        registros = registros.filter(
            modulo=modulo
        )

    if tipo_accion:
        registros = registros.filter(
            tipo_accion=tipo_accion
        )

    if resultado == "exitosos":
        registros = registros.filter(
            exitoso=True
        )

    elif resultado == "fallidos":
        registros = registros.filter(
            exitoso=False
        )

    if fecha_inicio:
        registros = registros.filter(
            fecha_hora__date__gte=fecha_inicio
        )

    if fecha_fin:
        registros = registros.filter(
            fecha_hora__date__lte=fecha_fin
        )

    total_registros = registros.count()
    operaciones_exitosas = registros.filter(
        exitoso=True
    ).count()

    operaciones_fallidas = registros.filter(
        exitoso=False
    ).count()

    usuarios_activos = registros.values(
        "usuario_id"
    ).exclude(
        usuario_id=None
    ).distinct().count()

    paginador = Paginator(
        registros,
        30,
    )

    pagina = paginador.get_page(
        request.GET.get("page")
    )

    usuarios = User.objects.filter(
        is_active=True
    ).order_by(
        "first_name",
        "last_name",
        "username",
    )

    modulos = (
        RegistroActividad.objects
        .exclude(modulo="")
        .values_list(
            "modulo",
            flat=True,
        )
        .distinct()
        .order_by("modulo")
    )

    contexto = {
        "titulo": "Auditoría",
        "seccion_activa": "auditoria",
        "pagina": pagina,

        "consulta": consulta,
        "usuario_id": usuario_id,
        "modulo": modulo,
        "tipo_accion": tipo_accion,
        "resultado": resultado,
        "fecha_inicio": fecha_inicio,
        "fecha_fin": fecha_fin,

        "usuarios": usuarios,
        "modulos": modulos,
        "tipos_accion": (
            RegistroActividad
            .TipoAccion
            .choices
        ),

        "total_registros": total_registros,
        "operaciones_exitosas": (
            operaciones_exitosas
        ),
        "operaciones_fallidas": (
            operaciones_fallidas
        ),
        "usuarios_activos": usuarios_activos,
    }

    return render(
        request,
        "gestion/auditoria/lista.html",
        contexto,
    )

# ============================================================
# MI PERFIL
# ============================================================


@login_required
def mi_perfil(request):
    usuario = request.user
    grupo = usuario.groups.first()

    return render(
        request,
        "gestion/perfil/detalle.html",
        {
            "titulo": "Mi perfil",
            "seccion_activa": "mi_perfil",
            "usuario_perfil": usuario,
            "rol_usuario": (
                grupo.name
                if grupo
                else (
                    "Administrador"
                    if usuario.is_superuser
                    else "Sin rol"
                )
            ),
        },
    )


@login_required
def mi_perfil_editar(request):
    usuario = request.user

    if request.method == "POST":
        formulario = MiPerfilForm(
            request.POST,
            instance=usuario,
        )

        if formulario.is_valid():
            formulario.save()

            messages.success(
                request,
                "Tus datos personales fueron actualizados.",
            )

            return redirect(
                "gestion:mi_perfil"
            )

    else:
        formulario = MiPerfilForm(
            instance=usuario
        )

    return render(
        request,
        "gestion/perfil/formulario.html",
        {
            "titulo": "Editar mi perfil",
            "seccion_activa": "mi_perfil",
            "formulario": formulario,
        },
    )


@login_required
def mi_perfil_cambiar_password(request):
    if request.method == "POST":
        formulario = MiPasswordChangeForm(
            request.user,
            request.POST,
        )

        if formulario.is_valid():
            usuario = formulario.save()

            update_session_auth_hash(
                request,
                usuario,
            )

            messages.success(
                request,
                "Tu contraseña fue actualizada correctamente.",
            )

            return redirect(
                "gestion:mi_perfil"
            )

    else:
        formulario = MiPasswordChangeForm(
            request.user
        )

    return render(
        request,
        "gestion/perfil/cambiar_password.html",
        {
            "titulo": "Cambiar mi contraseña",
            "seccion_activa": "mi_perfil",
            "formulario": formulario,
        },
    )

# ============================================================
# IMPORTACIÓN CORRECTIVA DE COMPRAS
# ============================================================


COLUMNAS_DETALLE_COMPRA = {
    "ID_COMPRA",
    "ID_ITEM",
    "Número de compra",
    "Unidad",
    "Cantidad",
    "Precio unitario",
    "Observación",
}

# ============================================================
# IMPORTACIÓN CORRECTIVA DE ABONOS
# ============================================================

COLUMNAS_ABONOS_CORRECCION = {
    "ID_VENTA",
    "ID_ABONO",
    "Número de venta",
    "Fecha del abono",
    "Valor del abono",
    "Referencia",
    "Observación",
}


def convertir_fecha_excel(
    valor,
    fila,
):
    if valor is None or valor == "":
        raise ValueError(
            f"Fila {fila}: la fecha del abono está vacía."
        )

    if isinstance(valor, datetime):
        return valor.date()

    if isinstance(valor, date):
        return valor

    texto = str(valor).strip()

    formatos = (
        "%d/%m/%Y",
        "%Y-%m-%d",
        "%d-%m-%Y",
        "%d.%m.%Y",
    )

    for formato in formatos:
        try:
            return datetime.strptime(
                texto,
                formato,
            ).date()

        except ValueError:
            continue

    raise ValueError(
        f"Fila {fila}: la fecha '{texto}' no es válida. "
        "Usa el formato día/mes/año."
    )


def cargar_correcciones_abonos(archivo):
    try:
        libro = load_workbook(
            archivo,
            data_only=True,
            read_only=True,
        )

    except (
        InvalidFileException,
        OSError,
        ValueError,
        KeyError,
    ) as error:
        raise ValueError(
            "El archivo no es un Excel XLSX válido."
        ) from error

    if "Abonos" not in libro.sheetnames:
        libro.close()

        raise ValueError(
            'El archivo debe contener la hoja "Abonos".'
        )

    hoja = libro["Abonos"]
    encabezados = obtener_encabezados_hoja(hoja)

    faltantes = (
        COLUMNAS_ABONOS_CORRECCION
        - set(encabezados)
    )

    if faltantes:
        libro.close()

        raise ValueError(
            "Faltan columnas obligatorias: "
            + ", ".join(sorted(faltantes))
            + "."
        )

    correcciones = []
    errores = []
    ids_procesados = set()

    for numero_fila in range(
        2,
        hoja.max_row + 1,
    ):
        id_abono = valor_celda(
            hoja,
            numero_fila,
            encabezados,
            "ID_ABONO",
        )

        id_venta = valor_celda(
            hoja,
            numero_fila,
            encabezados,
            "ID_VENTA",
        )

        if id_abono in (None, ""):
            continue

        try:
            id_abono = int(id_abono)
            id_venta = int(id_venta)

        except (TypeError, ValueError):
            errores.append(
                {
                    "fila": numero_fila,
                    "mensaje": (
                        "Los identificadores del abono "
                        "o de la venta no son válidos."
                    ),
                }
            )

            continue

        if id_abono in ids_procesados:
            errores.append(
                {
                    "fila": numero_fila,
                    "mensaje": (
                        f"El ID_ABONO {id_abono} "
                        "está repetido en el archivo."
                    ),
                }
            )

            continue

        ids_procesados.add(id_abono)

        try:
            abono = (
                Abono.objects
                .select_related(
                    "venta__cliente",
                    "flujo_pago",
                    "cuenta_pago",
                )
                .get(
                    pk=id_abono,
                    venta_id=id_venta,
                )
            )

        except Abono.DoesNotExist:
            errores.append(
                {
                    "fila": numero_fila,
                    "mensaje": (
                        "No existe un abono que coincida "
                        f"con ID_ABONO {id_abono} e "
                        f"ID_VENTA {id_venta}."
                    ),
                }
            )

            continue

        try:
            fecha_nueva = convertir_fecha_excel(
                valor_celda(
                    hoja,
                    numero_fila,
                    encabezados,
                    "Fecha del abono",
                ),
                numero_fila,
            )

            valor_nuevo = convertir_decimal_excel(
                valor_celda(
                    hoja,
                    numero_fila,
                    encabezados,
                    "Valor del abono",
                ),
                "Valor del abono",
                numero_fila,
                2,
            )

        except ValueError as error:
            errores.append(
                {
                    "fila": numero_fila,
                    "mensaje": str(error),
                }
            )

            continue

        if valor_nuevo <= Decimal("0.00"):
            errores.append(
                {
                    "fila": numero_fila,
                    "mensaje": (
                        "El valor del abono debe ser "
                        "mayor que cero."
                    ),
                }
            )

            continue

        referencia_nueva = texto_excel(
            valor_celda(
                hoja,
                numero_fila,
                encabezados,
                "Referencia",
            )
        )[:150]

        observacion_nueva = texto_excel(
            valor_celda(
                hoja,
                numero_fila,
                encabezados,
                "Observación",
            )
        )

        cambios = []

        if fecha_nueva != abono.fecha:
            cambios.append(
                {
                    "campo": "Fecha",
                    "anterior": (
                        abono.fecha.strftime("%d/%m/%Y")
                    ),
                    "nuevo": (
                        fecha_nueva.strftime("%d/%m/%Y")
                    ),
                }
            )

        if valor_nuevo != abono.valor:
            cambios.append(
                {
                    "campo": "Valor",
                    "anterior": str(abono.valor),
                    "nuevo": str(valor_nuevo),
                }
            )

        if referencia_nueva != (
            abono.referencia or ""
        ):
            cambios.append(
                {
                    "campo": "Referencia",
                    "anterior": (
                        abono.referencia or ""
                    ),
                    "nuevo": referencia_nueva,
                }
            )

        if observacion_nueva != (
            abono.observacion or ""
        ):
            cambios.append(
                {
                    "campo": "Observación",
                    "anterior": (
                        abono.observacion or ""
                    ),
                    "nuevo": observacion_nueva,
                }
            )

        if not cambios:
            continue

        correcciones.append(
            {
                "fila": numero_fila,
                "abono_id": abono.id,
                "venta_id": abono.venta_id,
                "numero_venta": (
                    abono.venta.numero_venta
                ),
                "cliente": (
                    abono.venta.cliente.nombre
                ),
                "fecha": fecha_nueva.isoformat(),
                "valor": str(valor_nuevo),
                "referencia": referencia_nueva,
                "observacion": observacion_nueva,
                "activo": abono.activo,
                "valor_anterior": str(
                    abono.valor
                ),
                "cambios": cambios,
            }
        )

    libro.close()

    validar_saldos_correcciones_abonos(
        correcciones,
        errores,
    )

    return correcciones, errores


def validar_saldos_correcciones_abonos(
    correcciones,
    errores,
):
    if not correcciones:
        return

    correcciones_por_id = {
        correccion["abono_id"]: correccion
        for correccion in correcciones
    }

    ventas_ids = {
        correccion["venta_id"]
        for correccion in correcciones
        if correccion["activo"]
    }

    ventas = (
        Venta.objects
        .filter(id__in=ventas_ids)
        .prefetch_related("abonos")
    )

    ventas_invalidas = set()

    for venta in ventas:
        total_propuesto = Decimal("0.00")
        filas_venta = []

        for abono in venta.abonos.filter(
            activo=True
        ):
            correccion = correcciones_por_id.get(
                abono.id
            )

            if correccion:
                total_propuesto += Decimal(
                    correccion["valor"]
                )

                filas_venta.append(
                    correccion["fila"]
                )

            else:
                total_propuesto += abono.valor

        if total_propuesto > venta.valor_total:
            exceso = (
                total_propuesto
                - venta.valor_total
            )

            errores.append(
                {
                    "fila": ", ".join(
                        str(fila)
                        for fila in filas_venta
                    ),
                    "mensaje": (
                        f"La suma propuesta de abonos para "
                        f"{venta.numero_venta} es "
                        f"${total_propuesto:,.2f} y supera "
                        f"el valor de la venta en "
                        f"${exceso:,.2f}."
                    ),
                }
            )

            ventas_invalidas.add(venta.id)

    if ventas_invalidas:
        correcciones[:] = [
            correccion
            for correccion in correcciones
            if correccion["venta_id"]
            not in ventas_invalidas
        ]


@login_required
@permiso_requerido("gestion.change_abono")
def importar_correcciones_abonos(request):
    request.session.pop(
        "correcciones_abonos_pendientes",
        None,
    )

    correcciones = []
    errores = []

    if request.method == "POST":
        archivo = request.FILES.get("archivo")

        if not archivo:
            messages.error(
                request,
                "Debes seleccionar un archivo Excel.",
            )

        elif not archivo.name.lower().endswith(
            ".xlsx"
        ):
            messages.error(
                request,
                "Solo se permiten archivos XLSX.",
            )

        elif archivo.size > 5 * 1024 * 1024:
            messages.error(
                request,
                "El archivo no puede superar los 5 MB.",
            )

        else:
            try:
                correcciones, errores = (
                    cargar_correcciones_abonos(
                        archivo
                    )
                )

                request.session[
                    "correcciones_abonos_pendientes"
                ] = correcciones

                request.session.modified = True

                if not correcciones and not errores:
                    messages.info(
                        request,
                        (
                            "El archivo es válido, pero no "
                            "contiene diferencias frente a "
                            "los abonos actuales."
                        ),
                    )

            except ValueError as error:
                messages.error(
                    request,
                    str(error),
                )

    return render(
        request,
        "gestion/reportes/importar_abonos.html",
        {
            "titulo": (
                "Importar correcciones de abonos"
            ),
            "seccion_activa": "reportes",
            "correcciones": correcciones,
            "errores": errores,
            "cantidad_correcciones": len(
                correcciones
            ),
            "cantidad_errores": len(
                errores
            ),
        },
    )


@login_required
@permiso_requerido("gestion.change_abono")
@require_POST
def confirmar_correcciones_abonos(request):
    correcciones = request.session.get(
        "correcciones_abonos_pendientes",
        [],
    )

    if not correcciones:
        messages.warning(
            request,
            "No existen correcciones pendientes.",
        )

        return redirect(
            "gestion:importar_correcciones_abonos"
        )

    abonos_actualizados = 0

    try:
        with transaction.atomic():
            ids_abonos = [
                correccion["abono_id"]
                for correccion in correcciones
            ]

            abonos_bloqueados = {
                abono.id: abono
                for abono in (
                    Abono.objects
                    .select_for_update()
                    .select_related(
                        "venta",
                        "flujo_pago",
                        "cuenta_pago",
                    )
                    .filter(id__in=ids_abonos)
                )
            }

            errores_confirmacion = []

            validar_saldos_correcciones_abonos(
                correcciones,
                errores_confirmacion,
            )

            if errores_confirmacion:
                raise ValidationError(
                    errores_confirmacion[0][
                        "mensaje"
                    ]
                )

            for correccion in correcciones:
                abono = abonos_bloqueados.get(
                    correccion["abono_id"]
                )

                if (
                    not abono
                    or abono.venta_id
                    != correccion["venta_id"]
                ):
                    raise ValidationError(
                        "Uno de los abonos ya no existe "
                        "o cambió de venta."
                    )

                fecha_nueva = date.fromisoformat(
                    correccion["fecha"]
                )

                valor_nuevo = Decimal(
                    correccion["valor"]
                )

                Abono.objects.filter(
                    pk=abono.id
                ).update(
                    fecha=fecha_nueva,
                    valor=valor_nuevo,
                    referencia=correccion[
                        "referencia"
                    ],
                    observacion=correccion[
                        "observacion"
                    ],
                    actualizado_en=timezone.now(),
                )

                MovimientoCaja.objects.filter(
                    abono_id=abono.id,
                    origen=(
                        MovimientoCaja
                        .OrigenMovimiento
                        .ABONO
                    ),
                ).update(
                    fecha=fecha_nueva,
                    valor=valor_nuevo,
                    flujo_pago_id=(
                        abono.flujo_pago_id
                    ),
                    cuenta_pago_id=(
                        abono.cuenta_pago_id
                    ),
                    referencia=correccion[
                        "referencia"
                    ],
                    observacion=correccion[
                        "observacion"
                    ],
                    activo=abono.activo,
                    actualizado_en=timezone.now(),
                )

                abonos_actualizados += 1

    except (
        ValidationError,
        ValueError,
        TypeError,
    ) as error:
        messages.error(
            request,
            (
                "No fue posible aplicar las "
                f"correcciones. Detalle: {error}"
            ),
        )

        return redirect(
            "gestion:importar_correcciones_abonos"
        )

    request.session.pop(
        "correcciones_abonos_pendientes",
        None,
    )

    messages.success(
        request,
        (
            f"Se actualizaron correctamente "
            f"{abonos_actualizados} abonos."
        ),
    )

    return redirect(
        "gestion:reporte_cartera"
    )


def convertir_decimal_excel(
    valor,
    nombre_campo,
    fila,
    decimales,
):
    if valor is None or valor == "":
        raise ValueError(
            f"Fila {fila}: {nombre_campo} está vacío."
        )

    if isinstance(valor, bool):
        raise ValueError(
            f"Fila {fila}: {nombre_campo} no es válido."
        )

    try:
        if isinstance(valor, str):
            texto = valor.strip()

            texto = texto.replace("$", "")
            texto = texto.replace(" ", "")

            if "," in texto and "." in texto:
                if texto.rfind(",") > texto.rfind("."):
                    texto = texto.replace(".", "")
                    texto = texto.replace(",", ".")
                else:
                    texto = texto.replace(",", "")

            elif "," in texto:
                partes = texto.split(",")

                if (
                    len(partes) == 2
                    and len(partes[1]) <= decimales
                ):
                    texto = texto.replace(",", ".")
                else:
                    texto = texto.replace(",", "")

            valor_decimal = Decimal(texto)

        else:
            valor_decimal = Decimal(str(valor))

    except Exception as error:
        raise ValueError(
            f"Fila {fila}: {nombre_campo} no es un número válido."
        ) from error

    cuantizador = (
        Decimal("0.001")
        if decimales == 3
        else Decimal("0.01")
    )

    return valor_decimal.quantize(cuantizador)


def obtener_encabezados_hoja(hoja):
    encabezados = {}

    for numero_columna, celda in enumerate(
        hoja[1],
        start=1,
    ):
        if celda.value is None:
            continue

        nombre = str(celda.value).strip()

        if nombre:
            encabezados[nombre] = numero_columna

    return encabezados


def valor_celda(
    hoja,
    fila,
    encabezados,
    columna,
):
    numero_columna = encabezados[columna]

    return hoja.cell(
        row=fila,
        column=numero_columna,
    ).value


def texto_excel(valor):
    if valor is None:
        return ""

    return str(valor).strip()


def cargar_correcciones_compras(archivo):
    try:
        libro = load_workbook(
            archivo,
            data_only=True,
            read_only=True,
        )

    except (
        InvalidFileException,
        OSError,
        ValueError,
        KeyError,
    ) as error:
        raise ValueError(
            "El archivo no es un Excel XLSX válido."
        ) from error

    if "Detalle" not in libro.sheetnames:
        libro.close()

        raise ValueError(
            'El archivo debe contener la hoja "Detalle".'
        )

    hoja = libro["Detalle"]
    encabezados = obtener_encabezados_hoja(hoja)

    faltantes = (
        COLUMNAS_DETALLE_COMPRA
        - set(encabezados)
    )

    if faltantes:
        libro.close()

        columnas = ", ".join(
            sorted(faltantes)
        )

        raise ValueError(
            "Faltan columnas obligatorias: "
            f"{columnas}."
        )

    correcciones = []
    errores = []
    ids_procesados = set()

    for numero_fila in range(
        2,
        hoja.max_row + 1,
    ):
        id_item = valor_celda(
            hoja,
            numero_fila,
            encabezados,
            "ID_ITEM",
        )

        id_compra = valor_celda(
            hoja,
            numero_fila,
            encabezados,
            "ID_COMPRA",
        )

        if id_item in (None, ""):
            continue

        try:
            id_item = int(id_item)
            id_compra = int(id_compra)

        except (TypeError, ValueError):
            errores.append(
                {
                    "fila": numero_fila,
                    "mensaje": (
                        "Los identificadores de compra "
                        "o detalle no son válidos."
                    ),
                }
            )

            continue

        if id_item in ids_procesados:
            errores.append(
                {
                    "fila": numero_fila,
                    "mensaje": (
                        f"El ID_ITEM {id_item} está "
                        "repetido en el archivo."
                    ),
                }
            )

            continue

        ids_procesados.add(id_item)

        try:
            item = (
                CompraItem.objects
                .select_related(
                    "compra",
                    "descripcion_compra",
                    "centro_costo",
                )
                .get(
                    pk=id_item,
                    compra_id=id_compra,
                )
            )

        except CompraItem.DoesNotExist:
            errores.append(
                {
                    "fila": numero_fila,
                    "mensaje": (
                        "No existe un detalle que coincida "
                        f"con ID_ITEM {id_item} e "
                        f"ID_COMPRA {id_compra}."
                    ),
                }
            )

            continue

        try:
            cantidad_nueva = convertir_decimal_excel(
                valor_celda(
                    hoja,
                    numero_fila,
                    encabezados,
                    "Cantidad",
                ),
                "Cantidad",
                numero_fila,
                3,
            )

            precio_nuevo = convertir_decimal_excel(
                valor_celda(
                    hoja,
                    numero_fila,
                    encabezados,
                    "Precio unitario",
                ),
                "Precio unitario",
                numero_fila,
                2,
            )

        except ValueError as error:
            errores.append(
                {
                    "fila": numero_fila,
                    "mensaje": str(error),
                }
            )

            continue

        if cantidad_nueva <= Decimal("0.000"):
            errores.append(
                {
                    "fila": numero_fila,
                    "mensaje": (
                        "La cantidad debe ser mayor que cero."
                    ),
                }
            )

            continue

        if precio_nuevo < Decimal("0.00"):
            errores.append(
                {
                    "fila": numero_fila,
                    "mensaje": (
                        "El precio unitario no puede "
                        "ser negativo."
                    ),
                }
            )

            continue

        unidad_nueva = texto_excel(
            valor_celda(
                hoja,
                numero_fila,
                encabezados,
                "Unidad",
            )
        )[:50]

        observacion_nueva = texto_excel(
            valor_celda(
                hoja,
                numero_fila,
                encabezados,
                "Observación",
            )
        )

        cambios = []

        if cantidad_nueva != item.cantidad:
            cambios.append(
                {
                    "campo": "Cantidad",
                    "anterior": str(item.cantidad),
                    "nuevo": str(cantidad_nueva),
                }
            )

        if precio_nuevo != item.precio_unitario:
            cambios.append(
                {
                    "campo": "Precio unitario",
                    "anterior": str(item.precio_unitario),
                    "nuevo": str(precio_nuevo),
                }
            )

        if unidad_nueva != (item.unidad or ""):
            cambios.append(
                {
                    "campo": "Unidad",
                    "anterior": item.unidad or "",
                    "nuevo": unidad_nueva,
                }
            )

        if observacion_nueva != (item.observacion or ""):
            cambios.append(
                {
                    "campo": "Observación",
                    "anterior": item.observacion or "",
                    "nuevo": observacion_nueva,
                }
            )

        if not cambios:
            continue

        correcciones.append(
            {
                "fila": numero_fila,
                "item_id": item.id,
                "compra_id": item.compra_id,
                "numero_compra": (
                    item.compra.numero_compra
                ),
                "concepto": (
                    item.descripcion_compra.nombre
                ),
                "centro_costo": (
                    item.centro_costo.nombre
                ),
                "cantidad": str(cantidad_nueva),
                "precio_unitario": str(precio_nuevo),
                "unidad": unidad_nueva,
                "observacion": observacion_nueva,
                "valor_anterior": str(
                    item.valor_total
                ),
                "valor_nuevo": str(
                    cantidad_nueva * precio_nuevo
                ),
                "cambios": cambios,
            }
        )

    libro.close()

    return correcciones, errores

@login_required
@permiso_requerido("gestion.change_compra")
def importar_correcciones_compras(request):
    request.session.pop(
        "correcciones_compras_pendientes",
        None,
    )

    correcciones = []
    errores = []

    if request.method == "POST":
        archivo = request.FILES.get("archivo")

        if not archivo:
            messages.error(
                request,
                "Debes seleccionar un archivo Excel.",
            )

        elif not archivo.name.lower().endswith(".xlsx"):
            messages.error(
                request,
                "Solo se permiten archivos con extensión .xlsx.",
            )

        elif archivo.size > 5 * 1024 * 1024:
            messages.error(
                request,
                "El archivo no puede superar los 5 MB.",
            )

        else:
            try:
                correcciones, errores = (
                    cargar_correcciones_compras(
                        archivo
                    )
                )

                request.session[
                    "correcciones_compras_pendientes"
                ] = correcciones

                request.session.modified = True

                if not correcciones and not errores:
                    messages.info(
                        request,
                        (
                            "El archivo es válido, pero no "
                            "contiene diferencias frente a "
                            "la información actual."
                        ),
                    )

            except ValueError as error:
                messages.error(
                    request,
                    str(error),
                )

    return render(
        request,
        "gestion/reportes/importar_compras.html",
        {
            "titulo": (
                "Importar correcciones de compras"
            ),
            "seccion_activa": "reportes",
            "correcciones": correcciones,
            "errores": errores,
            "cantidad_correcciones": len(
                correcciones
            ),
            "cantidad_errores": len(errores),
        },
    )

@login_required
@permiso_requerido("gestion.change_compra")
@require_POST
def confirmar_correcciones_compras(request):
    correcciones = request.session.get(
        "correcciones_compras_pendientes",
        [],
    )

    if not correcciones:
        messages.warning(
            request,
            "No existen correcciones pendientes.",
        )

        return redirect(
            "gestion:importar_correcciones_compras"
        )

    compras_afectadas = set()
    detalles_actualizados = 0

    try:
        with transaction.atomic():
            for correccion in correcciones:
                item = (
                    CompraItem.objects
                    .select_for_update()
                    .select_related("compra")
                    .get(
                        pk=correccion["item_id"],
                        compra_id=correccion[
                            "compra_id"
                        ],
                    )
                )

                item.cantidad = Decimal(
                    correccion["cantidad"]
                )

                item.precio_unitario = Decimal(
                    correccion["precio_unitario"]
                )

                item.unidad = correccion["unidad"]
                item.observacion = correccion[
                    "observacion"
                ]

                item.full_clean()
                item.save()

                compras_afectadas.add(
                    item.compra_id
                )

                detalles_actualizados += 1

            for compra_id in compras_afectadas:
                compra = (
                    Compra.objects
                    .select_for_update()
                    .get(pk=compra_id)
                )

                compra.calcular_total()

                MovimientoCaja.objects.filter(
                    compra=compra,
                    origen=(
                        MovimientoCaja
                        .OrigenMovimiento
                        .COMPRA
                    ),
                ).update(
                    fecha=compra.fecha,
                    valor=compra.valor_total,
                    flujo_pago=compra.flujo_pago,
                    cuenta_pago=compra.cuenta_pago,
                    activo=compra.activo,
                    actualizado_en=timezone.now(),
                )

    except (
        CompraItem.DoesNotExist,
        Compra.DoesNotExist,
        ValidationError,
        ValueError,
    ) as error:
        messages.error(
            request,
            (
                "No fue posible aplicar las correcciones. "
                f"Detalle: {error}"
            ),
        )

        return redirect(
            "gestion:importar_correcciones_compras"
        )

    request.session.pop(
        "correcciones_compras_pendientes",
        None,
    )

    messages.success(
        request,
        (
            f"Se actualizaron {detalles_actualizados} "
            "detalles correspondientes a "
            f"{len(compras_afectadas)} compras."
        ),
    )

    return redirect(
        "gestion:reporte_compras"
    )