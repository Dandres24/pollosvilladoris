from django.urls import resolve

from .models import RegistroActividad


RUTAS_EXCLUIDAS = {
    "acceso_denegado",
}

PREFIJOS_EXCLUIDOS = (
    "/static/",
    "/media/",
    "/favicon.ico",
)


def obtener_direccion_ip(request):
    reenviada = request.META.get(
        "HTTP_X_FORWARDED_FOR"
    )

    if reenviada:
        return reenviada.split(",")[0].strip()

    return request.META.get(
        "REMOTE_ADDR"
    )


def determinar_tipo_accion(
    nombre_ruta,
    metodo,
):
    nombre = (
        nombre_ruta
        or ""
    ).lower()

    if "cambiar_estado" in nombre:
        return (
            RegistroActividad
            .TipoAccion
            .CAMBIAR_ESTADO
        )

    if "crear" in nombre or "nuevo" in nombre:
        return RegistroActividad.TipoAccion.CREAR

    if (
        "editar" in nombre
        or "password" in nombre
        or "cambiar_password" in nombre
    ):
        return RegistroActividad.TipoAccion.EDITAR

    if "eliminar" in nombre:
        return RegistroActividad.TipoAccion.ELIMINAR

    if metodo == "GET":
        return RegistroActividad.TipoAccion.ACCEDER

    return RegistroActividad.TipoAccion.OTRA


def determinar_modulo(
    nombre_ruta,
):
    nombre = (
        nombre_ruta
        or ""
    ).lower()

    modulos = {
        "venta": "Ventas",
        "compra": "Compras",
        "abono": "Cartera",
        "cuenta_cobrar": "Cartera",
        "movimiento_caja": "Caja",
        "reporte": "Reportes",
        "usuario": "Usuarios",
        "cliente": "Clientes",
        "producto": "Productos",
        "proveedor": "Proveedores",
        "vendedor": "Vendedores",
        "zona": "Zonas",
        "centro_costo": "Centros de costo",
        "cuenta_pago": "Cuentas de pago",
        "flujo_pago": "Flujos de pago",
        "descripcion_compra": (
            "Descripciones de compra"
        ),
        "dashboard": "Dashboard",
    }

    for texto, modulo in modulos.items():
        if texto in nombre:
            return modulo

    return "Sistema"


def construir_descripcion(
    nombre_ruta,
    metodo,
    codigo_respuesta,
):
    ruta_legible = (
        nombre_ruta.replace("_", " ")
        if nombre_ruta
        else "ruta sin nombre"
    )

    return (
        f"{metodo} en {ruta_legible}. "
        f"Respuesta HTTP {codigo_respuesta}."
    )


class AuditoriaMiddleware:
    METODOS_REGISTRADOS = {
        "POST",
        "PUT",
        "PATCH",
        "DELETE",
    }

    def __init__(
        self,
        get_response,
    ):
        self.get_response = get_response

    def __call__(
        self,
        request,
    ):
        usuario_inicial = (
            request.user
            if request.user.is_authenticated
            else None
        )

        response = self.get_response(
            request
        )

        if (
            request.method
            not in self.METODOS_REGISTRADOS
        ):
            return response

        if request.path.startswith(
            PREFIJOS_EXCLUIDOS
        ):
            return response

        try:
            coincidencia = resolve(
                request.path_info
            )

            nombre_ruta = (
                coincidencia.url_name
                or ""
            )

            if nombre_ruta in RUTAS_EXCLUIDAS:
                return response

            usuario = usuario_inicial

            if (
                usuario is None
                and request.user.is_authenticated
            ):
                usuario = request.user

            if usuario is None:
                return response

            codigo = response.status_code

            RegistroActividad.objects.create(
                usuario=usuario,
                tipo_accion=determinar_tipo_accion(
                    nombre_ruta,
                    request.method,
                ),
                metodo=request.method,
                nombre_ruta=nombre_ruta,
                ruta=request.get_full_path()[:500],
                modulo=determinar_modulo(
                    nombre_ruta
                ),
                descripcion=construir_descripcion(
                    nombre_ruta,
                    request.method,
                    codigo,
                ),
                codigo_respuesta=codigo,
                exitoso=200 <= codigo < 400,
                direccion_ip=obtener_direccion_ip(
                    request
                ),
                agente_usuario=request.META.get(
                    "HTTP_USER_AGENT",
                    "",
                )[:2000],
            )

        except Exception:
            # La auditoría nunca debe impedir
            # que el sistema responda.
            pass

        return response