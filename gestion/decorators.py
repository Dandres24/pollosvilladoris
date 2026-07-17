from functools import wraps

from django.contrib import messages
from django.shortcuts import redirect


def usuario_es_administrador(usuario):
    return (
        usuario.is_authenticated
        and (
            usuario.is_superuser
            or usuario.groups.filter(
                name="Administrador"
            ).exists()
        )
    )


def permiso_requerido(
    permiso,
    mensaje=(
        "No tienes permiso para acceder "
        "a esta sección."
    ),
):
    def decorador(vista):
        @wraps(vista)
        def funcion_protegida(
            request,
            *args,
            **kwargs,
        ):
            usuario = request.user

            if not usuario.is_authenticated:
                return redirect(
                    "gestion:login"
                )

            if (
                usuario.is_superuser
                or usuario.has_perm(permiso)
            ):
                return vista(
                    request,
                    *args,
                    **kwargs,
                )

            messages.error(
                request,
                mensaje,
            )

            return redirect(
                "gestion:acceso_denegado"
            )

        return funcion_protegida

    return decorador


def alguno_de_los_permisos(
    permisos,
    mensaje=(
        "No tienes autorización para "
        "realizar esta acción."
    ),
):
    def decorador(vista):
        @wraps(vista)
        def funcion_protegida(
            request,
            *args,
            **kwargs,
        ):
            usuario = request.user

            if not usuario.is_authenticated:
                return redirect(
                    "gestion:login"
                )

            tiene_permiso = (
                usuario.is_superuser
                or any(
                    usuario.has_perm(permiso)
                    for permiso in permisos
                )
            )

            if tiene_permiso:
                return vista(
                    request,
                    *args,
                    **kwargs,
                )

            messages.error(
                request,
                mensaje,
            )

            return redirect(
                "gestion:acceso_denegado"
            )

        return funcion_protegida

    return decorador


def solo_administrador(vista):
    @wraps(vista)
    def funcion_protegida(
        request,
        *args,
        **kwargs,
    ):
        if usuario_es_administrador(
            request.user
        ):
            return vista(
                request,
                *args,
                **kwargs,
            )

        messages.error(
            request,
            (
                "Esta sección está disponible "
                "únicamente para administradores."
            ),
        )

        return redirect(
            "gestion:acceso_denegado"
        )

    return funcion_protegida