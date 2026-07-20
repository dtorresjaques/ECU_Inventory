from fastapi import FastAPI, Request, Form, UploadFile, File
from fastapi.responses import JSONResponse
from fastapi.responses import RedirectResponse, FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates

import shutil
import os
import json

from sqlmodel import Session, select
from sqlalchemy import or_, and_

from app.database import crear_bd, engine
from app.models import Computadora, Compatibilidad

from openpyxl import Workbook

app = FastAPI(title="ECU Inventory")


@app.on_event("startup")
def startup():
    print("CREANDO BASE DE DATOS...")
    crear_bd()


app.mount("/static", StaticFiles(directory="app/static"), name="static")

templates = Jinja2Templates(directory="app/templates")


@app.get("/")
def dashboard(request: Request):

    with Session(engine) as session:

        stock = session.exec(
            select(Computadora).where(
                Computadora.estado == "En Stock"
            )
        ).all()

        vendidas = session.exec(
            select(Computadora).where(
                Computadora.estado == "Vendida"
            )
        ).all()

        valor_inventario = sum(
            computadora.precio_venta or 0
            for computadora in stock
        )

        total_computadoras = len(stock) + len(vendidas)
        
        ultimas = session.exec(
            select(Computadora)
            .order_by(Computadora.id.desc())
        ).all()[:5]
        
    return templates.TemplateResponse(
        request=request,
        name="dashboard.html",
        context={
            "request": request,
            "stock": len(stock),
            "vendidas": len(vendidas),
            "valor_inventario": valor_inventario,
            "total_computadoras": total_computadoras,
            "ultimas": ultimas
        }
    )


@app.get("/agregar")
def agregar(request: Request):
    return templates.TemplateResponse(
        request=request,
        name="agregar.html",
        context={
            "request": request
        }
    )


@app.get("/inventario")
def inventario(
    request: Request,
    buscar: str = ""
):
    print("BUSCAR =", buscar)

    with Session(engine) as session:

        if buscar:

            texto = f"%{buscar}%"

            compatibilidades = session.exec(
                select(Compatibilidad).where(
                    or_(
                        Compatibilidad.marca.ilike(texto),
                        Compatibilidad.modelo.ilike(texto),
                        Compatibilidad.motor.ilike(texto)
                    )
                )
            ).all()

            ids = [c.computadora_id for c in compatibilidades]

            computadoras = session.exec(
                select(Computadora).where(
                    and_(
                        Computadora.estado == "En Stock",
                        or_(
                            Computadora.numero_parte.ilike(texto),
                            Computadora.marca.ilike(texto),
                            Computadora.modelo.ilike(texto),
                            Computadora.motor.ilike(texto),
                            Computadora.id.in_(ids)
                        )
                    )
                )
            ).all()

        else:

            computadoras = session.exec(
                select(Computadora).where(
                    Computadora.estado == "En Stock"
                )
            ).all()

    return templates.TemplateResponse(
        request=request,
        name="inventario.html",
        context={
            "request": request,
            "computadoras": computadoras,
            "buscar": buscar
        }
    )

@app.get("/api/marcas")
def obtener_marcas():

    with Session(engine) as session:

        marcas = session.exec(
            select(Compatibilidad.marca).distinct().order_by(Compatibilidad.marca)
        ).all()

    return JSONResponse(content=marcas)

@app.get("/reportes")
def reportes(request: Request):

    with Session(engine) as session:

        stock = session.exec(
            select(Computadora).where(
                Computadora.estado == "En Stock"
            )
        ).all()

        vendidas = session.exec(
            select(Computadora).where(
                Computadora.estado == "Vendida"
            )
        ).all()

        eliminadas = session.exec(
            select(Computadora).where(
                Computadora.estado == "Eliminada"
            )
        ).all()

        valor_inventario = sum(
            computadora.precio_venta or 0
            for computadora in stock
        )

        total_vendido = sum(
            computadora.precio_venta or 0
            for computadora in vendidas
        )

    return templates.TemplateResponse(
        request=request,
        name="reportes.html",
        context={
            "request": request,
            "stock": len(stock),
            "vendidas": len(vendidas),
            "eliminadas": len(eliminadas),
            "valor_inventario": valor_inventario,
            "total_vendido": total_vendido
        }
    )

@app.get("/exportar_excel")
def exportar_excel():

    with Session(engine) as session:

        computadoras = session.exec(
            select(Computadora)
        ).all()

    wb = Workbook()

    ws = wb.active

    ws.title = "Inventario"

    ws.append([
        "Número de Parte",
        "Marca",
        "Modelo",
        "Año",
        "Motor",
        "Precio",
        "Estado",
        "Observaciones",
        "Fecha de Ingreso"
    ])

    for computadora in computadoras:

        ws.append([
            computadora.numero_parte,
            computadora.marca,
            computadora.modelo,
            computadora.anio,
            computadora.motor,
            computadora.precio_venta,
            computadora.estado,
            computadora.observaciones,
            str(computadora.fecha_ingreso)
        ])

    archivo = "inventario.xlsx"

    wb.save(archivo)

    return FileResponse(
        archivo,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="Inventario.xlsx"
    )

@app.get("/computadora/{id}")
def ver_computadora(request: Request, id: int):

    with Session(engine) as session:

        computadora = session.get(Computadora, id)

        compatibilidades = session.exec(
            select(Compatibilidad).where(
                Compatibilidad.computadora_id == id
            )
        ).all()

    return templates.TemplateResponse(
        request=request,
        name="detalle.html",
        context={
            "request": request,
            "computadora": computadora,
            "compatibilidades": compatibilidades
        }
    )

@app.get("/editar/{id}")
def editar(request: Request, id: int):

    with Session(engine) as session:

        computadora = session.get(Computadora, id)

    return templates.TemplateResponse(
        request=request,
        name="editar.html",
        context={
            "request": request,
            "computadora": computadora
        }
    )

@app.post("/editar/{id}")
def guardar_edicion(
    id: int,
    numero_parte: str = Form(...),
    marca: str = Form(...),
    modelo: str = Form(...),
    anio: int = Form(...),
    motor: str = Form(""),
    precio_venta: float = Form(0),
    observaciones: str = Form(""),
    foto: UploadFile = File(None)
):

    with Session(engine) as session:

        computadora = session.get(Computadora, id)

        if computadora:

            computadora.numero_parte = numero_parte
            computadora.marca = marca
            computadora.modelo = modelo
            computadora.anio = anio
            computadora.motor = motor
            computadora.precio_venta = precio_venta

            if not observaciones.strip():
                observaciones = "N/A"

            computadora.observaciones = observaciones

            if foto and foto.filename:

                os.makedirs("app/static/uploads", exist_ok=True)

                nombre_archivo = foto.filename

                ruta_guardado = f"app/static/uploads/{nombre_archivo}"

                with open(ruta_guardado, "wb") as buffer:
                    shutil.copyfileobj(foto.file, buffer)

                computadora.foto = f"/static/uploads/{nombre_archivo}"

            session.add(computadora)
            session.commit()

    return RedirectResponse(
        url=f"/computadora/{id}",
        status_code=303
    )

@app.post("/agregar")
def guardar_computadora(
    numero_parte: str = Form(...),
    marca: str = Form(...),
    modelo: str = Form(...),
    anio: int = Form(...),
    motor: str = Form(""),
    tipo: str = Form("Motor"),
    precio_venta: float = Form(0),
    observaciones: str = Form(""),
    compatibilidades: list[str] = Form([]),
    foto: UploadFile = File(None)
):

    ruta_foto = None

    if foto and foto.filename:

        os.makedirs("app/static/uploads", exist_ok=True)

        nombre_archivo = foto.filename

        ruta_guardado = f"app/static/uploads/{nombre_archivo}"

        with open(ruta_guardado, "wb") as buffer:
            shutil.copyfileobj(foto.file, buffer)

        ruta_foto = f"/static/uploads/{nombre_archivo}"

    if not observaciones.strip():
        observaciones = "N/A"

    computadora = Computadora(
        numero_parte=numero_parte,
        marca=marca,
        modelo=modelo,
        anio=anio,
        motor=motor,
        tipo=tipo,
        precio_venta=precio_venta,
        observaciones=observaciones,
        foto=ruta_foto
    )

    with Session(engine) as session:

        session.add(computadora)

        session.commit()

        session.refresh(computadora)

        for item in compatibilidades:

            datos = json.loads(item)

            compatibilidad = Compatibilidad(
                computadora_id=computadora.id,
                marca=datos["marca"],
                modelo=datos["modelo"],
                anio=int(datos["anio"]),
                motor=datos["motor"]
            )

            session.add(compatibilidad)

        session.commit()

    return RedirectResponse(
        url="/inventario",
        status_code=303
    )


@app.get("/vender/{id}")
def vender(id: int):

    with Session(engine) as session:

        computadora = session.get(Computadora, id)

        if computadora:

            computadora.estado = "Vendida"

            session.add(computadora)

            session.commit()

    return RedirectResponse(
        url="/ventas",
        status_code=303
    )

@app.get("/deshacer_venta/{id}")
def deshacer_venta(id: int):

    with Session(engine) as session:

        computadora = session.get(Computadora, id)

        if computadora:

            computadora.estado = "En Stock"

            session.add(computadora)

            session.commit()

    return RedirectResponse(
        url="/inventario",
        status_code=303
    )

@app.get("/eliminadas")
def eliminadas(request: Request):

    with Session(engine) as session:
        computadoras = session.exec(
            select(Computadora).where(
                Computadora.estado == "Eliminada"
            )
        ).all()

    return templates.TemplateResponse(
        request=request,
        name="eliminadas.html",
        context={
            "request": request,
            "computadoras": computadoras
        }
    )


@app.get("/restaurar/{id}")
def restaurar(id: int):

    with Session(engine) as session:

        computadora = session.get(Computadora, id)

        if computadora:

            computadora.estado = "En Stock"

            session.add(computadora)

            session.commit()

    return RedirectResponse(
        url="/eliminadas",
        status_code=303
    )


@app.get("/eliminar/{id}")
def eliminar(id: int):

    with Session(engine) as session:

        computadora = session.get(Computadora, id)

        if computadora:

            computadora.estado = "Eliminada"

            session.add(computadora)

            session.commit()

    return RedirectResponse(
        url="/inventario",
        status_code=303
    )