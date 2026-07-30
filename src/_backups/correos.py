import re

sEmailBody = """
Estimado equipo,

 

Por favor procesar los siguientes acuerdos:

 

Acuerdos:

- 33333

- 44444

     

Quedo atento a sus comentarios.


--

Quedo atento a sus comentarios.

Nombre Apellido
Teléfono: 999 999 999
- 66666
"""

lAcuerdos = []
bDentroBloque = False

for sLinea in sEmailBody.splitlines():
    sLinea = sLinea.strip()

    # Buscar inicio del bloque
    if not bDentroBloque:
        if re.search(r"^Acuerdos?\s*:\s*$", sLinea, re.IGNORECASE):
            bDentroBloque = True
        continue

    # Ignorar líneas vacías dentro del bloque
    if not sLinea:
        continue

    # Si la línea empieza con "-", se considera parte del bloque
    if sLinea.startswith("-"):
        lEncontrados = re.findall(r"\b\d{5}\b", sLinea)

        for sAcuerdo in lEncontrados:
            if sAcuerdo not in lAcuerdos:
                lAcuerdos.append(sAcuerdo)

        continue

    # Si ya estamos dentro del bloque y aparece una línea no vacía que no empieza con "-",
    # se termina la lectura de acuerdos
    break

print(lAcuerdos)
