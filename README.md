# Fábrica de Muebles Espino

Aplicación administrativa para ventas, clientes, productos, inventario, producción, costos, nómina y reportes. Los datos se guardan temporalmente en `sessionStorage` del navegador y no se sincronizan entre dispositivos. Exporta un respaldo si necesitas conservarlos.

## Desarrollo local

Requiere Node.js LTS.

```bash
npm install
npm run dev
```

Abre la dirección local indicada por Vite, normalmente `http://localhost:5173`.

## Compilar

```bash
npm run build
npm run preview
```

## Despliegue

El proyecto se publica en GitHub Pages desde GitHub Actions al subir cambios a `main`. La página estará disponible en:

https://bryanfpp.github.io/espinocostos/