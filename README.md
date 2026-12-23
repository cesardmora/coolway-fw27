# COOLWAY FW27

Aplicación nativa de pedidos (Rust + `eframe`/`egui`) para macOS Catalina Intel
(`x86_64-apple-darwin`, deployment target 10.15). Gestiona el catálogo FW27 —
modelos, colores, surtidos, tarifas y referencias — y exporta el pedido a Excel
con tres hojas (`PEDIDO`, `JULIO`, `SEPTIEMBRE`) y fotografías incrustadas.

## Estructura

```
Cargo.toml          Crate única `coolway-native` (v3.1.0)
src/main.rs         Toda la aplicación: dominio, persistencia, UI y exportación XLSX
.github/workflows/build.yml   Build + self-test + smoke test en macOS Catalina Intel
resources/          (no versionado) catalog.json + photos/ — ver abajo
```

Esta es la única versión mantenida. Las variantes anteriores (`main.rs` web sin
dependencias, `rust-gui/` v2 que parcheaba una plantilla, `rust-gui-v3/` y
`rust-gui-design/`) se unificaron aquí: el núcleo de negocio era el mismo y el
rediseño de `rust-gui-design` aporta la capa visual definitiva, así que la crate
resultante es ese diseño compilado directamente, sin pasos de copia en CI.

## Datos en tiempo de ejecución

El repositorio no incluye datos de cliente. La app busca `catalog.json` y la
carpeta `photos/` en, por orden: la variable `COOLWAY_RESOURCES`, junto al
ejecutable (`resources/` en Windows, `../Resources` dentro del bundle `.app`
en macOS), `resources/` del proyecto (`cargo run`) o el directorio actual.

Los datos editables del usuario (catálogo modificado, pedido en curso y fotos
subidas) se guardan fuera del binario y sobreviven a nuevas compilaciones:

- macOS: `~/Library/Application Support/COOLWAY FW27/`
- Windows: `%LOCALAPPDATA%\COOLWAY FW27\`
- Linux: `$XDG_DATA_HOME/COOLWAY FW27/` o `~/.local/share/COOLWAY FW27/`

## Compilación

```sh
# macOS Catalina Intel (objetivo del workflow)
rustup toolchain install 1.85.1 --profile minimal --target x86_64-apple-darwin
cargo +1.85.1 build --release --target x86_64-apple-darwin

# Comprobaciones sin ventana
./coolway-native --self-test           # CRUD, totales, movimientos de entrega, XLSX
./coolway-native --self-test out.xlsx  # además genera el Excel de prueba
./coolway-native --smoke-gui           # abre y cierra la GUI (útil en CI)
```

## CI

Un único workflow (`.github/workflows/build.yml`) compila en
`macos-15-intel` con Rust 1.85.1, firma ad-hoc, ejecuta el self-test, verifica
la estructura y los totales del XLSX generado (5 cajas / 60 pares / 2250 € en
SEPTIEMBRE, fotos embebidas) y hace smoke test de la GUI. El artefacto
`coolway-fw27-catalina-intel` contiene el binario, el `Cargo.lock`, el Excel de
prueba y los ficheros de inspección Mach-O.

## Ramas

`main` es la referencia estable y no se toca. El desarrollo va en
`coolway-fw27-MANUS`.
