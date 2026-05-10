const {
  Document, Packer, Paragraph, TextRun, HeadingLevel,
  AlignmentType, PageBreak, Table, TableRow, TableCell,
  WidthType, BorderStyle, ShadingType, UnderlineType,
  NumberFormat, TableOfContents, LevelFormat,
} = require('docx');
const fs = require('fs');

// ── Helpers de estilo ─────────────────────────────────────────
const COLOR = {
  purple:    '7C3AED',
  teal:      '0D9488',
  dark:      '1E1B4B',
  gray:      '6B7280',
  lightGray: 'F3F4F6',
  white:     'FFFFFF',
  black:     '111827',
  green:     '10B981',
  yellow:    'F59E0B',
  red:       'EF4444',
};

const titulo = (text) => new Paragraph({
  text,
  heading: HeadingLevel.TITLE,
  alignment: AlignmentType.CENTER,
  spacing: { after: 200 },
  run: { color: COLOR.purple, bold: true, size: 56 },
});

const h1 = (text) => new Paragraph({
  children: [new TextRun({ text, bold: true, size: 36, color: COLOR.purple })],
  heading: HeadingLevel.HEADING_1,
  spacing: { before: 400, after: 200 },
  border: { bottom: { color: COLOR.purple, size: 6, style: BorderStyle.SINGLE } },
});

const h2 = (text) => new Paragraph({
  children: [new TextRun({ text, bold: true, size: 28, color: COLOR.teal })],
  heading: HeadingLevel.HEADING_2,
  spacing: { before: 300, after: 150 },
});

const h3 = (text) => new Paragraph({
  children: [new TextRun({ text, bold: true, size: 24, color: COLOR.dark })],
  heading: HeadingLevel.HEADING_3,
  spacing: { before: 200, after: 100 },
});

const p = (text, opts = {}) => new Paragraph({
  children: [new TextRun({ text, size: 22, color: COLOR.black, ...opts })],
  spacing: { after: 120 },
  alignment: opts.center ? AlignmentType.CENTER : AlignmentType.JUSTIFIED,
});

const bullet = (text) => new Paragraph({
  children: [new TextRun({ text, size: 22, color: COLOR.black })],
  bullet: { level: 0 },
  spacing: { after: 80 },
});

const code = (text) => new Paragraph({
  children: [new TextRun({
    text,
    font: 'Courier New',
    size: 18,
    color: COLOR.teal,
    shading: { type: ShadingType.SOLID, color: COLOR.lightGray, fill: COLOR.lightGray },
  })],
  spacing: { after: 60 },
  indent: { left: 400 },
  shading: { type: ShadingType.SOLID, color: COLOR.lightGray, fill: COLOR.lightGray },
});

const saltoP = () => new Paragraph({ children: [new PageBreak()] });

const separador = () => new Paragraph({
  border: { bottom: { color: COLOR.gray, size: 4, style: BorderStyle.SINGLE } },
  spacing: { before: 200, after: 200 },
});

// ── Tabla de referencia ───────────────────────────────────────
const tablaInfo = (filas) => new Table({
  width: { size: 100, type: WidthType.PERCENTAGE },
  rows: filas.map(([col1, col2], i) => new TableRow({
    children: [
      new TableCell({
        children: [new Paragraph({ children: [new TextRun({ text: col1, bold: true, size: 20, color: COLOR.white })] })],
        shading: { type: ShadingType.SOLID, color: i === 0 ? COLOR.purple : COLOR.dark, fill: i === 0 ? COLOR.purple : COLOR.dark },
        width: { size: 30, type: WidthType.PERCENTAGE },
        margins: { top: 100, bottom: 100, left: 150, right: 150 },
      }),
      new TableCell({
        children: [new Paragraph({ children: [new TextRun({ text: col2, size: 20, color: COLOR.black })] })],
        shading: { type: ShadingType.SOLID, color: i === 0 ? 'EDE9FE' : COLOR.white, fill: i === 0 ? 'EDE9FE' : COLOR.white },
        margins: { top: 100, bottom: 100, left: 150, right: 150 },
      }),
    ],
  })),
});

// ═════════════════════════════════════════════════════════════
// DOCUMENTO
// ═════════════════════════════════════════════════════════════
const doc = new Document({
  styles: {
    default: {
      document: { run: { font: 'Calibri', size: 22 } },
    },
  },
  sections: [{
    properties: {
      page: {
        margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 },
      },
    },
    children: [

      // ══════════════════════════════════════════════════════
      // CARÁTULA
      // ══════════════════════════════════════════════════════
      new Paragraph({ children: [new TextRun({ text: '', size: 22 })], spacing: { after: 800 } }),

      new Paragraph({
        children: [new TextRun({ text: 'UNIVERSIDAD MARIANO GÁLVEZ DE GUATEMALA', bold: true, size: 28, color: COLOR.purple })],
        alignment: AlignmentType.CENTER, spacing: { after: 100 },
      }),
      new Paragraph({
        children: [new TextRun({ text: 'Facultad de Ingeniería en Sistemas', size: 22, color: COLOR.gray })],
        alignment: AlignmentType.CENTER, spacing: { after: 100 },
      }),
      new Paragraph({
        children: [new TextRun({ text: 'Aplicaciones Web', size: 22, color: COLOR.gray })],
        alignment: AlignmentType.CENTER, spacing: { after: 600 },
      }),

      separador(),

      new Paragraph({
        children: [new TextRun({ text: 'PROYECTO FINAL', bold: true, size: 52, color: COLOR.dark })],
        alignment: AlignmentType.CENTER, spacing: { before: 400, after: 200 },
      }),
      new Paragraph({
        children: [new TextRun({ text: 'Monitor de Cambios en Base de Datos en Tiempo Real', bold: true, size: 32, color: COLOR.teal })],
        alignment: AlignmentType.CENTER, spacing: { after: 600 },
      }),

      separador(),

      new Paragraph({ children: [new TextRun({ text: '', size: 22 })], spacing: { after: 400 } }),

      tablaInfo([
        ['Campo',          'Detalle'],
        ['Alumno',         'Estuardo Jorge García'],
        ['Carné',          '....................'],
        ['Catedrático',    '....................'],
        ['Curso',          'Aplicaciones Web'],
        ['Fecha',          '10 de mayo de 2026'],
        ['Tecnologías',    'PostgreSQL · Node.js · Angular · Socket.io · Sequelize'],
      ]),

      saltoP(),

      // ══════════════════════════════════════════════════════
      // ÍNDICE
      // ══════════════════════════════════════════════════════
      h1('Índice'),
      p('1.  Introducción ................................................... 3'),
      p('2.  Explicación de la Solución .................................... 4'),
      p('3.  Diagrama de Arquitectura ...................................... 5'),
      p('4.  Explicación del Código Implementado'),
      p('    4.1  Base de Datos (PostgreSQL) ................................ 6'),
      p('    4.2  Backend (Node.js) ......................................... 8'),
      p('    4.3  Frontend (Angular) ........................................ 11'),
      p('5.  Enlace de Video de Ejecución .................................. 14'),
      p('6.  Conclusiones .................................................. 15'),

      saltoP(),

      // ══════════════════════════════════════════════════════
      // 1. INTRODUCCIÓN
      // ══════════════════════════════════════════════════════
      h1('1. Introducción'),

      p('En el desarrollo de aplicaciones web modernas, la comunicación en tiempo real se ha convertido en un requisito fundamental para ofrecer experiencias de usuario dinámicas y reactivas. Tradicionalmente, el flujo de datos sigue el patrón clásico: el cliente (frontend) solicita información al servidor (backend) y este, a su vez, consulta la base de datos. Sin embargo, existen escenarios donde este paradigma resulta insuficiente.'),

      p('El presente proyecto implementa el flujo inverso: un evento generado directamente en la base de datos PostgreSQL desencadena una cadena de notificaciones que viajan en tiempo real hasta la interfaz de usuario de Angular, sin necesidad de que el cliente realice ninguna solicitud activa.'),

      p('Para lograr esto se utilizan tres tecnologías clave trabajando en conjunto:'),

      bullet('PostgreSQL LISTEN/NOTIFY: mecanismo nativo de la base de datos que permite emitir mensajes cuando ocurren cambios en las tablas mediante triggers.'),
      bullet('Node.js + Socket.io: el servidor escucha el canal de Postgres y retransmite los eventos a todos los clientes conectados mediante WebSockets.'),
      bullet('Angular + Angular Material: el frontend recibe los eventos en tiempo real y actualiza la interfaz sin recargar la página, mostrando visualmente qué cambió, en qué tabla y cuál fue el valor anterior y el nuevo.'),

      p('Adicionalmente, se utiliza Sequelize como ORM para el modelado de los datos en el backend, y Angular Material para garantizar una interfaz moderna, accesible y estéticamente cuidada.'),

      saltoP(),

      // ══════════════════════════════════════════════════════
      // 2. EXPLICACIÓN DE LA SOLUCIÓN
      // ══════════════════════════════════════════════════════
      h1('2. Explicación de la Solución'),

      p('El sistema implementa una arquitectura de notificaciones reactivas de tres capas que opera de la siguiente manera:'),

      h2('Flujo general del sistema'),

      p('① El administrador ejecuta un comando SQL (UPDATE, INSERT o DELETE) directamente en PostgreSQL.'),
      p('② El trigger trg_my_friends_changes detecta la operación y ejecuta la función notify_table_change().'),
      p('③ La función construye un payload JSON con los detalles del cambio y lo emite mediante pg_notify() al canal "table_changes".'),
      p('④ Node.js, que mantiene una conexión permanente a ese canal con LISTEN, recibe el mensaje de forma asíncrona.'),
      p('⑤ El servidor retransmite inmediatamente el payload a todos los clientes Angular conectados via Socket.io (WebSocket).'),
      p('⑥ Angular actualiza la tabla en pantalla y muestra una tarjeta de notificación con los detalles del cambio.'),

      h2('Decisiones de diseño relevantes'),

      bullet('Se usan dos clientes de PostgreSQL en el backend: Sequelize para las consultas REST normales (carga inicial de datos) y pg.Client puro para mantener la conexión de escucha LISTEN/NOTIFY, ya que Sequelize no soporta este mecanismo de forma nativa.'),
      bullet('Socket.io se eligió sobre otras alternativas (SSE, long-polling) por su soporte bidireccional, reconexión automática y amplia compatibilidad.'),
      bullet('El frontend actualiza la tabla localmente sin recargar datos del servidor: aplica el cambio directamente sobre el array en memoria basándose en el payload recibido.'),
      bullet('La fila modificada se resalta visualmente en amarillo durante 3 segundos para guiar la atención del usuario.'),

      saltoP(),

      // ══════════════════════════════════════════════════════
      // 3. DIAGRAMA
      // ══════════════════════════════════════════════════════
      h1('3. Diagrama de Arquitectura'),

      new Paragraph({
        children: [new TextRun({ text: 'Flujo de datos: Base de Datos → Backend → Frontend', bold: true, size: 22, color: COLOR.teal })],
        alignment: AlignmentType.CENTER, spacing: { after: 300 },
      }),

      // Diagrama ASCII dentro del doc
      ...[
        '  ┌─────────────────────────────────────────────────────────────┐',
        '  │                    POSTGRESQL                               │',
        '  │                                                             │',
        '  │   Tabla: my_friends                                         │',
        '  │   ┌──────────────────────────────────┐                      │',
        '  │   │  UPDATE / INSERT / DELETE        │                      │',
        '  │   └──────────────┬───────────────────┘                      │',
        '  │                  ▼                                          │',
        '  │   Trigger: trg_my_friends_changes                           │',
        '  │                  │                                          │',
        '  │                  ▼                                          │',
        '  │   Función: notify_table_change()                            │',
        '  │                  │                                          │',
        '  │                  ▼                                          │',
        '  │   pg_notify("table_changes", payload_JSON)                  │',
        '  └──────────────────┼──────────────────────────────────────────┘',
        '                     │  Canal LISTEN/NOTIFY',
        '                     ▼',
        '  ┌─────────────────────────────────────────────────────────────┐',
        '  │                   NODE.JS (Backend)                         │',
        '  │                                                             │',
        '  │   pg.Client → LISTEN "table_changes"                        │',
        '  │        │                                                    │',
        '  │        ▼                                                    │',
        '  │   on("notification") → io.emit("db_change", payload)        │',
        '  │                                                             │',
        '  │   Express REST GET /friends (carga inicial con Sequelize)   │',
        '  └──────────────────┬──────────────────────────────────────────┘',
        '                     │  WebSocket (Socket.io)',
        '                     ▼',
        '  ┌─────────────────────────────────────────────────────────────┐',
        '  │                  ANGULAR (Frontend)                         │',
        '  │                                                             │',
        '  │   SocketService.on("db_change")                             │',
        '  │        │                                                    │',
        '  │        ▼                                                    │',
        '  │   Actualiza tabla + muestra tarjeta de notificación         │',
        '  │   (Angular Material · Glassmorphism · Tiempo real)          │',
        '  └─────────────────────────────────────────────────────────────┘',
      ].map(line => new Paragraph({
        children: [new TextRun({ text: line, font: 'Courier New', size: 16, color: COLOR.dark })],
        spacing: { after: 0 },
        shading: { type: ShadingType.SOLID, color: 'F8F7FF', fill: 'F8F7FF' },
      })),

      new Paragraph({ spacing: { after: 200 } }),

      saltoP(),

      // ══════════════════════════════════════════════════════
      // 4. EXPLICACIÓN DEL CÓDIGO
      // ══════════════════════════════════════════════════════
      h1('4. Explicación del Código Implementado'),

      // ── 4.1 BASE DE DATOS ───────────────────────────────
      h2('4.1 Base de Datos (PostgreSQL) — script.sql'),

      h3('Creación de la base de datos'),
      p('Se crea la base de datos "proyectoFinal" con codificación UTF8 y locale español de Guatemala, garantizando soporte correcto de caracteres especiales como tildes y la letra ñ.'),
      code('CREATE DATABASE "proyectoFinal"'),
      code('    WITH OWNER = postgres ENCODING = \'UTF8\''),
      code('    LC_COLLATE = \'Spanish_Guatemala.utf8\';'),

      h3('Tabla my_friends'),
      p('La tabla principal del proyecto almacena tres columnas: id (clave primaria auto-incremental), name (nombre del amigo) y gender (género). Se usa IF NOT EXISTS para evitar errores si el script se ejecuta más de una vez.'),
      code('CREATE TABLE IF NOT EXISTS my_friends ('),
      code('    id     SERIAL PRIMARY KEY,'),
      code('    name   VARCHAR(100) NOT NULL,'),
      code('    gender VARCHAR(20)  NOT NULL'),
      code(');'),

      h3('Datos de ejemplo'),
      p('Se insertan cinco registros iniciales, incluyendo a "Rigoberto" que sirve como caso de prueba principal para el UPDATE del enunciado.'),
      code("INSERT INTO my_friends (name, gender) VALUES"),
      code("    ('Rigoberto', 'Masculino'), ('María', 'Femenino'),"),
      code("    ('Carlos', 'Masculino'), ('Lucía', 'Femenino'), ('Andrés', 'Masculino');"),

      h3('Función notify_table_change()'),
      p('Esta función PL/pgSQL es el núcleo del mecanismo reactivo. Se ejecuta cuando el trigger la llama y realiza lo siguiente:'),
      bullet('Determina la operación (INSERT, UPDATE o DELETE) mediante la variable especial TG_OP.'),
      bullet('Captura los valores anteriores (OLD) y nuevos (NEW) de las columnas name y gender.'),
      bullet('Construye un objeto JSON con: nombre de la tabla (TG_TABLE_NAME), operación, ID de la fila y los cambios de cada columna con su valor viejo y nuevo.'),
      bullet('Emite el JSON al canal "table_changes" mediante pg_notify(), lo que despierta a cualquier cliente que esté escuchando ese canal.'),
      code('PERFORM pg_notify(\'table_changes\', payload::TEXT);'),

      h3('Trigger trg_my_friends_changes'),
      p('El trigger se define como AFTER (después de que la operación se confirma en la tabla) y FOR EACH ROW (se dispara una vez por cada fila modificada). Responde a INSERT, UPDATE y DELETE.'),
      code('CREATE TRIGGER trg_my_friends_changes'),
      code('AFTER INSERT OR UPDATE OR DELETE ON my_friends'),
      code('FOR EACH ROW EXECUTE FUNCTION notify_table_change();'),

      saltoP(),

      // ── 4.2 BACKEND ────────────────────────────────────
      h2('4.2 Backend (Node.js)'),

      h3('Estructura de archivos'),
      code('backend/'),
      code('├── index.js          ← Servidor principal'),
      code('├── .env              ← Variables de entorno'),
      code('└── models/'),
      code('    ├── index.js      ← Instancia Sequelize'),
      code('    └── MyFriend.js   ← Modelo de la tabla'),

      h3('models/index.js — Conexión Sequelize'),
      p('Crea y exporta una única instancia de Sequelize configurada con las credenciales del archivo .env. Todos los modelos importan esta instancia compartida para evitar múltiples conexiones a la base de datos.'),
      code('const sequelize = new Sequelize(DB_NAME, DB_USER, DB_PASSWORD,'),
      code('  { host, port, dialect: \'postgres\', logging: false });'),

      h3('models/MyFriend.js — Modelo'),
      p('Define el modelo que mapea la tabla my_friends. Con timestamps: false se le indica a Sequelize que la tabla no tiene columnas createdAt/updatedAt. El nombre de la tabla se especifica explícitamente con tableName para evitar que Sequelize pluralice o modifique el nombre.'),
      code('const MyFriend = sequelize.define(\'MyFriend\', {'),
      code('  id:     { type: DataTypes.INTEGER, primaryKey: true, autoIncrement: true },'),
      code('  name:   { type: DataTypes.STRING(100), allowNull: false },'),
      code('  gender: { type: DataTypes.STRING(20),  allowNull: false },'),
      code('}, { tableName: \'my_friends\', timestamps: false });'),

      h3('index.js — Servidor principal'),
      p('El archivo principal integra cuatro responsabilidades:'),

      p('① Express + CORS: configura el servidor HTTP y permite solicitudes desde el origen de Angular (localhost:4200).'),
      code('app.use(cors({ origin: \'http://localhost:4200\' }));'),

      p('② Socket.io: crea el servidor de WebSockets sobre el mismo servidor HTTP de Express. Esto permite que ambos protocolos (HTTP y WebSocket) compartan el mismo puerto 3000.'),
      code('const io = new Server(server, {'),
      code('  cors: { origin: \'http://localhost:4200\' }'),
      code('});'),

      p('③ REST endpoint GET /friends: utiliza Sequelize para retornar todos los registros ordenados por ID. Angular llama a este endpoint al iniciar para cargar los datos existentes en la tabla.'),
      code('app.get(\'/friends\', async (req, res) => {'),
      code('  const friends = await MyFriend.findAll({ order: [[\'id\', \'ASC\']] });'),
      code('  res.json(friends);'),
      code('});'),

      p('④ LISTEN/NOTIFY con pg.Client: se usa un cliente de la librería "pg" independiente de Sequelize. Este cliente establece una conexión persistente con Postgres y emite el comando LISTEN. Cada vez que el trigger dispara pg_notify, el evento llega al callback on("notification"), que parsea el JSON y lo reenvía a todos los clientes Angular via Socket.io.'),
      code('await pgClient.query(\'LISTEN table_changes\');'),
      code('pgClient.on(\'notification\', (msg) => {'),
      code('  const payload = JSON.parse(msg.payload);'),
      code('  io.emit(\'db_change\', payload);'),
      code('});'),

      saltoP(),

      // ── 4.3 FRONTEND ───────────────────────────────────
      h2('4.3 Frontend (Angular)'),

      h3('Estructura de archivos'),
      code('frontend/src/app/'),
      code('├── app.ts            ← Componente principal'),
      code('├── app.html          ← Template'),
      code('├── app.scss          ← Estilos'),
      code('├── app.config.ts     ← Proveedores Angular'),
      code('└── services/'),
      code('    ├── socket.service.ts   ← Wrapper Socket.io'),
      code('    └── friends.service.ts  ← Servicio HTTP'),

      h3('services/socket.service.ts'),
      p('Encapsula la conexión con Socket.io y expone un método on() que convierte los eventos del WebSocket en Observables de RxJS. Esto permite que el componente los consuma con subscribe() de forma idiomática en Angular.'),
      code('on<T>(event: string): Observable<T> {'),
      code('  return new Observable((observer) => {'),
      code('    this.socket.on(event, (data: T) => observer.next(data));'),
      code('  });'),
      code('}'),

      h3('services/friends.service.ts'),
      p('Servicio HTTP simple que llama al endpoint GET /friends del backend para obtener la lista inicial de amigos. Usa HttpClient de Angular, que se provee en app.config.ts mediante provideHttpClient().'),

      h3('app.ts — Componente principal'),
      p('El componente implementa tres comportamientos principales:'),

      bullet('Carga inicial: en ngOnInit llama a FriendsService.getAll() y almacena los datos en el array friends que alimenta la tabla de Angular Material.'),
      bullet('Escucha en tiempo real: se suscribe al evento "db_change" via SocketService. Cada evento recibido se agrega al array events (para la lista de notificaciones) y llama a applyChange() para actualizar la tabla localmente.'),
      bullet('Actualización local (applyChange): aplica el cambio directamente sobre el array en memoria sin hacer una nueva llamada HTTP. Para UPDATE modifica la fila existente, para INSERT agrega una fila, para DELETE elimina la fila.'),

      code('private applyChange(ev: DbEvent): void {'),
      code('  const idx = this.friends.findIndex(f => f.id === ev.id);'),
      code('  if (ev.operation === \'UPDATE\' && idx !== -1) {'),
      code('    if (ev.changes.name.new)   this.friends[idx].name   = ev.changes.name.new;'),
      code('    if (ev.changes.gender.new) this.friends[idx].gender = ev.changes.gender.new;'),
      code('  }'),
      code('  this.friends = [...this.friends]; // forzar re-render'),
      code('}'),

      h3('app.html — Template'),
      p('El template se divide en dos secciones principales distribuidas en un grid de dos columnas:'),
      bullet('Columna izquierda: tabla Angular Material (mat-table) que muestra id, name y gender. La fila del registro modificado se resalta con la clase highlighted-row durante 3 segundos.'),
      bullet('Columna derecha: panel de notificaciones que lista los eventos recibidos. Cada tarjeta de evento muestra: operación (con color e ícono diferente para UPDATE/INSERT/DELETE), tabla afectada, ID, valor anterior tachado en rojo y valor nuevo en verde.'),

      h3('app.scss — Estilos'),
      p('Los estilos implementan un diseño moderno tipo glassmorphism sobre un fondo de gradiente oscuro (azul-púrpura). Los puntos destacados del diseño son:'),
      bullet('Fondo: gradiente de #0f0c29 a #24243e.'),
      bullet('Cards: fondo semitransparente con backdrop-filter: blur para el efecto vidrio.'),
      bullet('Indicador LIVE: punto verde animado con pulso continuo (animación CSS keyframes).'),
      bullet('Tarjetas de evento: color de borde y encabezado diferenciado por tipo de operación (amarillo=UPDATE, verde=INSERT, rojo=DELETE).'),
      bullet('Chips de género: color rosa para Femenino, azul para Masculino.'),

      saltoP(),

      // ══════════════════════════════════════════════════════
      // 5. VIDEO
      // ══════════════════════════════════════════════════════
      h1('5. Enlace de Video de Ejecución'),

      p('El siguiente enlace contiene el video demostrativo de la ejecución completa del proyecto, donde se puede observar el flujo en tiempo real desde la ejecución del comando SQL hasta la actualización automática en la interfaz de Angular:'),

      new Paragraph({
        children: [new TextRun({ text: 'Enlace del video: ', bold: true, size: 22 }), new TextRun({ text: 'https://...........................', size: 22, color: COLOR.teal, underline: { type: UnderlineType.SINGLE } })],
        spacing: { after: 200 },
      }),

      p('Contenido demostrado en el video:'),
      bullet('Inicio del servidor Node.js y la aplicación Angular.'),
      bullet('Vista inicial de la tabla con los 5 registros cargados desde la base de datos.'),
      bullet('Ejecución del comando: UPDATE my_friends SET name = \'Raúl\' WHERE name = \'Rigoberto\';'),
      bullet('Actualización inmediata de la tabla y aparición de la tarjeta de notificación en tiempo real.'),
      bullet('Demostración de operaciones INSERT y DELETE adicionales.'),

      saltoP(),

      // ══════════════════════════════════════════════════════
      // 6. CONCLUSIONES
      // ══════════════════════════════════════════════════════
      h1('6. Conclusiones'),

      bullet('El mecanismo LISTEN/NOTIFY de PostgreSQL es una herramienta poderosa y eficiente para implementar notificaciones reactivas directamente desde la base de datos, sin requerir polling ni cambios en la lógica de negocio del backend para cada operación.'),

      bullet('La combinación de pg.Client para LISTEN y Sequelize para las consultas REST demuestra que ambas herramientas son complementarias: Sequelize simplifica el acceso a datos con su ORM, mientras que pg puro permite acceder a funcionalidades nativas de PostgreSQL que Sequelize no expone.'),

      bullet('Socket.io simplifica enormemente la comunicación bidireccional en tiempo real. Su integración con Express sobre un mismo servidor HTTP reduce la complejidad de infraestructura y su manejo automático de reconexiones lo hace robusto para entornos de producción.'),

      bullet('Angular Material proporciona componentes de interfaz accesibles y visualmente consistentes que se integran naturalmente con el sistema de diseño implementado. La tabla mat-table, en particular, facilita la gestión dinámica de datos con detección de cambios.'),

      bullet('El patrón de actualización local (applyChange) —modificar el estado en memoria en lugar de recargar datos del servidor tras cada evento— es fundamental para garantizar una experiencia de usuario fluida y minimizar el tráfico de red en aplicaciones con alta frecuencia de cambios.'),

      bullet('Este proyecto ilustra que el flujo inverso (Base de Datos → Backend → Frontend) no solo es posible sino también práctico y escalable, y abre las puertas a arquitecturas reactivas más complejas como Event Sourcing o CQRS en aplicaciones de mayor escala.'),

      new Paragraph({ spacing: { after: 400 } }),
      separador(),
      new Paragraph({
        children: [new TextRun({ text: 'Proyecto Final · Aplicaciones Web · 2026', size: 18, color: COLOR.gray })],
        alignment: AlignmentType.CENTER,
      }),

    ],
  }],
});

// ── Generar el archivo ────────────────────────────────────────
Packer.toBuffer(doc).then((buffer) => {
  fs.writeFileSync('Documentacion_ProyectoFinal.docx', buffer);
  console.log('✅  Archivo generado: Documentacion_ProyectoFinal.docx');
});
