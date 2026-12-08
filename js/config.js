// =====================================================================
//  CONFIGURACIÓN — Testigos Liverpool
//  Llena CLIENT_ID, API_KEY y DATA_FILE_ID siguiendo docs/PUESTA_EN_MARCHA.md
// =====================================================================

const BASE = {
  // ID de cliente OAuth (Google Cloud → Credenciales → ID de cliente de OAuth 2.0)
  CLIENT_ID: '1089975256178-5s14pbnmvbi08pu6e6j8uu79cf7o2ntk.apps.googleusercontent.com',

  // Clave de API (Google Cloud → Credenciales → Clave de API). Solo sirve para
  // que cualquiera con el link vea el panel sin iniciar sesión.
  API_KEY: 'AIzaSyBEoIQNOP1Aqp7pxOQL2wvfenxvs-9FRZo',

  // ID del archivo testigos-data.json. Lo muestra la pantalla "Configuración"
  // después de crear las carpetas del sistema.
  DATA_FILE_ID: '1iXU0gTrh1SCxrA4PKQhJ_aLY2jjS9kIS',

  // Única cuenta que puede dar de alta campañas, aprobar fotos y registrar shots.
  ADMIN_EMAIL: 'armandobollasism@gmail.com',

  ROOT_FOLDER_NAME: 'Testigos Liverpool',
  SYSTEM_FOLDER_NAME: 'Testigos Liverpool · Sistema',
  DATA_FILE_NAME: 'testigos-data.json',
  CATALOG_FILE_NAME: 'catalogo-admira.json',
  TEMPLATE_FILE_NAME: 'plantilla-testigos.pptx',

  UMBRAL_1: 0.30, // 1er shot: 30 % o más
  UMBRAL_2: 0.75, // 2º shot: más de 75 %

  DRIVE_API: 'https://www.googleapis.com/drive/v3',
  UPLOAD_API: 'https://www.googleapis.com/upload/drive/v3',
  SCOPES: 'https://www.googleapis.com/auth/drive',
};

// Las pruebas automáticas pueden sobreescribir valores con window.__TESTIGOS_CONFIG
export const CONFIG = Object.assign({}, BASE, (typeof window !== 'undefined' && window.__TESTIGOS_CONFIG) || {});
