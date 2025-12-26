import { Injectable } from '@angular/core';
import { GoogleGenAI, Type } from "@google/genai";

@Injectable({
  providedIn: 'root'
})
export class GeminiService {
  private ai: GoogleGenAI;

  constructor() {
    let key = '';
    try {
      // Safe access to process.env for different environments
      // We check typeof process first to avoid ReferenceError in strict browser contexts
      if (typeof process !== 'undefined' && process.env && process.env['API_KEY']) {
        key = process.env['API_KEY'];
      }
    } catch (e) {
      console.warn('Environment variable process.env.API_KEY access failed', e);
    }
    this.ai = new GoogleGenAI({ apiKey: key });
  }

  async analyzeAndCleanData(dataSample: any): Promise<string> {
    const prompt = `
      Actúa como un Auditor de Calidad de Datos Senior.
      
      CONTEXTO:
      El usuario ha cargado un archivo Excel. El sistema ya ha realizado una limpieza automática preliminar (eliminando filas vacías y duplicados exactos).
      Tu tarea es analizar el CONTENIDO de los datos y generar un informe detallado.
      
      IMPORTANTE:
      Este texto que generes será el "Prefacio" o "Análisis Ejecutivo" de un documento Word más grande.
      Al final de este documento, el sistema adjuntará automáticamente TODAS LAS TABLAS DE DATOS COMPLETAS (todas las filas y columnas) en un Anexo.
      Puedes hacer referencia a ese anexo en tu texto.

      DATOS DE MUESTRA (Primeras filas de cada hoja ya limpia para que entiendas el contexto):
      ${JSON.stringify(dataSample).substring(0, 30000)} 
      
      TAREA:
      Genera el cuerpo del INFORME DE AUDITORÍA en formato HTML optimizado para Word.

      REGLAS DE FORMATO HTML:
      1. Usa estilos inline (style="...") para todo el formato.
      2. Usa fuentes profesionales (Arial, sans-serif).
      3. Títulos en color azul oscuro (#2E4053), Subtítulos en azul medio (#2874A6).
      4. Tablas con bordes colapsados (border-collapse: collapse; border: 1px solid #ccc;).

      CONTENIDO DEL REPORTE:
      1. Título: "Informe de Auditoría y Depuración de Datos"
      2. **Resumen Ejecutivo**: Explica el propósito aparente de la base de datos (Ej: "Registro de ventas minoristas...").
      3. **Diagnóstico por Hoja**:
         - Para cada hoja, lista las columnas detectadas.
         - Sugiere el tipo de dato correcto.
         - Identifica problemas de calidad en la muestra.
      4. **Acciones de Depuración Realizadas**:
         - Menciona la limpieza automática (vacíos/duplicados).
      5. **Recomendaciones Adicionales**:
         - ¿Qué más debería corregir el usuario?
      6. **Modelo de Datos Sugerido**:
         - Breve descripción de relaciones.
      
      NOTA FINAL: Cierra el reporte invitando al usuario a revisar el "Anexo de Datos Completos" que se encuentra al final del documento.

      Devuelve SOLO el código HTML del cuerpo del reporte (sin etiquetas <html> o <body> envolventes).
    `;

    try {
      const response = await this.ai.models.generateContent({
        model: 'gemini-2.5-flash',
        contents: prompt,
      });
      return response.text || '<p>No se pudo generar el análisis.</p>';
    } catch (error) {
      console.error('Error in Gemini analysis:', error);
      return '<p style="color:red; font-weight:bold;">Error al contactar con la IA. Verifique su API Key e intente nuevamente.</p>';
    }
  }

  async generateDatabaseModel(dataSample: any): Promise<string> {
    const prompt = `
      Genera un Diagrama Entidad-Relación (ERD) en formato Mermaid.js basado en estas hojas de Excel:
      ${JSON.stringify(dataSample).substring(0, 20000)}

      REGLAS:
      1. Usa sintaxis 'erDiagram' estrictamente.
      2. Identifica entidades basadas en los nombres de las hojas o el contenido.
      3. Infiere relaciones basadas en nombres de columnas comunes (IDs, FKs).
      4. Formato de atributos: tipo Nombre
      5. NO uses espacios en nombres de entidades (usa _ o CamelCase).
      6. MANTÉN TODO EL CONTENIDO EN ESPAÑOL. 
         - Si las tablas se llaman "Users", cámbialo a "USUARIOS" si es obvio. 
         - Si las tablas ya están en español (ej. "Ventas"), MANTENLO en español.
         - Las etiquetas de las relaciones deben ser verbos en español (ej: "contiene", "pertenece_a", "realiza").
      7. Devuelve SOLO el código mermaid. SIN bloques markdown. NO \`\`\`.
      
      INSTRUCCIÓN DE DISEÑO CRÍTICA:
      - Intenta estructurarlo como un **MODELO ESTRELLA (STAR SCHEMA)** si es posible.
      - Identifica la tabla central de **HECHOS** (transacciones, eventos, registros principales).
      - Identifica tablas de **DIMENSIONES** (usuarios, productos, tiempo, lugares, servicios).
      - Si un esquema de estrella no encaja, usa un modelo relacional normalizado pero claro.
      
      Ejemplo de formato de salida:
      erDiagram
          HECHO_VENTAS ||--o{ DIM_CLIENTE : compra
          HECHO_VENTAS ||--o{ DIM_PRODUCTO : contiene
          DIM_CLIENTE {
              string nombre
              string correo
          }
    `;

    try {
      const response = await this.ai.models.generateContent({
        model: 'gemini-2.5-flash',
        contents: prompt,
      });
      let text = response.text || '';
      // Clean up markdown code blocks if Gemini adds them
      text = text.replace(/```mermaid/g, '').replace(/```/g, '').trim();
      return text;
    } catch (error) {
      console.error('Error generating model:', error);
      return '';
    }
  }
}