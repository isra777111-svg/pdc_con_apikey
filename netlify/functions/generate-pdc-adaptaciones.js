require('dotenv').config();
/* =================================================================
   FUNCIÓN NETLIFY: generate-pdc-adaptaciones.js
   Genera la sección de Adaptaciones Curriculares del PDC
   ================================================================= */


exports.handler = async (event) => {
    if (event.httpMethod !== 'POST') {
        return { statusCode: 405, body: JSON.stringify({ error: 'Método no permitido' }) };
    }

    let formData;
    try {
        ({ formData } = JSON.parse(event.body));
    } catch (e) {
        return { statusCode: 400, body: JSON.stringify({ error: 'JSON inválido' }) };
    }

    const geminiKeys = [
        process.env.GEMINI_API_KEY_1,
        process.env.GEMINI_API_KEY_2,
        process.env.GEMINI_API_KEY_3,
        process.env.GEMINI_API_KEY_4,
        process.env.GEMINI_API_KEY_5
    ].filter(Boolean);

    if (geminiKeys.length === 0) {
        return { statusCode: 500, body: JSON.stringify({ error: 'API Keys de Gemini no configuradas' }) };
    }

    if (!formData.tipoAdaptacion?.trim()) {
        return {
            statusCode: 200,
            headers: { 'Content-Type': 'application/json', 'Access-Control-Allow-Origin': '*' },
            body: JSON.stringify({ content: 'No se requieren adaptaciones curriculares para el presente PDC.' })
        };
    }

    const esCurricular = formData.categoriaAdaptacion === 'curricular';

    const promptCurricular = `Eres un experto en educación inclusiva boliviana. Genera la sección de ADAPTACIONES CURRICULARES para un PDC de ${formData.area}.

Condición/estudiante: ${formData.tipoAdaptacion}
Área: ${formData.area}
Semanas: ${formData.totalSemanas}

INSTRUCCIONES:
Genera una tabla en Markdown de 1 columna y 2 filas con la siguiente estructura:
- Fila 1: Título "ADAPTACIONES CURRICULARES: ${formData.tipoAdaptacion}"
- Fila 2: Debe contener todas las actividades de adaptaciones curriculares en un solo bloque de texto, organizadas como lista de actividades generales pertinentes para la condición indicada.

Formato requerido:
- Cada actividad debe comenzar con un guion (-).
- Para separar las actividades DENTRO de la celda de la tabla, debes usar OBLIGATORIAMENTE la etiqueta HTML <br> (ejemplo: - Actividad 1 <br> - Actividad 2 <br> - Actividad 3).
- ESTÁ TOTALMENTE PROHIBIDO usar saltos de línea reales (tecla Enter o \\n) para separar las actividades, ya que esto rompe el formato de la tabla Markdown.
- Toda la lista de actividades debe generarse en una sola línea de código, separadas únicamente por los <br>.

Si hay múltiples estudiantes o condiciones, genera una tabla independiente por cada uno.
Si la condición está vacía o no es relevante, escribe solo: "No se requieren adaptaciones curriculares para el presente PDC."

Responde ÚNICAMENTE con el contenido Markdown. Sin texto adicional.`;

    const promptSignificativa = `Eres un experto en educación inclusiva boliviana. Genera adaptaciones curriculares SIGNIFICATIVAS para un PDC de ${formData.area}.

Condición/estudiante: ${formData.tipoAdaptacion}
Área: ${formData.area}
Total de semanas: ${formData.totalSemanas}

INSTRUCCIONES:
ADAPTACIONES CURRICULARES SIGNIFICATIVAS
Genera una tabla Markdown con 4 columnas:
| CONTENIDO | DISCAPACIDAD/CONDICIÓN | ADAPTACIÓN | CRITERIO DE EVALUACIÓN |

REGLAS:
1. Una fila por semana (${formData.totalSemanas} filas).
2. Columna CONTENIDO: Contenido adaptado de esa semana.
3. Columna DISCAPACIDAD/CONDICIÓN: La condición específica del estudiante.
4. Columna ADAPTACIÓN: Actividades, estrategias y recursos adaptados por semana (detallados y concretos).
5. Columna CRITERIO DE EVALUACIÓN: UN SOLO criterio general (solo en la primera fila) con dimensiones SER, SABER y HACER. El resto vacío.

Si hay múltiples estudiantes, añade una fila por cada uno.
Responde ÚNICAMENTE con la tabla Markdown. Sin texto adicional.`;

    const prompt = esCurricular ? promptCurricular : promptSignificativa;

    try {
        let contentResponse = '';
        let geminiError = null;

        // 1. Intentar con las llaves de Gemini secuencialmente
        for (const apiKey of geminiKeys) {
            try {
                const responseGemini = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${apiKey}`, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({
                        contents: [{ parts: [{ text: prompt }] }],
                        generationConfig: { temperature: 0.2, maxOutputTokens: 8192 }
                    })
                });

                if (!responseGemini.ok) {
                    const errorText = await responseGemini.text();
                    throw new Error(`Error API Gemini: ${responseGemini.status} ${errorText}`);
                }

                const dataGemini = await responseGemini.json();
                contentResponse = dataGemini?.candidates?.[0]?.content?.parts?.[0]?.text || '';
                if (!contentResponse) throw new Error('Respuesta vacía de Gemini');

                // Si tiene éxito con esta llave, salir del bucle
                geminiError = null;
                break;
            } catch (error) {
                geminiError = error;
                console.warn(`[generate-pdc-adaptaciones] Falló clave Gemini, intentando siguiente... Error:`, error.message);
            }
        }

        // 2. Fallback a Groq si Gemini falló
        if (geminiError) {
            const groqKeys = [
                process.env.GROQ_API_KEY_1,
                process.env.GROQ_API_KEY_2,
                process.env.GROQ_API_KEY_3,
                process.env.GROQ_API_KEY_4,
                process.env.GROQ_API_KEY_5,
                process.env.GROQ_API_KEY_6,
                process.env.GROQ_API_KEY_7,
                process.env.GROQ_API_KEY_8
            ].filter(Boolean);

            if (groqKeys.length === 0) {
                throw new Error(`Falló Gemini y no hay claves de Groq configuradas. Error original Gemini: ${geminiError.message}`);
            }

            let groqError = null;
            for (const groqKey of groqKeys) {
                try {
                    const responseGroq = await fetch('https://api.groq.com/openai/v1/chat/completions', {
                        method: 'POST',
                        headers: {
                            'Content-Type': 'application/json',
                            'Authorization': `Bearer ${groqKey}`
                        },
                        body: JSON.stringify({
                            model: 'llama-3.3-70b-versatile',
                            messages: [{ role: 'user', content: prompt }],
                            temperature: 0.2
                        })
                    });

                    if (!responseGroq.ok) {
                        const errorText = await responseGroq.text();
                        throw new Error(`Error API Groq: ${responseGroq.status} ${errorText}`);
                    }

                    const dataGroq = await responseGroq.json();
                    contentResponse = dataGroq?.choices?.[0]?.message?.content || '';
                    if (!contentResponse) throw new Error('Respuesta vacía de Groq');

                    console.log('[generate-pdc-adaptaciones] Respuesta exitosa de Groq tras fallback.');
                    groqError = null;
                    break;
                } catch (error) {
                    groqError = error;
                    console.warn(`[generate-pdc-adaptaciones] Falló clave Groq, intentando siguiente... Error:`, error.message);
                }
            }

            if (groqError) {
                throw new Error(`Fallaron todas las claves de Groq. Último error: ${groqError.message}. Fallo original Gemini: ${geminiError.message}`);
            }
        }

        return {
            statusCode: 200,
            headers: { 'Content-Type': 'application/json', 'Access-Control-Allow-Origin': '*' },
            body: JSON.stringify({ 
                content: contentResponse.replace(/```markdown/gi, '').replace(/```/g, '').trim(),
                provider: geminiError ? 'Groq' : 'Gemini'
            })
        };
    } catch (error) {
        console.error('[generate-pdc-adaptaciones] Error en generación con IA:', error);
        return {
            statusCode: 500,
            headers: { 'Access-Control-Allow-Origin': '*' },
            body: JSON.stringify({ error: 'Error al contactar IA (Gemini y Groq fallaron)', details: error.message })
        };
    }
};
