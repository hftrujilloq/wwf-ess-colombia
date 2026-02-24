import streamlit as st
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from io import BytesIO
import datetime

# Configuración de la página
st.set_page_config(
    page_title="Generador de Cláusulas ESS - WWF Colombia",
    page_icon="🐼",
    layout="wide",
    initial_sidebar_state="expanded"
)

# CSS personalizado para mejor apariencia
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #006400;
        text-align: center;
        margin-bottom: 1rem;
    }
    .sub-header {
        font-size: 1.2rem;
        color: #555;
        text-align: center;
        margin-bottom: 2rem;
    }
    .section-header {
        background-color: #f0f8ff;
        padding: 10px;
        border-radius: 5px;
        border-left: 5px solid #006400;
        margin-top: 20px;
        margin-bottom: 10px;
        font-weight: bold;
        font-size: 1.2rem;
    }
    .clause-box {
        background-color: #f9f9f9;
        padding: 15px;
        border-radius: 5px;
        border: 1px solid #ddd;
        margin: 10px 0;
    }
    .info-box {
        background-color: #e6f3ff;
        padding: 15px;
        border-radius: 5px;
        border-left: 5px solid #0066cc;
        margin-bottom: 20px;
    }
    .stButton>button {
        background-color: #006400;
        color: white;
        font-weight: bold;
        padding: 10px 24px;
        border-radius: 5px;
    }
    .stButton>button:hover {
        background-color: #004d00;
    }
</style>
""", unsafe_allow_html=True)

# Diccionario completo de cláusulas extraídas de la Matriz de Decisión
CLAUSULAS = {
    # Cláusulas Marco (siempre que exista cualquier activador)
    "ESS-00": {
        "titulo": "ESS-00. Definiciones",
        "texto": """Para efectos del presente Contrato, se entenderá por:

(a) ESSF/Salvaguardas WWF: el Marco, políticas, estándares, guías, procedimientos y herramientas de salvaguardas ambientales y sociales adoptados por WWF y/o WWF Colombia, vigentes al momento de la ejecución del Contrato, incluyendo sus actualizaciones razonables notificadas por WWF Colombia.

(b) Actores Relevantes: comunidades, organizaciones, autoridades, grupos étnicos, población vulnerable, aliados, beneficiarios, terceros y demás partes que puedan verse afectadas o involucradas por el Objeto Contractual.

(c) Incidente relacionado con salvaguardas sociales y ambientales: cualquier evento, situación, amenaza, afectación o denuncia que pueda implicar (i) daño o riesgo de daño a personas/comunidades, (ii) vulneración de derechos, (iii) conflicto social, (iv) impacto ambiental relevante, (v) riesgo de seguridad, (vi) violencia basada en género (VBG), acoso, explotación o abuso sexual, (vii) afectación a patrimonio cultural, o (viii) riesgo reputacional material para WWF.

(d) Mecanismo de Quejas y Reclamos (MQyR): conjunto de canales, reglas y procedimientos definidos por WWF Colombia para recibir, registrar, tramitar, responder y cerrar quejas y reclamos relacionados con el Objeto Contractual."""
    },
    "ESS-01": {
        "titulo": "ESS-01. Obligación general de cumplimiento de Salvaguardas",
        "texto": """LA PERSONA CONTRATADA se obliga a ejecutar el Objeto Contractual en estricta conformidad con el ESSF/Salvaguardas WWF aplicables al Contrato, bajo los principios de prevención del daño, debida diligencia reforzada, respeto y garantía de los derechos humanos reconocidos en la Constitución Política de Colombia, el bloque de constitucionalidad, los tratados internacionales ratificados por el Estado colombiano, el enfoque diferencial, la interculturalidad y el principio de "no causar daño". 

Esta obligación constituye un estándar mínimo exigible de resultado y de conducta, verificable respecto de: (i) la conducta profesional y el relacionamiento con Actores Relevantes; (ii) el respeto de rutas, protocolos y decisiones institucionales definidas por WWF Colombia; (iii) la adopción de medidas preventivas razonables cuando el contexto lo exija; y (iv) el reporte oportuno de Incidentes en el marco de salvaguardas sociales y ambientales. 

El incumplimiento de esta cláusula se considerará incumplimiento grave para efectos de terminación y demás remedios contractuales."""
    },
    "ESS-02": {
        "titulo": "ESS-02. No exoneración y prevalencia",
        "texto": """La existencia de instrucciones técnicas, acompañamiento o supervisión por parte de WWF Colombia no exonera a LA PERSONA CONTRATADA de sus obligaciones relacionadas con las salvaguardas sociales y ambientales. 

En caso de contradicción entre el Contrato y cualquier práctica, comunicación o instrucción informal, prevalecerán el Contrato y los Anexos de salvaguardas sociales y ambientales. 

En caso de contradicción entre el Contrato y el Marco de Salvaguardas Sociales y Ambientales, prevalecerá el estándar que resulte más protector para las personas, comunidades y el ambiente, siempre que sea razonable y proporcional al Objeto Contractual."""
    },
    "ESS-03": {
        "titulo": "ESS-03. Cadena de cumplimiento (subcontratación y terceros)",
        "texto": """LA PERSONA CONTRATADA no podrá subcontratar actividades que impliquen interacción con Actores Relevantes, levantamiento de información sensible, o actividades en territorio, sin autorización previa y escrita de WWF Colombia. 

En todo caso, cualquier subcontratista o tercero deberá quedar vinculado por obligaciones equivalentes o superiores a las previstas en el presente régimen de salvaguardas sociales y ambientales, siendo LA PERSONA CONTRATADA solidariamente responsable frente a WWF Colombia por sus actuaciones u omisiones."""
    },
    "ESS-10": {
        "titulo": "ESS-10. Reporte de Incidentes",
        "texto": """LA PERSONA CONTRATADA deberá notificar a WWF Colombia, por el canal designado, cualquier Incidente relacionado con las salvaguardas sociales y ambientales de manera inmediata y, en todo caso, dentro de las veinticuatro (24) horas siguientes a su conocimiento. 

La notificación deberá incluir, como mínimo, la fecha, lugar, descripción objetiva de los hechos, actores involucrados (sin exponer datos sensibles cuando exista riesgo), medidas iniciales adoptadas y la necesidad de apoyo institucional. 

Esta obligación se entiende sin perjuicio de las obligaciones legales de denuncia que resulten aplicables conforme al ordenamiento jurídico colombiano. La omisión del reporte oportuno se considerará incumplimiento grave."""
    },
    "ESS-11": {
        "titulo": "ESS-11. Deber de cooperación y medidas correctivas",
        "texto": """Ante un Incidente relacionado con las salvaguardas sociales y ambientales o una queja relevante, LA PERSONA CONTRATADA deberá: 
(i) cooperar de buena fe con las acciones de verificación y gestión de WWF Colombia, 
(ii) conservar y entregar información relevante bajo estándares de confidencialidad, 
(iii) abstenerse de realizar indagaciones que revictimicen o pongan en riesgo a denunciantes o comunidades, y 
(iv) implementar de manera diligente medidas correctivas o preventivas razonables que WWF Colombia defina o apruebe por escrito."""
    },
    "ESS-12": {
        "titulo": "ESS-12. Medidas cautelares y suspensión preventiva",
        "texto": """WWF Colombia podrá ordenar la suspensión temporal de actividades específicas cuando existan indicios razonables de riesgo inminente o material para personas, comunidades o el ambiente, o cuando sea necesario para la adecuada gestión de un Incidente relacionado con las salvaguardas sociales y ambientales. 

LA PERSONA CONTRATADA acatará dicha orden y ajustará su plan de trabajo sin que ello implique, por sí mismo, reconocimiento de responsabilidad de WWF."""
    },
    # Paquete A-SE: Interacción con comunidades
    "SE-01": {
        "titulo": "SE-01. Estándar de conducta y relacionamiento",
        "texto": """En toda interacción con Actores Relevantes, LA PERSONA CONTRATADA deberá actuar con respeto, diligencia, transparencia y sensibilidad cultural, de conformidad con el derecho fundamental a la participación, la información y la consulta cuando resulte aplicable, absteniéndose de: 
(i) prometer beneficios, compensaciones o resultados no autorizados; 
(ii) inducir decisiones mediante presión, manipulación o aprovechamiento de situaciones de vulnerabilidad; 
(iii) emitir mensajes que estigmaticen, desinformen o incrementen riesgos sociales o de seguridad; 
(iv) realizar registros audiovisuales sin consentimiento informado; e 
(v) interferir con estructuras de gobernanza comunitaria o autoridades legítimas."""
    },
    "SE-02": {
        "titulo": "SE-02. Información veraz, consentimiento y gestión de expectativas",
        "texto": """LA PERSONA CONTRATADA deberá comunicar de manera clara y veraz el propósito de su actividad, el alcance de la consultoría y los límites de su rol, evitando generar expectativas indebidas. 

Cuando corresponda, obtendrá consentimiento informado para entrevistas, registros, uso de datos y divulgación de información, conforme a los Anexos aplicables."""
    },
    "SE-03": {
        "titulo": "SE-03. Evidencias mínimas y trazabilidad",
        "texto": """Cuando el Objeto Contractual incluya talleres, reuniones, socializaciones o trabajo de campo, LA PERSONA CONTRATADA deberá producir y entregar evidencias mínimas verificables, tales como actas, listados de asistencia cuando sea seguro hacerlo, acuerdos, memorias y productos. 

Si por razones de seguridad o sensibilidad cultural no procede la recolección de nombres o firmas, deberá dejarse constancia de la medida adoptada y su justificación."""
    },
    # Paquete A-GM: Mecanismo de Quejas
    "GM-01": {
        "titulo": "GM-01. Reconocimiento del MQyR y obligación de no interferencia",
        "texto": """LA PERSONA CONTRATADA reconoce el MQyR definido por WWF Colombia y se obliga a: 
(i) no obstaculizar su acceso o uso; 
(ii) abstenerse de desincentivar, condicionar o "negociar por fuera" la presentación de quejas; 
(iii) informar a Actores Relevantes, de forma culturalmente adecuada, sobre los canales disponibles cuando su rol implique interacción territorial o comunitaria."""
    },
    "GM-02": {
        "titulo": "GM-02. Confidencialidad reforzada, anonimato y protección",
        "texto": """LA PERSONA CONTRATADA deberá tratar como información sensible cualquier dato relativo a quejas, denunciantes, hechos, testimonios o medidas internas, aplicando confidencialidad estricta y el principio de "necesidad de saber". 

Cuando el MQyR admita quejas anónimas, LA PERSONA CONTRATADA respetará el anonimato y se abstendrá de acciones dirigidas a identificar denunciantes."""
    },
    "GM-03": {
        "titulo": "GM-03. Prohibición absoluta de represalias",
        "texto": """Se prohíbe de manera absoluta toda forma de represalia, amenaza, intimidación, estigmatización, discriminación o afectación adversa contra cualquier persona u organización que presente una queja, denuncia o coopere con la gestión del Mecanismo de Quejas y Reclamos, incluyendo aquellas prohibidas por el derecho laboral, disciplinario, penal o constitucional colombiano. 

Esta obligación se extiende a subcontratistas, colaboradores o terceros vinculados por LA PERSONA CONTRATADA, quien responderá solidariamente por su cumplimiento."""
    },
    "GM-04": {
        "titulo": "GM-04. Remisión formal y registro",
        "texto": """Cuando LA PERSONA CONTRATADA reciba una queja relacionada con el Objeto Contractual, deberá 
(i) remitirla sin dilación al canal oficial definido por WWF Colombia, 
(ii) abstenerse de "resolver informalmente" asuntos sensibles sin autorización, y 
(iii) registrar la remisión con fecha y evidencia mínima, preservando confidencialidad."""
    },
    # Paquete A-IP: Pueblos Indígenas
    "IP-01": {
        "titulo": "IP-01. Respeto a derechos colectivos y autoridades",
        "texto": """Cuando el Contrato se ejecute con participación o potencial afectación de Pueblos Indígenas, LA PERSONA CONTRATADA deberá respetar su autonomía, autoridades legítimas, normas propias, estructuras de representación, usos y costumbres, y abstenerse de fragmentar deliberadamente procesos colectivos mediante acuerdos individuales o interlocuciones no autorizadas por las autoridades."""
    },
    "IP-02": {
        "titulo": "IP-02. CLPI/FPIC y límites operativos",
        "texto": """Cuando aplique el Consentimiento Libre, Previo e Informado (CLPI/FPIC), conforme a los criterios definidos por WWF Colombia, la jurisprudencia de la Corte Constitucional colombiana y los estándares internacionales reconocidos por el Estado colombiano, LA PERSONA CONTRATADA no podrá: 
(i) iniciar actividades sustantivas en territorio; 
(ii) levantar información sensible o conocimiento tradicional; 
(iii) difundir información del proceso; ni 
(iv) promover decisiones o acuerdos, sin que WWF Colombia haya definido y aprobado por escrito la ruta CLPI/FPIC y los soportes requeridos. 

Cualquier actuación contraria se considerará incumplimiento grave."""
    },
    "IP-03": {
        "titulo": "IP-03. Conocimiento tradicional y propiedad intelectual",
        "texto": """El uso de conocimiento tradicional o información culturalmente sensible requerirá autorización expresa según la ruta CLPI/FPIC y condiciones de uso acordadas. 

LA PERSONA CONTRATADA reconoce que la captura, reproducción o divulgación de este conocimiento sin autorización puede generar daños irreparables y se obliga a no hacerlo, incluso después de la terminación del Contrato."""
    },
    # Paquete A-CHSS: Seguridad
    "SEC-01": {
        "titulo": "SEC-01. Protocolo de seguridad obligatorio",
        "texto": """Si el Contrato implica actividades en territorio o contexto de riesgo, LA PERSONA CONTRATADA deberá cumplir el protocolo de seguridad y desplazamientos definido por WWF Colombia, incluyendo comunicaciones, rutas, contingencias y restricciones. 

El incumplimiento habilita a WWF Colombia a suspender actividades y, si procede, terminar el Contrato."""
    },
    "SEC-02": {
        "titulo": "SEC-02. Deber de 'no exposición' y gestión del riesgo",
        "texto": """LA PERSONA CONTRATADA implementará medidas de "no exposición" para no incrementar riesgos de seguridad para comunidades, líderes, personal o para sí misma. 

Queda prohibido divulgar información (incluyendo ubicación, nombres, fotografías, listados o acuerdos) cuando ello incremente riesgos. 

Ante variación del contexto, deberá solicitar instrucciones y ajustar actividades."""
    },
    "SEC-03": {
        "titulo": "SEC-03. Neutralidad operacional y prohibiciones",
        "texto": """LA PERSONA CONTRATADA se abstendrá de realizar acuerdos de seguridad, pagos, favores, gestiones o coordinaciones con actores que puedan comprometer la independencia, la neutralidad operacional o la seguridad de WWF, de las comunidades o de otros actores, en concordancia con los principios de neutralidad, independencia y acción sin daño aplicables a organizaciones de conservación y acción territorial. 

Cualquier requerimiento de "permiso", presión o condicionamiento deberá ser reportado de inmediato como Incidente relacionado con las salvaguardas sociales y ambientales."""
    },
    # Paquete A-GBV: Violencia Basada en Género
    "GBV-01": {
        "titulo": "GBV-01. Estándar de conducta y cero tolerancia",
        "texto": """LA PERSONA CONTRATADA se obliga a mantener un estándar de conducta profesional de cero tolerancia frente a acoso, hostigamiento, explotación o abuso sexual, o cualquier forma de VBG, discriminación o trato degradante. 

Esta obligación aplica en interacciones laborales, comunitarias y con terceros."""
    },
    "GBV-02": {
        "titulo": "GBV-02. Manejo de reportes: confidencialidad y remisión",
        "texto": """Ante cualquier reporte, sospecha o indicio de violencia basada en género, acoso, explotación o abuso sexual, LA PERSONA CONTRATADA deberá: 
(i) preservar la confidencialidad y la seguridad de la persona afectada; 
(ii) abstenerse de realizar indagaciones por cuenta propia; y 
(iii) remitir de inmediato el caso por los canales internos definidos por WWF Colombia, sin perjuicio de las rutas institucionales y legales de protección a víctimas previstas en la legislación colombiana. 

El incumplimiento de esta obligación se considerará grave."""
    },
    # Paquete A-VD: Enfoque Diferencial
    "VD-01": {
        "titulo": "VD-01. Aplicación obligatoria del enfoque diferencial",
        "texto": """Cuando el Contrato involucre, directa o indirectamente, a personas o comunidades indígenas, afrodescendientes, campesinas en condición de vulnerabilidad, víctimas del conflicto armado, personas desplazadas, mujeres rurales, personas mayores, personas con discapacidad u otros sujetos de especial protección constitucional, LA PERSONA CONTRATADA se obliga a incorporar y aplicar enfoque diferencial en la ejecución del Objeto Contractual, como estándar mínimo exigible de conducta y resultado. 

Dicho enfoque comprende, como mínimo: 
(i) trato digno y no discriminación; 
(ii) adecuación cultural y territorial de metodologías; 
(iii) accesibilidad razonable; 
(iv) respeto por dinámicas comunitarias, autoridades legítimas y contextos locales; y 
(v) adopción de medidas específicas orientadas a prevenir impactos desproporcionados o agravamiento de condiciones de vulnerabilidad. 

Esta obligación se rige por el principio de diligencia reforzada y será verificable respecto de la planeación, ejecución y productos del Contrato."""
    },
    "VD-02": {
        "titulo": "VD-02. Prohibición de instrumentalización de la vulnerabilidad",
        "texto": """LA PERSONA CONTRATADA deberá abstenerse de utilizar, aprovechar o instrumentalizar condiciones de vulnerabilidad social, económica, cultural o territorial para facilitar la ejecución del Contrato, recolectar información, inducir decisiones o acelerar procesos. 

Igualmente, se obliga a evitar cualquier actuación que pueda profundizar desigualdades existentes, generar dependencia indebida, fragmentar procesos colectivos o incrementar riesgos sociales o de seguridad. 

Toda situación que evidencie afectación diferencial deberá ser reportada como Incidente relacionado con las salvaguardas sociales y ambientales conforme las reglas que apliquen para el caso."""
    },
    "VD-03": {
        "titulo": "VD-03. Ajustes metodológicos razonables",
        "texto": """Cuando resulte aplicable el enfoque diferencial, LA PERSONA CONTRATADA deberá implementar ajustes metodológicos razonables, tales como adaptación de lenguajes, tiempos, espacios, herramientas de participación o acompañamiento comunitario, de acuerdo con el contexto específico. 

La adopción de dichas medidas deberá quedar reflejada, al menos de forma sumaria, en los productos contractuales o informes de avance. 

WWF Colombia podrá requerir evidencia razonable del cumplimiento de esta obligación como parte del seguimiento de las salvaguardas sociales y ambientales."""
    },
    # Paquete A-DATA: Datos sensibles
    "DATA-01": {
        "titulo": "DATA-01. Confidencialidad y clasificación de información",
        "texto": """LA PERSONA CONTRATADA guardará reserva y confidencialidad sobre toda información no pública a la que tenga acceso por razón del Contrato, incluyendo información comunitaria, datos personales, información de seguridad, quejas, hallazgos y documentos internos. 

Esta obligación subsiste por un término mínimo de cinco (5) años posteriores a la terminación, o el máximo permitido por la ley cuando aplique."""
    },
    "DATA-02": {
        "titulo": "DATA-02. Datos personales y bases legales",
        "texto": """Cuando se recolecten o traten datos personales en el marco del Contrato, LA PERSONA CONTRATADA actuará como encargado del tratamiento, o en el rol que WWF Colombia defina, y se obligará a: 
(i) recolectar únicamente la información estrictamente necesaria; 
(ii) obtener las autorizaciones correspondientes cuando proceda; 
(iii) aplicar medidas técnicas, humanas y administrativas de seguridad; 
(iv) no transferir información a terceros sin autorización previa y escrita; y 
(v) devolver o destruir la información conforme a las instrucciones de WWF Colombia al cierre del Contrato, todo ello de conformidad con la Ley 1581 de 2012, el Decreto 1377 de 2013 y las normas que los modifiquen o sustituyan."""
    },
    "DATA-03": {
        "titulo": "DATA-03. Uso de imagen, audio y testimonios",
        "texto": """Queda prohibida la divulgación de imágenes, audios, nombres, ubicaciones o testimonios de Actores Relevantes sin autorización expresa y evaluación de riesgo. 

Cuando se autorice, deberá constar soporte de consentimiento y reglas de anonimización, según el Anexo aplicable."""
    },
    # Paquete A-CH: Patrimonio Cultural
    "CH-01": {
        "titulo": "CH-01. Hallazgos fortuitos y respeto cultural",
        "texto": """Ante cualquier hallazgo arqueológico, funerario, o elemento de valor cultural, o ante indicios de afectación a sitios sagrados o culturalmente significativos, LA PERSONA CONTRATADA deberá: 
(i) suspender inmediatamente la actividad relacionada; 
(ii) asegurar el área en la medida de lo posible sin manipulación; 
(iii) notificar a WWF Colombia dentro de las veinticuatro (24) horas siguientes; y 
(iv) acatar el procedimiento institucional definido por WWF Colombia, sin perjuicio de las obligaciones de reporte a las autoridades competentes cuando la ley lo exija."""
    },
    # Paquete A-LH: Medios de Vida
    "LH-01": {
        "titulo": "LH-01. Prohibición de restricciones sin evaluación",
        "texto": """LA PERSONA CONTRATADA no podrá diseñar, recomendar ni implementar medidas que impliquen restricciones de acceso a recursos, afectación a medios de vida, desplazamiento económico, pérdida de ingresos o cambios en reglas de uso territorial, sin que WWF Colombia haya realizado la debida diligencia social y ambiental correspondiente y lo haya aprobado por escrito, garantizando en todo caso el principio de no regresividad en materia de derechos sociales. 

Cualquier riesgo de este tipo deberá ser reportado como Incidente relacionado con las salvaguardas sociales y ambientales."""
    },
    # Paquete A-PM: Plagas
    "PM-01": {
        "titulo": "PM-01. Manejo Integrado de Plagas",
        "texto": """Si el Objeto Contractual involucra prácticas productivas con control de plagas, LA PERSONA CONTRATADA aplicará Manejo Integrado de Plagas (MIP), priorizando alternativas preventivas y no químicas. 

Cualquier recomendación o uso de insumos deberá cumplir 
(i) capacitación, 
(ii) EPP, 
(iii) almacenamiento y disposición segura, 
(iv) prohibiciones internas aplicables, y 
(v) evidencia verificable."""
    },
    # Remedios (siempre incluidos)
    "R-01": {
        "titulo": "R-01. Incumplimiento grave y terminación",
        "texto": """Constituyen incumplimiento grave: 
(i) violación a la prohibición de represalias, 
(ii) omisión de reporte de Incidente relacionado con las salvaguardas sociales y ambientales, 
(iii) obstrucción del MQyR, 
(iv) actos de acoso/SEA/SH o VBG, 
(v) actuación en contexto indígena contrariando CLPI/FPIC, 
(vi) divulgación de información sensible que incremente riesgos, 
(vii) subcontratación no autorizada en actividades críticas. 

WWF Colombia podrá terminar unilateralmente el Contrato por justa causa, sin perjuicio de otras acciones."""
    },
    "R-02": {
        "titulo": "R-02. Indemnidad",
        "texto": """LA PERSONA CONTRATADA mantendrá indemne a WWF Colombia frente a reclamaciones, sanciones, daños y costos (incluyendo honorarios razonables) derivados de su incumplimiento de obligaciones relacionadas con las salvaguardas sociales y ambientales o de actuaciones/omisiones de sus subcontratistas o dependientes."""
    },
    "R-03": {
        "titulo": "R-03. Auditoría y verificación",
        "texto": """WWF Colombia podrá solicitar evidencias razonables de cumplimiento de las salvaguardas sociales y ambientales (actas, reportes, soportes de consentimiento, registros de socialización del MQyR, etc.). 

LA PERSONA CONTRATADA deberá entregarlas dentro de plazos razonables, preservando confidencialidad y seguridad."""
    }
}

# Mapeo de preguntas a activadores y cláusulas
MAPEO_PREGUNTAS = {
    "A1": {"activador": "A-SE", "clausulas": ["SE-01", "SE-02", "SE-03"], "descripcion": "Interacción con comunidades"},
    "A2": {"activador": "A-SE", "clausulas": ["SE-01", "SE-02", "SE-03"], "descripcion": "Actividades en territorio"},
    "A3": {"activador": "A-LH", "clausulas": ["LH-01"], "descripcion": "Afectación a medios de vida"},
    "A4": {"activador": "A-DATA", "clausulas": ["DATA-01", "DATA-02", "DATA-03"], "descripcion": "Datos sensibles"},
    "A5": {"activador": "A-PM", "clausulas": ["PM-01"], "descripcion": "Manejo de plagas"},
    "A6": {"activador": "A-CHSS", "clausulas": ["SEC-01", "SEC-02", "SEC-03"], "descripcion": "Riesgo de seguridad"},
    "A7": {"activador": "A-CH", "clausulas": ["CH-01"], "descripcion": "Patrimonio cultural"},
    "B1": {"activador": "A-VD", "clausulas": ["VD-01", "VD-02", "VD-03"], "descripcion": "Enfoque diferencial"},
    "B2": {"activador": "A-GBV", "clausulas": ["GBV-01", "GBV-02"], "descripcion": "VBG/Población vulnerable"},
    "B3": {"activador": "A-DATA", "clausulas": ["DATA-01", "DATA-02", "DATA-03"], "descripcion": "Manejo de información sensible"},
    "C1": {"activador": "A-IP", "clausulas": ["IP-01", "IP-02", "IP-03"], "descripcion": "Pueblos Indígenas"},
    "C2": {"activador": "A-CHSS", "clausulas": ["SEC-01", "SEC-02", "SEC-03"], "descripcion": "Conflicto armado"},
    "C3": {"activador": "A-GM", "clausulas": ["GM-01", "GM-02", "GM-03", "GM-04"], "descripcion": "Riesgo de quejas"}
}

# Cláusulas base siempre incluidas si hay al menos un SÍ
CLAUSULAS_BASE = ["ESS-00", "ESS-01", "ESS-02", "ESS-03", "ESS-10", "ESS-11", "ESS-12", "R-01", "R-02", "R-03"]

def generar_documento_word(datos_contrato, respuestas_si):
    """Genera el documento Word con las cláusulas activadas"""
    doc = Document()
    
    # Configurar estilos
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Calibri'
    font.size = Pt(11)
    
    # Título principal
    titulo = doc.add_heading('ANEXO ESS - CLÁUSULAS CONTRACTUALES', 0)
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Subtítulo
    doc.add_paragraph('Generado automáticamente por el Sistema de Screening ESS - WWF Colombia')
    doc.add_paragraph()
    
    # Información básica del contrato
    doc.add_heading('1. INFORMACIÓN DEL CONTRATO', level=1)
    
    info_table = doc.add_table(rows=4, cols=2)
    info_table.style = 'Light Grid Accent 1'
    
    datos_tabla = [
        ('Nombre del Proyecto:', datos_contrato.get('nombre_proyecto', 'No especificado')),
        ('Objeto del Contrato:', datos_contrato.get('objeto_contrato', 'No especificado')),
        ('Territorio(s):', datos_contrato.get('territorio', 'No especificado')),
        ('Actores Principales:', datos_contrato.get('actores', 'No especificado'))
    ]
    
    for i, (campo, valor) in enumerate(datos_tabla):
        row = info_table.rows[i]
        row.cells[0].text = campo
        row.cells[1].text = valor
    
    doc.add_paragraph()
    
    # Fecha de generación
    fecha = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    p = doc.add_paragraph(f'Fecha de generación: {fecha}')
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    doc.add_page_break()
    
    # Resumen de activadores
    doc.add_heading('2. RESUMEN DE SALVAGUARDAS ACTIVADAS', level=1)
    
    if not respuestas_si:
        doc.add_paragraph('No se activaron salvaguardas específicas (todas las respuestas fueron NO).')
    else:
        doc.add_paragraph('Basado en las respuestas afirmativas del cuestionario, se activan los siguientes activadores ESS:')
        doc.add_paragraph()
        
        # Tabla de activadores
        table = doc.add_table(rows=1, cols=3)
        table.style = 'Light List Accent 1'
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = 'Pregunta'
        hdr_cells[1].text = 'Activador ESS'
        hdr_cells[2].text = 'Descripción'
        
        activadores_unicos = set()
        for codigo in respuestas_si:
            if codigo in MAPEO_PREGUNTAS:
                mapeo = MAPEO_PREGUNTAS[codigo]
                activadores_unicos.add(mapeo['activador'])
                row_cells = table.add_row().cells
                row_cells[0].text = codigo
                row_cells[1].text = mapeo['activador']
                row_cells[2].text = mapeo['descripcion']
        
        doc.add_paragraph()
        doc.add_paragraph(f'Total de activadores: {len(activadores_unicos)}')
    
    doc.add_page_break()
    
    # Cláusulas contractuales
    doc.add_heading('3. CLÁUSULAS CONTRACTUALES A INCORPORAR', level=1)
    doc.add_paragraph('Las siguientes cláusulas deben incorporarse al contrato como Anexo ESS obligatorio:')
    doc.add_paragraph()
    
    # Obtener cláusulas únicas a incluir
    clausulas_a_incluir = set(CLAUSULAS_BASE)  # Siempre incluir base
    
    for codigo in respuestas_si:
        if codigo in MAPEO_PREGUNTAS:
            for clausula in MAPEO_PREGUNTAS[codigo]['clausulas']:
                clausulas_a_incluir.add(clausula)
    
    # Ordenar cláusulas lógicamente
    orden_clausulas = ["ESS-00", "ESS-01", "ESS-02", "ESS-03", 
                       "SE-01", "SE-02", "SE-03",
                       "GM-01", "GM-02", "GM-03", "GM-04",
                       "IP-01", "IP-02", "IP-03",
                       "SEC-01", "SEC-02", "SEC-03",
                       "GBV-01", "GBV-02",
                       "VD-01", "VD-02", "VD-03",
                       "DATA-01", "DATA-02", "DATA-03",
                       "CH-01", "LH-01", "PM-01",
                       "ESS-10", "ESS-11", "ESS-12",
                       "R-01", "R-02", "R-03"]
    
    clausulas_ordenadas = [c for c in orden_clausulas if c in clausulas_a_incluir]
    
    # Agregar cada cláusula
    for i, codigo_clausula in enumerate(clausulas_ordenadas, 1):
        if codigo_clausula in CLAUSULAS:
            clausula = CLAUSULAS[codigo_clausula]
            
            # Título de cláusula
            doc.add_heading(f"{i}. {clausula['titulo']}", level=2)
            
            # Texto de cláusula
            parrafo = doc.add_paragraph(clausula['texto'])
            parrafo.paragraph_format.line_spacing = 1.15
            
            doc.add_paragraph()  # Espacio entre cláusulas
    
    # Notas finales
    doc.add_page_break()
    doc.add_heading('4. NOTAS DE APLICACIÓN', level=1)
    
    notas = [
        "1. Este Anexo ESS es obligatorio y forma parte integral del contrato.",
        "2. El incumplimiento de cualquiera de estas cláusulas constituye incumplimiento grave.",
        "3. En caso de duda, prevalecerá el estándar más protector para las personas y el ambiente.",
        "4. Este documento fue generado automáticamente basado en el Cuestionario de Screening ESS.",
        "5. Debe archivarse junto con el cuestionario diligenciado en el expediente contractual."
    ]
    
    for nota in notas:
        doc.add_paragraph(nota)
    
    # Guardar en memoria
    doc_io = BytesIO()
    doc.save(doc_io)
    doc_io.seek(0)
    
    return doc_io

def main():
    # Header
    st.markdown('<div class="main-header">🐼 WWF Colombia</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">Sistema de Screening ESS para Contratos y Acuerdos</div>', unsafe_allow_html=True)
    
    st.markdown("---")
    
    # Información básica en sidebar
    with st.sidebar:
        st.image("https://www.wwf.org.co/wp-content/uploads/2021/03/WWF-logo.png", width=200)
        st.title("Información del Contrato")
        
        nombre_proyecto = st.text_input("Nombre del Proyecto*", 
                                       help="Nombre completo del proyecto WWF")
        
        objeto_contrato = st.text_area("Objeto Resumido del Contrato*", 
                                      help="Describa brevemente el objetivo del contrato",
                                      height=100)
        
        territorio = st.text_input("Territorio(s) de Ejecución*", 
                                  help="Municipio, vereda, resguardo, etc.")
        
        actores = st.text_area("Principales Actores*", 
                              help="Comunidades, organizaciones, autoridades con las que interactuará",
                              height=80)
        
        st.markdown("---")
        st.info("Los campos marcados con * son obligatorios")
    
    # Validar campos obligatorios
    campos_obligatorios = {
        'Nombre del Proyecto': nombre_proyecto,
        'Objeto del Contrato': objeto_contrato,
        'Territorio': territorio,
        'Actores': actores
    }
    
    campos_vacios = [k for k, v in campos_obligatorios.items() if not v.strip()]
    
    # Tabs para las secciones del cuestionario
    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "📋 Sección A: Objeto", 
        "👤 Sección B: Contratista", 
        "🤝 Sección C: Actores", 
        "✅ Validación", 
        "📄 Resultado"
    ])
    
    # Inicializar respuestas en session_state si no existe
    if 'respuestas' not in st.session_state:
        st.session_state.respuestas = {}
    
    respuestas = st.session_state.respuestas
    
    with tab1:
        st.markdown('<div class="section-header">SECCIÓN A: PREGUNTAS SOBRE EL OBJETO DEL CONTRATO (QUÉ SE VA A HACER)</div>', unsafe_allow_html=True)
        
        st.markdown('<div class="info-box">Responda SÍ o NO a cada pregunta. Cada respuesta afirmativa activará salvaguardas específicas.</div>', unsafe_allow_html=True)
        
        col1, col2 = st.columns([3, 1])
        
        with col1:
            st.markdown("**A1.** ¿La persona contratada tendrá contacto directo con comunidades, asociaciones, consejos comunitarios, resguardos, organizaciones locales o autoridades territoriales?")
        with col2:
            respuestas['A1'] = st.radio("A1", ["NO", "SÍ"], key="A1", horizontal=True, label_visibility="collapsed")
        
        st.divider()
        
        with col1:
            st.markdown("**A2.** ¿El contrato incluye actividades en territorio como visitas de campo, talleres, reuniones comunitarias, levantamiento participativo de información o acompañamiento local?")
        with col2:
            respuestas['A2'] = st.radio("A2", ["NO", "SÍ"], key="A2", horizontal=True, label_visibility="collapsed")
        
        st.divider()
        
        with col1:
            st.markdown("**A3.** ¿Las actividades podrían afectar, directa o indirectamente, el acceso a recursos, el uso del territorio, las prácticas productivas o los medios de vida de personas o comunidades? *(Ej.: restricciones, acuerdos de uso, cambios en reglas, reconversión productiva, áreas de conservación)*")
        with col2:
            respuestas['A3'] = st.radio("A3", ["NO", "SÍ"], key="A3", horizontal=True, label_visibility="collapsed")
        
        st.divider()
        
        with col1:
            st.markdown("**A4.** ¿Se recopilará o usará información sensible, como: datos personales, testimonios, fotografías/audios/videos, cartografía social, información sobre conflictos, conocimiento tradicional?")
        with col2:
            respuestas['A4'] = st.radio("A4", ["NO", "SÍ"], key="A4", horizontal=True, label_visibility="collapsed")
        
        st.divider()
        
        with col1:
            st.markdown("**A5.** ¿El contrato incluye asesoría productiva, agrícola o ambiental que pueda involucrar manejo de plagas, control sanitario, insumos o recomendaciones técnicas en finca o sistemas productivos?")
        with col2:
            respuestas['A5'] = st.radio("A5", ["NO", "SÍ"], key="A5", horizontal=True, label_visibility="collapsed")
        
        st.divider()
        
        with col1:
            st.markdown("**A6.** ¿Existe algún riesgo de seguridad asociado a la ejecución del contrato? *(Ej.: zonas con presencia de actores armados, amenazas, estigmatización, economías ilegales, restricciones de movilidad)*")
        with col2:
            respuestas['A6'] = st.radio("A6", ["NO", "SÍ"], key="A6", horizontal=True, label_visibility="collapsed")
        
        st.divider()
        
        with col1:
            st.markdown("**A7.** ¿Las actividades podrían coincidir con sitios culturalmente sensibles, como lugares sagrados, cementerios, territorios ancestrales, o existe riesgo de hallazgos arqueológicos o culturales?")
        with col2:
            respuestas['A7'] = st.radio("A7", ["NO", "SÍ"], key="A7", horizontal=True, label_visibility="collapsed")
    
    with tab2:
        st.markdown('<div class="section-header">SECCIÓN B: PREGUNTAS SOBRE LA PERSONA CONTRATADA (QUIÉN EJECUTA)</div>', unsafe_allow_html=True)
        
        col1, col2 = st.columns([3, 1])
        
        with col1:
            st.markdown("**B1.** ¿La persona contratada pertenece a una comunidad indígena, afrodescendiente, campesina vulnerable o reside en zona de conflicto o alta vulnerabilidad?")
        with col2:
            respuestas['B1'] = st.radio("B1", ["NO", "SÍ"], key="B1", horizontal=True, label_visibility="collapsed")
        
        st.divider()
        
        with col1:
            st.markdown("**B2.** ¿El rol de la persona contratada implica interacciones que puedan generar riesgos de conducta, acoso, violencia basada en género (VBG), explotación o abuso sexual (SEA/SH), especialmente con población en condición de especial vulnerabilidad? *(Ej.: mujeres, NNA, víctimas del conflicto, líderes sociales, personas desplazadas)*")
        with col2:
            respuestas['B2'] = st.radio("B2", ["NO", "SÍ"], key="B2", horizontal=True, label_visibility="collapsed")
        
        st.divider()
        
        with col1:
            st.markdown("**B3.** ¿La persona contratada tendrá responsabilidades de custodia, procesamiento, análisis o mediación relacionadas con información sensible o conflictos (más allá de la simple recolección)?")
        with col2:
            respuestas['B3'] = st.radio("B3", ["NO", "SÍ"], key="B3", horizontal=True, label_visibility="collapsed")
    
    with tab3:
        st.markdown('<div class="section-header">SECCIÓN C: PREGUNTAS SOBRE LOS ACTORES INVOLUCRADOS (CON QUIÉN SE INTERACTÚA)</div>', unsafe_allow_html=True)
        
        col1, col2 = st.columns([3, 1])
        
        with col1:
            st.markdown("**C1.** ¿Hay Pueblos Indígenas involucrados directa o indirectamente en las actividades del contrato?")
        with col2:
            respuestas['C1'] = st.radio("C1", ["NO", "SÍ"], key="C1", horizontal=True, label_visibility="collapsed")
        
        st.divider()
        
        with col1:
            st.markdown("**C2.** ¿El territorio presenta conflicto armado activo, control territorial, disputas por tierra o presencia de economías ilegales?")
        with col2:
            respuestas['C2'] = st.radio("C2", ["NO", "SÍ"], key="C2", horizontal=True, label_visibility="collapsed")
        
        st.divider()
        
        with col1:
            st.markdown("**C3.** ¿Existe probabilidad de que se presenten quejas, inconformidades o conflictos sociales relacionados con expectativas, beneficios, exclusiones o decisiones del proyecto?")
        with col2:
            respuestas['C3'] = st.radio("C3", ["NO", "SÍ"], key="C3", horizontal=True, label_visibility="collapsed")
    
    with tab4:
        st.markdown('<div class="section-header">SECCIÓN D: VALIDACIÓN FINAL</div>', unsafe_allow_html=True)
        
        col1, col2 = st.columns([3, 1])
        
        with col1:
            st.markdown("**D1.** ¿Este contrato requiere medidas especiales de protección, acompañamiento o supervisión por salvaguardas?")
        with col2:
            respuestas['D1'] = st.radio("D1", ["NO", "SÍ"], key="D1", horizontal=True, label_visibility="collapsed")
        
        st.divider()
        
        # Resumen visual de respuestas
        st.subheader("Resumen de Respuestas")
        
        respuestas_si = [k for k, v in respuestas.items() if v == "SÍ" and k != 'D1']
        
        if respuestas_si:
            st.success(f"Se han identificado **{len(respuestas_si)}** respuestas afirmativas que activan salvaguardas.")
            
            # Mostrar tabla de activadores
            data = []
            for codigo in respuestas_si:
                if codigo in MAPEO_PREGUNTAS:
                    data.append({
                        "Pregunta": codigo,
                        "Activador ESS": MAPEO_PREGUNTAS[codigo]['activador'],
                        "Descripción": MAPEO_PREGUNTAS[codigo]['descripcion']
                    })
            
            st.table(data)
        else:
            st.warning("No se han activado salvaguardas específicas (todas las respuestas son NO).")
        
        if campos_vacios:
            st.error(f"⚠️ Faltan campos obligatorios en la barra lateral: {', '.join(campos_vacios)}")
    
    with tab5:
        st.markdown('<div class="section-header">GENERACIÓN DEL DOCUMENTO</div>', unsafe_allow_html=True)
        
        if respuestas_si and not campos_vacios:
            st.success("✅ Cuestionario completo. Puede generar el documento de cláusulas.")
            
            datos_contrato = {
                'nombre_proyecto': nombre_proyecto,
                'objeto_contrato': objeto_contrato,
                'territorio': territorio,
                'actores': actores
            }
            
            # Previsualización de cláusulas a incluir
            clausulas_incluir = set(CLAUSULAS_BASE)
            for codigo in respuestas_si:
                if codigo in MAPEO_PREGUNTAS:
                    for cl in MAPEO_PREGUNTAS[codigo]['clausulas']:
                        clausulas_incluir.add(cl)
            
            st.info(f"Se generarán **{len(clausulas_incluir)}** cláusulas contractuales")
            
            # Botón de descarga
            doc_buffer = generar_documento_word(datos_contrato, respuestas_si)
            
            st.download_button(
                label="📥 Descargar Anexo ESS (Word)",
                data=doc_buffer,
                file_name=f"Anexo_ESS_{nombre_proyecto.replace(' ', '_')[:30]}_{datetime.datetime.now().strftime('%Y%m%d')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                help="Descargue el documento Word listo para incorporar al contrato"
            )
            
            st.markdown("---")
            st.markdown("**Nota:** Este documento debe adjuntarse como Anexo ESS al contrato y archivarse junto con el cuestionario diligenciado.")
            
        elif campos_vacios:
            st.error("❌ Complete la información básica del contrato en la barra lateral antes de generar el documento.")
        else:
            st.info("ℹ️ Responda SÍ al menos a una pregunta del cuestionario para activar las salvaguardas correspondientes.")
    
    # Footer
    st.markdown("---")
    st.markdown("""
    <div style='text-align: center; color: #666; font-size: 0.8rem;'>
        © WWF Colombia | Sistema de Salvaguardas Sociales y Ambientales (ESS)<br>
        Basado en el Cuestionario de Screening ESS y Matriz de Decisión contractual
    </div>
    """, unsafe_allow_html=True)

if __name__ == "__main__":
    main()
