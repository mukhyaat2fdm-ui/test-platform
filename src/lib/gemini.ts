import { GoogleGenAI, Type, ThinkingLevel } from "@google/genai";
import { Question, BloomLevel, PedagogicalAnalysis, LessonPlan, Language } from "../types";

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY || "" });

const MODEL_NAME = "gemini-3-flash-preview";

async function withRetry<T>(fn: () => Promise<T>, maxRetries = 5, baseDelay = 2000): Promise<T> {
  let lastError: any;
  for (let i = 0; i < maxRetries; i++) {
    try {
      return await fn();
    } catch (error: any) {
      lastError = error;
      const errorMessage = error?.message || String(error);
      const isRetryable = 
        errorMessage.includes('429') || 
        errorMessage.includes('quota') || 
        errorMessage.includes('503') || 
        errorMessage.includes('500') ||
        errorMessage.includes('overloaded') ||
        errorMessage.includes('busy') ||
        errorMessage.includes('Network Error');

      if (isRetryable && i < maxRetries - 1) {
        const delay = baseDelay * Math.pow(2, i) + (Math.random() * 1000);
        console.warn(`Gemini API attempt ${i + 1}/${maxRetries} failed. Retrying in ${Math.round(delay)}ms... Error: ${errorMessage}`);
        await new Promise(resolve => setTimeout(resolve, delay));
        continue;
      }
      console.error(`Gemini API final failure: ${errorMessage}`);
      throw error;
    }
  }
  throw lastError;
}

export async function generateQuestions(subject: string, grade: string, count: number = 12, topic: string = "", language: Language = 'Mongolian'): Promise<Question[]> {
  const perLevel = Math.max(1, Math.floor(count / 6));
  const isTradSubject = subject.toLowerCase().includes('үндэсний бичиг') || subject.toLowerCase().includes('монгол бичиг');
  const isTrad = language === 'TraditionalMongolian' || (language === 'Mongolian' && isTradSubject);
  const langName = isTrad ? 'Traditional Mongolian script' : language;
  
  const prompt = `Generate ${count} multiple-choice questions for a ${grade}-grade student on the subject of "${subject}"${topic ? ` specifically about the topic "${topic}"` : ""}. 
  The questions must be strictly aligned with the Mongolian National Curriculum ("medle.mn" standards) and structured according to Bloom's Taxonomy (exactly ${perLevel} questions for each level: Remember, Understand, Apply, Analyze, Evaluate, Create).
  
  Educational Context (Mongolia - medle.mn):
  - Curriculum Alignment: Follow the official learning objectives (суралцахуйн зорилт) and content Framework (агуулгын хүрээ) defined for ${grade}-grade ${subject} in Mongolia.
  - Difficulty: Maintain a "Middle/Intermediate" level of difficulty.
  - Age Appropriateness: Ensure vocabulary, context, and complexity are aligned with the pedagogical and psychological characteristics of a ${grade}-grade student (General Education School in Mongolia).
  
  Special Language Instructions for "${language}":
  ${isTrad 
    ? "IMPORTANT MIXED LANGUAGE REQUIREMENT (Traditional Mongolian subject):\n" +
      "1. QUESTION TEXT: MUST be in Cyrillic Mongolian (Крил) only. Do NOT use vertical script in the question text.\n" +
      "2. OPTIONS (Answers): MUST be in Traditional Mongolian vertical script characters (Hudum/Mongolian Unicode). Strictly follow the orthography and suffix (нөхцөл) rules of Traditional Mongolian script. Ensure correct spelling and proper use of separators (like NNBSP/gap) for suffixes.\n" +
      "3. EXPLANATION: MUST be in Cyrillic Mongolian (Крил) only."
    : `1. Language: ${language}`}
  
  Requirements:
  1. Difficulty: Appropriate for ${grade}-grade level, middle difficulty.
  2. Orthography: Strictly follow the official grammar and spelling rules of the selected language. Ensure all suffixes (нөхцөл, дагавар) are written correctly according to vowel harmony and other rules.
  3. Content: Must be relevant to "${subject}"${topic ? ` and "${topic}"` : ""}.
  4. Format: Return a JSON array of objects.
  
  JSON Structure:
  {
    "id": "unique_string",
    "text": "Question text",
    "options": ["Option A", "Option B", "Option C", "Option D"],
    "correctAnswer": 0-3,
    "bloomLevel": "Remember" | "Understand" | "Apply" | "Analyze" | "Evaluate" | "Create",
    "subject": "${subject}",
    "explanation": "Brief explanation"
  }`;

  return withRetry(async () => {
    const response = await ai.models.generateContent({
      model: MODEL_NAME,
      contents: prompt,
      config: {
        thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              id: { type: Type.STRING },
              text: { type: Type.STRING },
              options: { type: Type.ARRAY, items: { type: Type.STRING } },
              correctAnswer: { type: Type.NUMBER },
              bloomLevel: { type: Type.STRING },
              subject: { type: Type.STRING },
              explanation: { type: Type.STRING }
            },
            required: ["id", "text", "options", "correctAnswer", "bloomLevel", "subject", "explanation"]
          }
        }
      }
    });

    return JSON.parse(response.text || "[]");
  });
}

export async function parseQuestionsFromText(text: string, subject: string, grade: string, language: Language = 'Mongolian'): Promise<Question[]> {
  const isTradSubject = subject.toLowerCase().includes('үндэсний бичиг') || subject.toLowerCase().includes('монгол бичиг');
  const isTrad = language === 'TraditionalMongolian' || (language === 'Mongolian' && isTradSubject);
  const langName = isTrad ? 'Traditional Mongolian script' : language;
  const prompt = `Extract multiple-choice questions from the following text and return them as a JSON array.
  The text might be unstructured, from a Word or Excel file. 
  Try to identify the question text, options, and correct answer for each question.
  
  Special Language Instructions for "${language}":
  ${isTrad 
    ? "IMPORTANT MIXED LANGUAGE REQUIREMENT (Traditional Mongolian subject):\n" +
      "1. QUESTION TEXT: MUST be in Cyrillic Mongolian (Крил) only. Do NOT use vertical script in the question text.\n" +
      "2. OPTIONS (Answers): MUST be in Traditional Mongolian vertical script characters (Hudum/Mongolian Unicode). Ensure strict adherence to Traditional Mongolian orthographic and suffix (нөхцөл) rules, including proper separators (gap/NNBSP) where required.\n" +
      "3. EXPLANATION: MUST be in Cyrillic Mongolian (Крил) only."
    : `1. Language: ${language}`}
  
  Requirements:
  1. Orthography: Strictly follow the official grammar and spelling rules of the selected language. Ensure all suffixes (нөхцөл, дагавар) are written correctly.
  2. Subject: ${subject}.
  3. Grade: ${grade}.
  4. Format: Return a JSON array of objects.
  
  Text to parse:
  ${text}
  
  JSON Structure:
  {
    "id": "unique_string",
    "text": "Question text",
    "options": ["Option A", "Option B", "Option C", "Option D"],
    "correctAnswer": 0-3,
    "bloomLevel": "Remember" | "Understand" | "Apply" | "Analyze" | "Evaluate" | "Create",
    "subject": "${subject}",
    "explanation": "Brief explanation"
  }`;

  return withRetry(async () => {
    const response = await ai.models.generateContent({
      model: MODEL_NAME,
      contents: prompt,
      config: {
        thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              id: { type: Type.STRING },
              text: { type: Type.STRING },
              options: { type: Type.ARRAY, items: { type: Type.STRING } },
              correctAnswer: { type: Type.NUMBER },
              bloomLevel: { type: Type.STRING },
              subject: { type: Type.STRING },
              explanation: { type: Type.STRING }
            },
            required: ["id", "text", "options", "correctAnswer", "bloomLevel", "subject", "explanation"]
          }
        }
      }
    });

    return JSON.parse(response.text || "[]");
  });
}

export async function analyzeStudentPerformance(
  studentName: string,
  performanceData: any,
  subject: string,
  language: Language = 'Mongolian'
): Promise<PedagogicalAnalysis> {
  const isTrad = language === 'TraditionalMongolian';
  const reportLang = isTrad ? 'Cyrillic Mongolian (Крил)' : language;
  const prompt = `As an expert educational AI specialist, analyze the following test performance for student "${studentName}" on "${subject}".
  
  Performance Data (Summary by Bloom Level):
  ${JSON.stringify(performanceData.summary)}
  
  Detailed Question Responses:
  ${JSON.stringify(performanceData.detailed)}
  
  Provide a detailed pedagogical analysis in ${reportLang} including:
  1. Thinking level (e.g. Concrete, Abstract, Strategic)
  2. Cognitive ability (e.g. Memory-bound, Analytical, Creative)
  3. Learning style (e.g. Visual, Logical, Exploratory)
  4. Short pedagogical overview of the student's performance
  5. Weak areas (specific topics or Bloom levels they struggled with)
  6. Reasons for learning gaps (pedagogical hypotheses)
  7. Remedial suggestions for teachers (actions to improve performance)
  8. A short learning plan based on intellectual games or activities
  
  Return the result as a JSON object matching the PedagogicalAnalysis interface. All text fields must be in ${reportLang}.`;

  return withRetry(async () => {
    const response = await ai.models.generateContent({
      model: MODEL_NAME,
      contents: prompt,
      config: {
        thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            studentName: { type: Type.STRING },
            thinkingLevel: { type: Type.STRING },
            cognitiveAbility: { type: Type.STRING },
            learningStyle: { type: Type.STRING },
            pedagogicalOverview: { type: Type.STRING },
            weakAreas: { type: Type.ARRAY, items: { type: Type.STRING } },
            gapReasons: { type: Type.STRING },
            remedialSuggestions: { type: Type.STRING },
            learningPlan: {
              type: Type.OBJECT,
              properties: {
                title: { type: Type.STRING },
                description: { type: Type.STRING },
                games: { type: Type.ARRAY, items: { type: Type.STRING } },
                plan: { type: Type.STRING }
              },
              required: ["title", "description", "games", "plan"]
            }
          },
          required: ["studentName", "thinkingLevel", "cognitiveAbility", "learningStyle", "pedagogicalOverview", "weakAreas", "gapReasons", "remedialSuggestions", "learningPlan"]
        }
      }
    });

    return JSON.parse(response.text || "{}");
  });
}

export async function generateLessonPlan(subject: string, grade: string, topic: string, language: Language = 'Mongolian'): Promise<LessonPlan> {
  const isTrad = language === 'TraditionalMongolian';
  const planLang = isTrad ? 'Cyrillic Mongolian (Крил)' : language;
  const prompt = `Generate a comprehensive lesson plan for a ${grade}-grade student on the topic "${topic}" within the subject "${subject}".
  The lesson plan must be strictly aligned with the Mongolian National Curriculum ("medle.mn" standards) and incorporate Bloom's Taxonomy levels in its activities (exactly one activity for each level: Remember, Understand, Apply, Analyze, Evaluate, Create).
  
  Requirements:
  1. Alignment: Follow the official learning objectives (суралцахуйн зорилт) for ${grade}-grade in Mongolia.
  2. Language: ${planLang}.
  3. Structure: Return a JSON object.
  4. Activities: Must have exactly 6 activities, one for each Bloom level from the curriculum perspective.
  
  JSON Structure:
  {
    "title": "Lesson Title in ${planLang}",
    "objectives": ["Objective 1", "Objective 2"],
    "activities": [
      { "bloomLevel": "Remember", "description": "Activity description in ${planLang}", "duration": "10 min" },
      ...
    ],
    "assessment": "How to assess the students in ${planLang}",
    "resources": ["Resource 1", "Resource 2"]
  }`;

  return withRetry(async () => {
    const response = await ai.models.generateContent({
      model: MODEL_NAME,
      contents: prompt,
      config: {
        thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            title: { type: Type.STRING },
            objectives: { type: Type.ARRAY, items: { type: Type.STRING } },
            activities: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  bloomLevel: { type: Type.STRING },
                  description: { type: Type.STRING },
                  duration: { type: Type.STRING }
                },
                required: ["bloomLevel", "description", "duration"]
              }
            },
            assessment: { type: Type.STRING },
            resources: { type: Type.ARRAY, items: { type: Type.STRING } }
          },
          required: ["title", "objectives", "activities", "assessment", "resources"]
        }
      }
    });

    const data = JSON.parse(response.text || "{}");
    if (!data.title) throw new Error("Invalid response from AI");
    return data as LessonPlan;
  });
}

