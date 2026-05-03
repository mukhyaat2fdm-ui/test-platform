export type BloomLevel = 'Remember' | 'Understand' | 'Apply' | 'Analyze' | 'Evaluate' | 'Create';

export interface Question {
  id: string;
  text: string;
  options: string[];
  correctAnswer: number;
  bloomLevel: BloomLevel;
  subject: string;
  explanation: string;
}

export interface StudentResponse {
  questionId: string;
  selectedOption: number;
  isCorrect: boolean;
}

export interface BloomPerformance {
  level: BloomLevel;
  total: number;
  correct: number;
  percentage: number;
}

export interface PedagogicalAnalysis {
  studentName: string;
  thinkingLevel: string;
  cognitiveAbility: string;
  learningStyle: string;
  pedagogicalOverview: string;
  weakAreas: string[];
  gapReasons: string;
  remedialSuggestions: string;
  learningPlan: {
    title: string;
    description: string;
    games: string[];
    plan: string;
  };
}

export interface LessonPlan {
  title: string;
  objectives: string[];
  activities: {
    bloomLevel: BloomLevel;
    description: string;
    duration: string;
  }[];
  assessment: string;
  resources: string[];
}

export type Language = 'Mongolian' | 'Kazakh' | 'English' | 'Russian' | 'TraditionalMongolian';

export interface PublishedTest {
  id: string;
  grade: string;
  subject: string;
  topic: string;
  language: Language;
  questions: Question[];
  createdAt: string;
}
