/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useMemo, useRef } from "react";
import { Plus, Pencil, Save, X, BookOpen, Search, Trash2, ChevronRight, ChevronDown, GraduationCap, Upload, FileText, CheckCircle2, AlertCircle, Loader2, Book, CheckCircle, XCircle, MessageSquare, Layers, Tag, Sparkles, Shield } from "lucide-react";
import { motion, AnimatePresence } from "motion/react";
import { GoogleGenAI, Type } from "@google/genai";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import { initializeApp } from 'firebase/app';
import { getFirestore, collection, onSnapshot, doc, setDoc, deleteDoc, writeBatch, query, orderBy, initializeFirestore } from 'firebase/firestore';
import firebaseConfig from '../firebase-applet-config.json';

// --- Firebase Initialization ---
const app = initializeApp(firebaseConfig);
const db = initializeFirestore(app, {
  experimentalForceLongPolling: true
}, firebaseConfig.firestoreDatabaseId);

// --- AI Initialization ---
const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });
const model = "gemini-3-flash-preview";

// --- Types ---

type Level = "A1" | "A2" | "B1" | "B2" | "C1" | "C2";

interface WordEntry {
  id: string;
  word: string;
  level: Level;
  subjects: string[];
  translation: string;
  definition: string;
  synonyms: string[];
  antonyms: string[];
  example: string;
  createdAt?: number;
}

// --- Constants ---

const LEVELS: (Level | "All")[] = ["All", "A1", "A2", "B1", "B2", "C1", "C2"];

const SUBJECTS = [
  "SOCIETY",
  "SCIENCE-TECHNOLOGY",
  "TRAVEL-CULTURE-HOLIDAYS & FESTIVALS",
  "POLITICS",
  "ART-ENTERTAINMENT-SPORT-LEISURE",
  "HEALTH",
  "BUSINESS-FINANCE",
  "WORK",
  "MEDIA-COMMUNICATION",
  "EDUCATION-STUDY",
  "LAW-CRIME",
  "OTHER ESSENTIAL VOCABULARY"
];

const SUBJECT_MAP: Record<string, string> = {
  "SCIENCE": "SCIENCE-TECHNOLOGY",
  "TECHNOLOGY": "SCIENCE-TECHNOLOGY",
  "TRAVEL": "TRAVEL-CULTURE-HOLIDAYS & FESTIVALS",
  "CULTURE": "TRAVEL-CULTURE-HOLIDAYS & FESTIVALS",
  "HOLIDAYS": "TRAVEL-CULTURE-HOLIDAYS & FESTIVALS",
  "FESTIVALS": "TRAVEL-CULTURE-HOLIDAYS & FESTIVALS",
  "ART": "ART-ENTERTAINMENT-SPORT-LEISURE",
  "ENTERTAINMENT": "ART-ENTERTAINMENT-SPORT-LEISURE",
  "SPORT": "ART-ENTERTAINMENT-SPORT-LEISURE",
  "LEISURE": "ART-ENTERTAINMENT-SPORT-LEISURE",
  "BUSINESS": "BUSINESS-FINANCE",
  "FINANCE": "BUSINESS-FINANCE",
  "MEDIA": "MEDIA-COMMUNICATION",
  "COMMUNICATION": "MEDIA-COMMUNICATION",
  "EDUCATION": "EDUCATION-STUDY",
  "STUDY": "EDUCATION-STUDY",
  "LAW": "LAW-CRIME",
  "CRIME": "LAW-CRIME",
  "VOCABULARY": "OTHER ESSENTIAL VOCABULARY",
  "ESSENTIAL": "OTHER ESSENTIAL VOCABULARY"
};

const getSubjectMatch = (input: string): string | null => {
  const clean = input.trim().toUpperCase();
  if (SUBJECTS.includes(clean)) return clean;
  
  // Check mapping
  for (const [key, value] of Object.entries(SUBJECT_MAP)) {
    if (clean.includes(key)) return value;
  }
  
  // Fuzzy match
  return SUBJECTS.find(s => clean.includes(s) || s.includes(clean)) || null;
};

const LEVEL_CONFIG: Record<Level, { color: string; label: string }> = {
  A1: { color: "bg-emerald-100 text-emerald-800 border-emerald-200", label: "Beginner" },
  A2: { color: "bg-teal-100 text-teal-800 border-teal-200", label: "Elementary" },
  B1: { color: "bg-sky-100 text-sky-800 border-sky-200", label: "Pre-Intermediate" },
  B2: { color: "bg-indigo-100 text-indigo-800 border-indigo-200", label: "Intermediate" },
  C1: { color: "bg-purple-100 text-purple-800 border-purple-200", label: "Upper-Intermediate" },
  C2: { color: "bg-rose-100 text-rose-800 border-rose-200", label: "Advanced" },
};

const SEED_DATA: WordEntry[] = [
  { id: "1", word: "Ambiguous", level: "B2", subjects: ["OTHER ESSENTIAL VOCABULARY"], translation: "Хоёрдмол утгатай", definition: "Open to more than one interpretation; not having one obvious meaning.", synonyms: ["Vague", "Unclear", "Equivocal"], antonyms: ["Clear", "Definite", "Explicit"], example: "The politician gave an ambiguous answer that satisfied no one." },
  { id: "2", word: "Eloquent", level: "C1", subjects: ["MEDIA-COMMUNICATION"], translation: "Илэн далангүй, тодорхой", definition: "Fluent or persuasive in speaking or writing.", synonyms: ["Articulate", "Fluent", "Expressive"], antonyms: ["Inarticulate", "Incoherent", "Mumbling"], example: "She gave an eloquent speech that moved the entire audience to tears." },
  { id: "3", word: "Meticulous", level: "C1", subjects: ["WORK"], translation: "Нямбай, нарийн", definition: "Showing great attention to detail or being very careful and precise.", synonyms: ["Thorough", "Precise", "Careful"], antonyms: ["Careless", "Sloppy", "Negligent"], example: "The surgeon was meticulous in every step of the procedure." },
  { id: "4", word: "Pragmatic", level: "B2", subjects: ["BUSINESS-FINANCE"], translation: "Практик, бодит", definition: "Dealing with things sensibly and realistically based on practical considerations.", synonyms: ["Practical", "Realistic", "Sensible"], antonyms: ["Idealistic", "Impractical", "Unrealistic"], example: "A pragmatic approach to the budget crisis helped the city recover quickly." },
  { id: "5", word: "Benevolent", level: "B1", subjects: ["SOCIETY"], translation: "Энэрэнгүй, сайн сэтгэлтэй", definition: "Well meaning and kindly; generous and helpful.", synonyms: ["Kind", "Generous", "Charitable"], antonyms: ["Malevolent", "Cruel", "Selfish"], example: "The benevolent donor funded the entire school library renovation." },
];

const sleep = (ms: number) => new Promise(resolve => setTimeout(resolve, ms));

const EMPTY_WORD: Omit<WordEntry, "id"> = {
  word: "",
  level: "B1",
  subjects: [],
  translation: "",
  definition: "",
  synonyms: ["", "", ""],
  antonyms: ["", "", ""],
  example: ""
};

// --- Storage Helpers ---

// Removed local storage helpers in favor of Firebase

// --- Components ---

function TagList({ items, color }: { items: string[]; color: string }) {
  const filtered = items.filter(Boolean);
  if (filtered.length === 0) return <span className="text-gray-400 italic text-xs">None</span>;
  return (
    <div className="flex flex-wrap gap-1.5">
      {filtered.map((t, i) => (
        <span key={i} className={`text-[10px] px-2 py-0.5 rounded-md font-semibold uppercase tracking-wider border ${color}`}>
          {t}
        </span>
      ))}
    </div>
  );
}

function Row({ editing, view, edit }: { editing: boolean; view: React.ReactNode; edit: React.ReactNode }) {
  return (
    <div className="min-h-[1.5rem]">{editing ? edit : view}</div>
  );
}

interface WordCardProps {
  entry: WordEntry;
  onSave: (w: WordEntry) => void;
  onDelete: (id: string) => void;
  isAdmin: boolean;
  key?: React.Key;
}

function WordCard({ entry, onSave, onDelete, isAdmin }: WordCardProps) {
  const [editing, setEditing] = useState(false);
  const [draft, setDraft] = useState(entry);
  const [isRefreshing, setIsRefreshing] = useState(false);
  const [synonymsInput, setSynonymsInput] = useState("");
  const [antonymsInput, setAntonymsInput] = useState("");

  const showSpinner = isRefreshing;

  useEffect(() => {
    setDraft(entry);
    setSynonymsInput(entry.synonyms.join(", "));
    setAntonymsInput(entry.antonyms.join(", "));
  }, [entry]);

  const set = (k: keyof WordEntry, v: any) => setDraft((d) => ({ ...d, [k]: v }));
  const cancel = () => {
    setDraft(entry);
    setSynonymsInput(entry.synonyms.join(", "));
    setAntonymsInput(entry.antonyms.join(", "));
    setEditing(false);
  };
  const save = () => {
    const updatedDraft = {
      ...draft,
      synonyms: synonymsInput.split(",").map(s => s.trim()).filter(Boolean),
      antonyms: antonymsInput.split(",").map(s => s.trim()).filter(Boolean)
    };
    onSave(updatedDraft);
    setEditing(false);
  };

  const [isSuggesting, setIsSuggesting] = useState(false);

  const suggestSynonymsAntonyms = async () => {
    if (isSuggesting) return;
    setIsSuggesting(true);
    try {
      const prompt = `Analyze the English word "${draft.word}".
      
      TASK:
      1. Provide at least 3 synonyms.
      2. Provide at least 3 antonyms.
      
      Return valid JSON in this format:
      {
        "synonyms": ["word1", "word2", "word3"],
        "antonyms": ["word1", "word2", "word3"]
      }`;

      const response = await ai.models.generateContent({
        model,
        contents: prompt,
        config: {
          responseMimeType: "application/json",
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              synonyms: { type: Type.ARRAY, items: { type: Type.STRING } },
              antonyms: { type: Type.ARRAY, items: { type: Type.STRING } },
            }
          }
        }
      });

      const aiData = JSON.parse(response.text);
      setSynonymsInput((aiData.synonyms || []).join(", "));
      setAntonymsInput((aiData.antonyms || []).join(", "));
    } catch (err) {
      console.error("Failed to suggest synonyms and antonyms", err);
    } finally {
      setIsSuggesting(false);
    }
  };

  const refreshWord = async () => {
    if (isRefreshing) return;
    setIsRefreshing(true);
    try {
      let retries = 3;
      let success = false;
      while (retries > 0 && !success) {
        try {
          const prompt = `Analyze the English word "${entry.word}".
          
          TASK:
          1. Provide the Mongolian translation.
          2. Provide a clear English definition.
          3. Update/Verify the CEFR level (A1-C2).
          4. ALWAYS provide at least 3 synonyms and 3 antonyms.
          5. Provide 1 example sentence.
          6. Pick the best matching subject from this list: ${SUBJECTS.join(", ")}.
          
          STRICT INSTRUCTIONS:
          1. If the word is related to Mining, Geology, or Engineering (e.g., borehole, technical feasibility, slope stability), ensure the example sentence is professional and reflects a technical context.
          2. Return valid JSON.`;

          const response = await ai.models.generateContent({
            model,
            contents: prompt,
            config: {
              responseMimeType: "application/json",
              responseSchema: {
                type: Type.OBJECT,
                properties: {
                  translation: { type: Type.STRING },
                  definition: { type: Type.STRING },
                  level: { type: Type.STRING },
                  synonyms: { type: Type.ARRAY, items: { type: Type.STRING } },
                  antonyms: { type: Type.ARRAY, items: { type: Type.STRING } },
                  example: { type: Type.STRING },
                  subject: { type: Type.STRING },
                }
              }
            }
          });

          const aiData = JSON.parse(response.text);
          const matchedSubject = aiData.subject ? getSubjectMatch(aiData.subject) : null;
          
          const updated: WordEntry = {
            ...entry,
            translation: aiData.translation || entry.translation,
            definition: aiData.definition || entry.definition,
            level: (aiData.level as Level) || entry.level,
            synonyms: Array.isArray(aiData.synonyms) && aiData.synonyms.length >= 3 ? aiData.synonyms : entry.synonyms,
            antonyms: Array.isArray(aiData.antonyms) && aiData.antonyms.length >= 3 ? aiData.antonyms : entry.antonyms,
            example: aiData.example || entry.example,
            subjects: matchedSubject ? [matchedSubject] : entry.subjects
          };
          onSave(updated);
          success = true;
        } catch (err: any) {
          if (err?.message?.includes("429") || err?.status === "RESOURCE_EXHAUSTED") {
            console.warn(`Rate limit hit for "${entry.word}". Retrying in 5s...`);
            await sleep(5000);
            retries--;
          } else {
            throw err;
          }
        }
      }
    } catch (err) {
      console.error("Failed to refresh word", err);
    } finally {
      setIsRefreshing(false);
    }
  };

  const config = LEVEL_CONFIG[draft.level];

  return (
    <motion.div
      layout
      initial={{ opacity: 0, y: 20 }}
      animate={{ opacity: 1, y: 0 }}
      exit={{ opacity: 0, scale: 0.95 }}
      className="group bg-white rounded-2xl shadow-sm border border-gray-100 p-6 hover:shadow-xl hover:border-blue-100 transition-all duration-300 relative overflow-hidden"
    >
      {/* Background Accent */}
      <div className={`absolute top-0 right-0 w-32 h-32 -mr-16 -mt-16 rounded-full opacity-5 transition-transform group-hover:scale-110 ${config.color.split(' ')[0]}`} />

      <div className="flex items-start justify-between mb-5 relative z-10">
        <div className="flex items-center gap-3 flex-wrap">
          {editing ? (
            <input
              value={draft.word}
              onChange={(e) => set("word", e.target.value)}
              autoFocus
              className="text-2xl font-black text-gray-900 border-b-2 border-blue-500 focus:outline-none bg-transparent w-full sm:w-auto"
            />
          ) : (
            <h2 className="text-2xl font-black text-gray-900 tracking-tight">{entry.word}</h2>
          )}
          
          <div className="flex items-center gap-2">
            {editing && (
              <div className="flex flex-col gap-2">
                <select
                  value={draft.level}
                  onChange={(e) => set("level", e.target.value as Level)}
                  className="text-xs font-bold border border-gray-200 rounded-lg px-2 py-1 focus:ring-2 focus:ring-blue-500/20 outline-none"
                >
                  {LEVELS.filter((l) => l !== "All").map((l) => (
                    <option key={l} value={l}>{l}</option>
                  ))}
                </select>
                <div className="flex flex-wrap gap-1 max-w-[200px]">
                  {SUBJECTS.map(s => (
                    <button
                      key={s}
                      onClick={() => {
                        const currentSubjects = draft.subjects || [];
                        const next = currentSubjects.includes(s)
                          ? currentSubjects.filter(x => x !== s)
                          : [...currentSubjects, s];
                        set("subjects", next);
                      }}
                      className={`text-[8px] font-bold px-1.5 py-0.5 rounded border transition-all ${
                        (draft.subjects || []).includes(s)
                          ? "bg-blue-600 text-white border-blue-600"
                          : "bg-white text-slate-400 border-slate-200"
                      }`}
                    >
                      {s}
                    </button>
                  ))}
                </div>
              </div>
            )}
          </div>
        </div>

        <div className="flex gap-2 ml-4 shrink-0">
          {editing ? (
            <>
              <motion.button
                whileHover={{ scale: 1.05 }}
                whileTap={{ scale: 0.95 }}
                onClick={save}
                className="p-2 rounded-xl bg-blue-600 text-white shadow-lg shadow-blue-200 hover:bg-blue-700 transition-colors"
              >
                <Save size={16} />
              </motion.button>
              <motion.button
                whileHover={{ scale: 1.05 }}
                whileTap={{ scale: 0.95 }}
                onClick={cancel}
                className="p-2 rounded-xl bg-gray-100 text-gray-500 hover:bg-gray-200 transition-colors"
              >
                <X size={16} />
              </motion.button>
            </>
          ) : isAdmin ? (
            <>
              <motion.button
                whileHover={{ scale: 1.05 }}
                whileTap={{ scale: 0.95 }}
                onClick={refreshWord}
                disabled={showSpinner}
                className="p-2 rounded-xl bg-amber-50 text-amber-600 hover:bg-amber-100 transition-all disabled:opacity-50"
                title="AI Refresh"
              >
                {showSpinner ? <Loader2 size={16} className="animate-spin" /> : <Sparkles size={16} />}
              </motion.button>
              <motion.button
                whileHover={{ scale: 1.05 }}
                whileTap={{ scale: 0.95 }}
                onClick={() => setEditing(true)}
                className="p-2 rounded-xl bg-gray-50 text-gray-400 hover:text-blue-600 hover:bg-blue-50 transition-all"
              >
                <Pencil size={16} />
              </motion.button>
              <motion.button
                whileHover={{ scale: 1.05 }}
                whileTap={{ scale: 0.95 }}
                onClick={() => onDelete(entry.id)}
                className="p-2 rounded-xl bg-gray-50 text-gray-400 hover:text-red-600 hover:bg-red-50 transition-all"
              >
                <Trash2 size={16} />
              </motion.button>
            </>
          ) : null}
        </div>
      </div>

      <div className="space-y-5 text-sm relative z-10">
        <Row
          editing={editing}
          view={<span className="text-lg font-bold text-blue-600 font-serif">{entry.translation}</span>}
          edit={
            <input
              value={draft.translation}
              onChange={(e) => set("translation", e.target.value)}
              className="border border-gray-200 rounded-xl px-3 py-2 w-full focus:ring-2 focus:ring-blue-500/20 outline-none text-blue-600 font-bold"
            />
          }
        />

        <Row
          editing={editing}
          view={
            <div className="flex items-start gap-3">
              <Book size={18} className="text-slate-400 mt-0.5 shrink-0" />
              <p className="text-gray-600 leading-relaxed font-medium">{entry.definition}</p>
            </div>
          }
          edit={
            <textarea
              value={draft.definition}
              onChange={(e) => set("definition", e.target.value)}
              rows={2}
              className="border border-gray-200 rounded-xl px-3 py-2 w-full focus:ring-2 focus:ring-blue-500/20 outline-none resize-none text-sm"
            />
          }
        />

        <div className="grid grid-cols-1 gap-6">
          {editing ? (
            <div className="bg-blue-50/50 p-4 rounded-xl border border-blue-100 space-y-4">
              <div className="flex items-center justify-between mb-2">
                <h4 className="text-xs font-bold text-blue-800 uppercase tracking-wider">Synonyms & Antonyms</h4>
                <button
                  onClick={suggestSynonymsAntonyms}
                  disabled={isSuggesting}
                  className="flex items-center gap-1.5 text-xs font-bold bg-white text-blue-600 px-3 py-1.5 rounded-lg shadow-sm border border-blue-200 hover:bg-blue-50 transition-colors disabled:opacity-50"
                >
                  {isSuggesting ? <Loader2 size={14} className="animate-spin" /> : <Sparkles size={14} />}
                  {isSuggesting ? "Suggesting..." : "Suggest with AI"}
                </button>
              </div>
              
              <div>
                <label className="block text-[10px] font-bold text-gray-500 uppercase tracking-widest mb-1.5">Synonyms (comma-separated)</label>
                <input
                  value={synonymsInput}
                  onChange={(e) => setSynonymsInput(e.target.value)}
                  className="w-full border border-gray-200 rounded-xl px-3 py-2 text-sm focus:ring-2 focus:ring-blue-500/20 outline-none"
                  placeholder="e.g. fast, quick, rapid"
                />
              </div>
              
              <div>
                <label className="block text-[10px] font-bold text-gray-500 uppercase tracking-widest mb-1.5">Antonyms (comma-separated)</label>
                <input
                  value={antonymsInput}
                  onChange={(e) => setAntonymsInput(e.target.value)}
                  className="w-full border border-gray-200 rounded-xl px-3 py-2 text-sm focus:ring-2 focus:ring-blue-500/20 outline-none"
                  placeholder="e.g. slow, sluggish"
                />
              </div>
            </div>
          ) : (
            <div className="grid grid-cols-2 gap-6">
              <div className="flex items-start gap-3">
                <CheckCircle size={18} className="text-emerald-400 mt-0.5 shrink-0" />
                <TagList items={entry.synonyms} color="bg-emerald-50 text-emerald-700 border-emerald-100" />
              </div>
              <div className="flex items-start gap-3">
                <XCircle size={18} className="text-rose-400 mt-0.5 shrink-0" />
                <TagList items={entry.antonyms} color="bg-rose-50 text-rose-700 border-rose-100" />
              </div>
            </div>
          )}
        </div>

        <Row
          editing={editing}
          view={
            <div className="flex items-start gap-3 bg-gray-50 rounded-xl p-3 border border-gray-100 text-gray-500 relative">
              <MessageSquare size={18} className="text-slate-400 mt-0.5 shrink-0" />
              <p className="relative z-10 italic">"{entry.example}"</p>
            </div>
          }
          edit={
            <textarea
              value={draft.example}
              onChange={(e) => set("example", e.target.value)}
              rows={2}
              className="border border-gray-200 rounded-xl px-3 py-2 w-full focus:ring-2 focus:ring-blue-500/20 outline-none resize-none text-sm italic"
            />
          }
        />

        {/* Card Footer: Badges */}
        {!editing && (
          <div className="pt-4 mt-2 border-t border-slate-50 flex flex-wrap gap-2 items-center">
            <span className={`text-[9px] font-black px-2 py-0.5 rounded-md border uppercase tracking-tighter ${config.color}`}>
              {entry.level}
            </span>
            {entry.subjects?.map(s => (
              <span key={s} className="text-[9px] font-bold px-2 py-0.5 rounded-md bg-slate-100 text-slate-500 border border-slate-200 uppercase tracking-tight flex items-center gap-1">
                <Tag size={10} className="opacity-60" />
                {s}
              </span>
            ))}
          </div>
        )}
      </div>
    </motion.div>
  );
}

function Modal({ onClose, onAdd }: { onClose: () => void; onAdd: (w: WordEntry) => void }) {
  const [form, setForm] = useState<Omit<WordEntry, "id">>(EMPTY_WORD);
  const [synonymsInput, setSynonymsInput] = useState("");
  const [antonymsInput, setAntonymsInput] = useState("");
  const [isSuggesting, setIsSuggesting] = useState(false);
  
  const set = (k: keyof Omit<WordEntry, "id">, v: any) => setForm((f) => ({ ...f, [k]: v }));
  
  const suggestSynonymsAntonyms = async () => {
    if (isSuggesting || !form.word.trim()) return;
    setIsSuggesting(true);
    try {
      const prompt = `Analyze the English word "${form.word}".
      
      TASK:
      1. Provide at least 3 synonyms.
      2. Provide at least 3 antonyms.
      
      Return valid JSON in this format:
      {
        "synonyms": ["word1", "word2", "word3"],
        "antonyms": ["word1", "word2", "word3"]
      }`;

      const response = await ai.models.generateContent({
        model,
        contents: prompt,
        config: {
          responseMimeType: "application/json",
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              synonyms: { type: Type.ARRAY, items: { type: Type.STRING } },
              antonyms: { type: Type.ARRAY, items: { type: Type.STRING } },
            }
          }
        }
      });

      const aiData = JSON.parse(response.text);
      setSynonymsInput((aiData.synonyms || []).join(", "));
      setAntonymsInput((aiData.antonyms || []).join(", "));
    } catch (err) {
      console.error("Failed to suggest synonyms and antonyms", err);
    } finally {
      setIsSuggesting(false);
    }
  };

  const submit = () => {
    if (!form.word.trim()) return;
    onAdd({
      ...form,
      id: crypto.randomUUID(),
      synonyms: synonymsInput.split(",").map(s => s.trim()).filter(Boolean),
      antonyms: antonymsInput.split(",").map(s => s.trim()).filter(Boolean),
    });
    onClose();
  };

  return (
    <motion.div
      initial={{ opacity: 0 }}
      animate={{ opacity: 1 }}
      exit={{ opacity: 0 }}
      className="fixed inset-0 bg-gray-900/60 backdrop-blur-sm flex items-center justify-center z-50 p-4"
      onClick={(e) => e.target === e.currentTarget && onClose()}
    >
      <motion.div
        initial={{ scale: 0.9, opacity: 0, y: 20 }}
        animate={{ scale: 1, opacity: 1, y: 0 }}
        exit={{ scale: 0.9, opacity: 0, y: 20 }}
        className="bg-white rounded-3xl shadow-2xl w-full max-w-xl overflow-hidden"
      >
        <div className="p-8">
          <div className="flex justify-between items-center mb-8">
            <div>
              <h2 className="text-2xl font-black text-gray-900">Add New Word</h2>
              <p className="text-sm text-gray-500">Expand your IELTS vocabulary</p>
            </div>
            <button onClick={onClose} className="p-2 rounded-xl hover:bg-gray-100 transition-colors text-gray-400">
              <X size={24} />
            </button>
          </div>

          <div className="space-y-6">
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
              <div className="sm:col-span-2">
                <label className="block text-[10px] font-bold text-gray-400 uppercase tracking-widest mb-1.5">English Word</label>
                <input
                  value={form.word}
                  onChange={(e) => set("word", e.target.value)}
                  className="w-full border border-gray-200 rounded-xl px-4 py-3 focus:ring-2 focus:ring-blue-500/20 outline-none text-lg font-bold"
                  placeholder="e.g. Ephemeral"
                />
              </div>
              <div>
                <label className="block text-[10px] font-bold text-gray-400 uppercase tracking-widest mb-1.5">Level</label>
                <select
                  value={form.level}
                  onChange={(e) => set("level", e.target.value as Level)}
                  className="w-full border border-gray-200 rounded-xl px-4 py-3 focus:ring-2 focus:ring-blue-500/20 outline-none font-bold bg-white"
                >
                  {LEVELS.filter((l) => l !== "All").map((l) => (
                    <option key={l} value={l}>{l}</option>
                  ))}
                </select>
              </div>
            </div>

            <div>
              <label className="block text-[10px] font-bold text-gray-400 uppercase tracking-widest mb-1.5">Mongolian Translation</label>
              <input
                value={form.translation}
                onChange={(e) => set("translation", e.target.value)}
                className="w-full border border-gray-200 rounded-xl px-4 py-3 focus:ring-2 focus:ring-blue-500/20 outline-none text-blue-600 font-bold"
                placeholder="Монгол орчуулга..."
              />
            </div>

            <div>
              <label className="block text-[10px] font-bold text-gray-400 uppercase tracking-widest mb-1.5">Definition</label>
              <textarea
                value={form.definition}
                onChange={(e) => set("definition", e.target.value)}
                rows={2}
                className="w-full border border-gray-200 rounded-xl px-4 py-3 focus:ring-2 focus:ring-blue-500/20 outline-none resize-none"
                placeholder="English definition..."
              />
            </div>

            <div className="bg-blue-50/50 p-4 rounded-xl border border-blue-100 space-y-4">
              <div className="flex items-center justify-between mb-2">
                <h4 className="text-xs font-bold text-blue-800 uppercase tracking-wider">Synonyms & Antonyms</h4>
                <button
                  onClick={suggestSynonymsAntonyms}
                  disabled={isSuggesting || !form.word.trim()}
                  className="flex items-center gap-1.5 text-xs font-bold bg-white text-blue-600 px-3 py-1.5 rounded-lg shadow-sm border border-blue-200 hover:bg-blue-50 transition-colors disabled:opacity-50"
                >
                  {isSuggesting ? <Loader2 size={14} className="animate-spin" /> : <Sparkles size={14} />}
                  {isSuggesting ? "Suggesting..." : "Suggest with AI"}
                </button>
              </div>
              
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-6">
                <div>
                  <label className="block text-[10px] font-bold text-gray-500 uppercase tracking-widest mb-1.5">Synonyms (comma-separated)</label>
                  <input
                    value={synonymsInput}
                    onChange={(e) => setSynonymsInput(e.target.value)}
                    className="w-full border border-gray-200 rounded-xl px-3 py-2 text-sm focus:ring-2 focus:ring-blue-500/20 outline-none"
                    placeholder="e.g. fast, quick, rapid"
                  />
                </div>
                <div>
                  <label className="block text-[10px] font-bold text-gray-500 uppercase tracking-widest mb-1.5">Antonyms (comma-separated)</label>
                  <input
                    value={antonymsInput}
                    onChange={(e) => setAntonymsInput(e.target.value)}
                    className="w-full border border-gray-200 rounded-xl px-3 py-2 text-sm focus:ring-2 focus:ring-blue-500/20 outline-none"
                    placeholder="e.g. slow, sluggish"
                  />
                </div>
              </div>
            </div>

            <div>
              <label className="block text-[10px] font-bold text-gray-400 uppercase tracking-widest mb-1.5">Example Sentence</label>
              <textarea
                value={form.example}
                onChange={(e) => set("example", e.target.value)}
                rows={2}
                className="w-full border border-gray-200 rounded-xl px-4 py-3 focus:ring-2 focus:ring-blue-500/20 outline-none resize-none italic"
                placeholder="How is it used in a sentence?"
              />
            </div>
          </div>

          <div className="flex gap-4 mt-10">
            <motion.button
              whileHover={{ scale: 1.02 }}
              whileTap={{ scale: 0.98 }}
              onClick={submit}
              className="flex-1 bg-blue-600 text-white py-4 rounded-2xl font-black text-lg shadow-xl shadow-blue-200 hover:bg-blue-700 transition-all"
            >
              Add to Dictionary
            </motion.button>
            <button
              onClick={onClose}
              className="px-8 py-4 rounded-2xl border-2 border-gray-100 text-gray-500 font-bold hover:bg-gray-50 transition-all"
            >
              Cancel
            </button>
          </div>
        </div>
      </motion.div>
    </motion.div>
  );
}

// --- Import Components ---

interface ImportStats {
  total: number;
  processed: number;
  definitions: number;
  synonyms: number;
  antonyms: number;
  examples: number;
  subjects: number;
  errors: number;
}

function ImportModal({ onClose, onImport }: { onClose: () => void; onImport: (words: WordEntry[]) => void }) {
  const [file, setFile] = useState<File | null>(null);
  const [headers, setHeaders] = useState<string[]>([]);
  const [excelData, setExcelData] = useState<any[] | null>(null);
  const [mapping, setMapping] = useState<Record<string, string>>({
    word: "",
    translation: "",
    definition: "",
    synonyms: "",
    antonyms: "",
    example: "",
    subject: "",
  });
  const [selectedLevel, setSelectedLevel] = useState<Level>("B1");
  const [batchSubjects, setBatchSubjects] = useState<string[]>([]);
  const [forceAI, setForceAI] = useState(false);
  const [isSuggestingSubject, setIsSuggestingSubject] = useState(false);
  const [status, setStatus] = useState<"idle" | "mapping" | "processing" | "complete">("idle");
  const [progress, setProgress] = useState<ImportStats>({ total: 0, processed: 0, definitions: 0, synonyms: 0, antonyms: 0, examples: 0, subjects: 0, errors: 0 });
  const [isCancelled, setIsCancelled] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const cancelRef = useRef(false);

  const autoMap = (fields: string[]) => {
    const newMapping = { ...mapping };
    fields.forEach(h => {
      const low = h.toLowerCase();
      if (low.includes("word") || low.includes("english")) newMapping.word = h;
      if (low.includes("translation") || low.includes("mongol")) newMapping.translation = h;
      if (low.includes("definition") || low.includes("meaning")) newMapping.definition = h;
      if (low.includes("synonym")) newMapping.synonyms = h;
      if (low.includes("antonym")) newMapping.antonyms = h;
      if (low.includes("example")) newMapping.example = h;
      if (low.includes("subject") || low.includes("topic") || low.includes("category")) newMapping.subject = h;
    });
    setMapping(newMapping);
  };

  const suggestSubject = async () => {
    if (!mapping.word || isSuggestingSubject) return;
    setIsSuggestingSubject(true);
    try {
      let sampleWords: string[] = [];
      if (excelData) {
        sampleWords = excelData.slice(0, 20).map(row => row[mapping.word]).filter(Boolean);
      } else if (file) {
        await new Promise((resolve) => {
          Papa.parse(file, {
            header: true,
            preview: 20,
            complete: (results) => {
              sampleWords = results.data.map((row: any) => row[mapping.word]).filter(Boolean);
              resolve(null);
            }
          });
        });
      }

      if (sampleWords.length === 0) return;

      const prompt = `Analyze this list of English words and suggest the single most appropriate IELTS subject category from this list: ${SUBJECTS.join(", ")}.
      
      STRICT INSTRUCTIONS:
      1. If the words are primarily technical or related to specific industries (e.g., geology, mining, engineering, medicine, law), prioritize the most relevant category like WORK, SCIENCE-TECHNOLOGY, or LAW-CRIME.
      2. Return ONLY the category name from the provided list.
      
      Words: ${sampleWords.join(", ")}`;

      const response = await ai.models.generateContent({
        model,
        contents: prompt
      });

      const suggestion = response.text.trim();
      const matched = SUBJECTS.find(s => suggestion.toUpperCase().includes(s.toUpperCase()));
      if (matched) {
        setBatchSubjects([matched]);
      }
    } catch (err) {
      console.error("Failed to suggest subject", err);
    } finally {
      setIsSuggestingSubject(false);
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement> | File) => {
    const f = e instanceof File ? e : e.target.files?.[0];
    if (!f) return;
    setFile(f);
    const isExcel = f.name.endsWith(".xlsx") || f.name.endsWith(".xls");

    if (isExcel) {
      const reader = new FileReader();
      reader.onload = (evt) => {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: "binary" });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const data = XLSX.utils.sheet_to_json(ws, { header: 1 });
        if (data.length > 0) {
          const headers = data[0] as string[];
          setHeaders(headers);
          const rows = XLSX.utils.sheet_to_json(ws);
          setExcelData(rows);
          setStatus("mapping");
          autoMap(headers);
        }
      };
      reader.readAsBinaryString(f);
    } else {
      setExcelData(null);
      Papa.parse(f, {
        header: true,
        preview: 1,
        complete: (results) => {
          if (results.meta.fields) {
            setHeaders(results.meta.fields);
            setStatus("mapping");
            autoMap(results.meta.fields);
          }
        },
      });
    }
  };

  const processRows = async (rows: any[]) => {
    setProgress(prev => ({ ...prev, total: rows.length }));
    const importedWords: WordEntry[] = [];
    const sleep = (ms: number) => new Promise(resolve => setTimeout(resolve, ms));

    for (let i = 0; i < rows.length; i++) {
      if (cancelRef.current) break;

      const row = rows[i];
      const word = row[mapping.word];
      const translation = row[mapping.translation];

      if (!word || !translation) {
        setProgress(prev => ({ ...prev, processed: prev.processed + 1, errors: prev.errors + 1 }));
        continue;
      }

      let definition = mapping.definition ? String(row[mapping.definition] || "").trim() : "";
      let synonymsStr = mapping.synonyms ? String(row[mapping.synonyms] || "").trim() : "";
      let antonymsStr = mapping.antonyms ? String(row[mapping.antonyms] || "").trim() : "";
      let example = mapping.example ? String(row[mapping.example] || "").trim() : "";
      let rowSubject = mapping.subject ? String(row[mapping.subject] || "").trim() : "";

      const needsAI = !definition || !synonymsStr || !antonymsStr || !example || forceAI;
      let aiGenerated = { definition: false, synonyms: false, antonyms: false, example: false };

      if (needsAI) {
        let retries = 3;
        let success = false;
        while (retries > 0 && !success && !cancelRef.current) {
          try {
            const prompt = `You are an IELTS vocabulary expert. I am importing a vocabulary list and need you to fill in the missing gaps for the word "${word}" (Translation: ${translation}).
            
            STRICT INSTRUCTIONS:
            1. ONLY provide data for the fields listed as "MISSING" below.
            2. If a field is NOT missing, return an empty string or empty array for that field in the JSON.
            3. The "forceAI" flag is ${forceAI ? "ON" : "OFF"}. If ON, you MUST provide new Synonyms and Antonyms even if they aren't strictly missing.
            
            MISSING FIELDS TO GENERATE:
            - Definition: ${!definition ? "YES" : "NO"}
            - Synonyms: ${(!synonymsStr || forceAI) ? "YES" : "NO"}
            - Antonyms: ${(!antonymsStr || forceAI) ? "YES" : "NO"}
            - Example: ${!example ? "YES" : "NO"}
            
            Return the result in valid JSON format.`;

            const response = await ai.models.generateContent({
              model,
              contents: prompt,
              config: {
                responseMimeType: "application/json",
                responseSchema: {
                  type: Type.OBJECT,
                  properties: {
                    definition: { type: Type.STRING },
                    synonyms: { type: Type.ARRAY, items: { type: Type.STRING } },
                    antonyms: { type: Type.ARRAY, items: { type: Type.STRING } },
                    example: { type: Type.STRING },
                  }
                }
              }
            });

            const aiData = JSON.parse(response.text);
            if (!definition && aiData.definition) {
              definition = aiData.definition;
              aiGenerated.definition = true;
            }
            if ((!synonymsStr || forceAI) && aiData.synonyms) {
              synonymsStr = Array.isArray(aiData.synonyms) ? aiData.synonyms.join(", ") : aiData.synonyms;
              aiGenerated.synonyms = true;
            }
            if ((!antonymsStr || forceAI) && aiData.antonyms) {
              antonymsStr = Array.isArray(aiData.antonyms) ? aiData.antonyms.join(", ") : aiData.antonyms;
              aiGenerated.antonyms = true;
            }
            if (!example && aiData.example) {
              example = aiData.example;
              aiGenerated.example = true;
            }
            success = true;
            await sleep(1000);
          } catch (err: any) {
            if (err?.message?.includes("429") || err?.status === "RESOURCE_EXHAUSTED") {
              console.warn(`Rate limit hit for "${word}". Retrying in 5s...`);
              await sleep(5000);
              retries--;
            } else {
              console.error("AI Generation failed for", word, err);
              break;
            }
          }
        }
        if (!success) {
          setProgress(prev => ({ ...prev, errors: prev.errors + 1 }));
        }
      }

      const finalSubjects = new Set<string>(batchSubjects);
      if (rowSubject) {
        const matched = getSubjectMatch(rowSubject);
        if (matched) finalSubjects.add(matched);
      }

      importedWords.push({
        id: crypto.randomUUID(),
        word,
        translation,
        level: selectedLevel,
        subjects: Array.from(finalSubjects),
        definition: definition || "No definition provided",
        synonyms: synonymsStr ? synonymsStr.split(",").map((s: string) => s.trim()) : [],
        antonyms: antonymsStr ? antonymsStr.split(",").map((s: string) => s.trim()) : [],
        example: example || "No example provided",
      });

      setProgress(prev => ({
        ...prev,
        processed: i + 1,
        definitions: prev.definitions + (aiGenerated.definition ? 1 : 0),
        synonyms: prev.synonyms + (aiGenerated.synonyms ? 1 : 0),
        antonyms: prev.antonyms + (aiGenerated.antonyms ? 1 : 0),
        examples: prev.examples + (aiGenerated.example ? 1 : 0),
      }));
    }

    // --- Batch Subject Categorization ---
    const wordsToCategorize = importedWords.filter(w => w.subjects.length === 0);
    if (wordsToCategorize.length > 0 && !cancelRef.current) {
      const chunkSize = 20;
      for (let i = 0; i < wordsToCategorize.length; i += chunkSize) {
        if (cancelRef.current) break;
        const chunk = wordsToCategorize.slice(i, i + chunkSize);
        
        let retries = 3;
        let success = false;
        
        while (retries > 0 && !success && !cancelRef.current) {
          try {
            const wordList = chunk.map(w => w.word).join(", ");
            const prompt = `Analyze these English words and assign each one to the MOST RELEVANT category from this list: ${SUBJECTS.join(", ")}.
            
            STRICT INSTRUCTIONS:
            1. If a word is technical or industry-specific (e.g., geology, mining, engineering, medicine, legal terms), you MUST prioritize assigning it to WORK, SCIENCE-TECHNOLOGY, HEALTH, or LAW-CRIME respectively.
            2. For general academic or professional terms, prefer WORK or EDUCATION-STUDY.
            3. Return a JSON object where keys are the words and values are the category names.
            
            Words: ${wordList}`;

            const response = await ai.models.generateContent({
              model,
              contents: prompt,
              config: {
                responseMimeType: "application/json",
                responseSchema: {
                  type: Type.OBJECT,
                  additionalProperties: { type: Type.STRING }
                }
              }
            });

            const categorization = JSON.parse(response.text);
            importedWords.forEach(w => {
              if (w.subjects.length === 0 && categorization[w.word]) {
                const cat = categorization[w.word];
                const matched = getSubjectMatch(cat);
                if (matched) {
                  w.subjects = [matched];
                  setProgress(prev => ({ ...prev, subjects: prev.subjects + 1 }));
                }
              }
            });
            success = true;
            await sleep(2000); // Delay between chunks
          } catch (err: any) {
            if (err?.message?.includes("429") || err?.status === "RESOURCE_EXHAUSTED") {
              console.warn(`Rate limit hit during batch categorization. Retrying in 10s...`);
              await sleep(10000);
              retries--;
            } else {
              console.error("Batch categorization failed", err);
              break;
            }
          }
        }
      }
    }

    if (!cancelRef.current) {
      onImport(importedWords);
      setStatus("complete");
    }
  };

  const startImport = async () => {
    if (!file || !mapping.word || !mapping.translation) return;

    setStatus("processing");
    cancelRef.current = false;

    if (excelData) {
      processRows(excelData);
    } else {
      Papa.parse(file, {
        header: true,
        skipEmptyLines: true,
        complete: async (results) => {
          processRows(results.data);
        },
      });
    }
  };

  const onDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const onDragLeave = () => {
    setIsDragging(false);
  };

  const onDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const f = e.dataTransfer.files?.[0];
    if (f) handleFileChange(f);
  };

  const cancelImport = () => {
    cancelRef.current = true;
    setIsCancelled(true);
  };

  return (
    <motion.div
      initial={{ opacity: 0 }}
      animate={{ opacity: 1 }}
      exit={{ opacity: 0 }}
      className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center z-50 p-4"
    >
      <motion.div
        initial={{ scale: 0.9, opacity: 0, y: 20 }}
        animate={{ scale: 1, opacity: 1, y: 0 }}
        className="bg-white rounded-[2rem] shadow-2xl w-full max-w-2xl overflow-hidden"
      >
        <div className="p-8">
          <div className="flex justify-between items-center mb-8">
            <div>
              <h2 className="text-2xl font-black text-slate-900">Smart Hybrid Import</h2>
              <p className="text-sm text-slate-500 font-medium">Import vocabulary and let AI fill the blanks</p>
            </div>
            {status !== "processing" && (
              <button onClick={onClose} className="p-2 rounded-xl hover:bg-slate-100 transition-colors text-slate-400">
                <X size={24} />
              </button>
            )}
          </div>

          {status === "idle" && (
            <div
              onDragOver={onDragOver}
              onDragLeave={onDragLeave}
              onDrop={onDrop}
              className={`flex flex-col items-center justify-center py-12 border-2 border-dashed rounded-3xl bg-slate-50/50 group transition-all ${
                isDragging ? "border-blue-500 bg-blue-50/50" : "border-slate-200 hover:border-blue-400"
              }`}
            >
              <div className="bg-white p-4 rounded-2xl shadow-sm mb-4 group-hover:scale-110 transition-transform">
                <Upload size={32} className="text-blue-600" />
              </div>
              <p className="text-slate-900 font-bold mb-1">Upload your file</p>
              <p className="text-slate-500 text-xs font-medium mb-6">Supports .csv, .xlsx, and .xls</p>
              <label className="bg-blue-600 text-white px-6 py-3 rounded-xl font-bold cursor-pointer hover:bg-blue-700 transition-all shadow-lg shadow-blue-200">
                Choose File
                <input type="file" accept=".csv,.xlsx,.xls" className="hidden" onChange={handleFileChange} />
              </label>
            </div>
          )}

          {status === "mapping" && (
            <div className="space-y-6">
              <div className="bg-blue-50 p-4 rounded-2xl border border-blue-100 flex items-center gap-4">
                <div className="bg-white p-2 rounded-lg shadow-sm">
                  <FileText size={20} className="text-blue-600" />
                </div>
                <div>
                  <p className="text-sm font-bold text-blue-900">{file?.name}</p>
                  <p className="text-[10px] font-black text-blue-400 uppercase tracking-widest">File Loaded Successfully</p>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-6">
                <div className="space-y-6">
                  <div>
                    <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2">Target Level</label>
                    <select
                      value={selectedLevel}
                      onChange={(e) => setSelectedLevel(e.target.value as Level)}
                      className="w-full border border-slate-200 rounded-xl px-4 py-3 focus:ring-4 focus:ring-blue-500/10 focus:border-blue-500 outline-none font-bold bg-white"
                    >
                      {LEVELS.filter(l => l !== "All").map(l => (
                        <option key={l} value={l}>{l} — {LEVEL_CONFIG[l as Level].label}</option>
                      ))}
                    </select>
                  </div>
                  <div className="bg-slate-50 p-4 rounded-2xl border border-slate-100">
                    <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-3">Batch Subjects</label>
                    <div className="grid grid-cols-2 gap-2">
                      {SUBJECTS.map(s => {
                        const isSelected = batchSubjects.includes(s);
                        return (
                          <button
                            key={s}
                            onClick={() => setBatchSubjects(prev => 
                              isSelected ? prev.filter(x => x !== s) : [...prev, s]
                            )}
                            className={`text-[8px] font-bold px-2 py-1.5 rounded-lg border transition-all text-left leading-tight ${
                              isSelected 
                                ? "bg-blue-600 text-white border-blue-600 shadow-md" 
                                : "bg-white text-slate-500 border-slate-200 hover:border-blue-300"
                            }`}
                          >
                            {s}
                          </button>
                        );
                      })}
                    </div>
                  </div>
                  <div className="bg-slate-50 p-4 rounded-2xl border border-slate-100">
                    <label className="flex items-center gap-3 cursor-pointer group">
                      <div className="relative flex items-center">
                        <input
                          type="checkbox"
                          checked={forceAI}
                          onChange={(e) => setForceAI(e.target.checked)}
                          className="peer h-5 w-5 cursor-pointer appearance-none rounded border border-slate-300 bg-white checked:border-blue-600 checked:bg-blue-600 transition-all"
                        />
                        <CheckCircle2 className="absolute h-5 w-5 text-white opacity-0 peer-checked:opacity-100 transition-opacity pointer-events-none" />
                      </div>
                      <span className="text-xs font-bold text-slate-600 group-hover:text-slate-900 transition-colors">
                        AI creates every word's Synonyms/Antonyms regardless of file content.
                      </span>
                    </label>
                  </div>
                </div>
                <div className="space-y-4">
                  <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Column Mapping</p>
                  {Object.keys(mapping).map(key => (
                    <div key={key} className="flex items-center gap-3">
                      <span className="w-24 text-xs font-bold text-slate-600 capitalize">{key} {key === 'word' || key === 'translation' ? '*' : ''}</span>
                      <div className="flex-1 flex gap-2">
                        <select
                          value={mapping[key]}
                          onChange={(e) => setMapping(prev => ({ ...prev, [key]: e.target.value }))}
                          className="flex-1 border border-slate-200 rounded-lg px-3 py-2 text-xs font-bold outline-none focus:border-blue-500"
                        >
                          <option value="">-- Skip / AI Generate --</option>
                          {headers.map(h => <option key={h} value={h}>{h}</option>)}
                        </select>
                        {key === 'subject' && mapping[key] === "" && (
                          <button
                            onClick={suggestSubject}
                            disabled={isSuggestingSubject || !mapping.word}
                            className="p-2 rounded-lg bg-amber-50 text-amber-600 border border-amber-100 hover:bg-amber-100 transition-all shadow-sm flex items-center justify-center disabled:opacity-50"
                            title="Suggest Subject via AI"
                          >
                            {isSuggestingSubject ? <Loader2 size={14} className="animate-spin" /> : <Sparkles size={14} />}
                          </button>
                        )}
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              <motion.button
                whileHover={{ scale: 1.02 }}
                whileTap={{ scale: 0.98 }}
                onClick={startImport}
                disabled={!mapping.word || !mapping.translation}
                className="w-full bg-blue-600 text-white py-4 rounded-2xl font-black text-lg shadow-xl shadow-blue-200 hover:bg-blue-700 transition-all disabled:opacity-50 disabled:shadow-none"
              >
                Start Smart Import
              </motion.button>
            </div>
          )}

          {status === "processing" && (
            <div className="py-8 text-center">
              <div className="relative w-32 h-32 mx-auto mb-8">
                <svg className="w-full h-full" viewBox="0 0 100 100">
                  <circle className="text-slate-100 stroke-current" strokeWidth="8" fill="transparent" r="40" cx="50" cy="50" />
                  <circle
                    className="text-blue-600 stroke-current"
                    strokeWidth="8"
                    strokeLinecap="round"
                    fill="transparent"
                    r="40"
                    cx="50"
                    cy="50"
                    strokeDasharray={251.2}
                    strokeDashoffset={251.2 - (251.2 * progress.processed) / progress.total}
                    transform="rotate(-90 50 50)"
                  />
                </svg>
                <div className="absolute inset-0 flex flex-col items-center justify-center">
                  <span className="text-2xl font-black text-slate-900">{Math.round((progress.processed / progress.total) * 100)}%</span>
                </div>
              </div>

              <h3 className="text-xl font-black text-slate-900 mb-2">Processing Vocabulary</h3>
              <p className="text-slate-500 font-medium mb-8">
                Processed {progress.processed} of {progress.total} words...
              </p>

              <div className="grid grid-cols-4 gap-4 mb-10">
                <div className="bg-slate-50 p-3 rounded-2xl border border-slate-100">
                  <p className="text-lg font-black text-blue-600">{progress.definitions}</p>
                  <p className="text-[8px] font-black text-slate-400 uppercase tracking-widest">AI Definitions</p>
                </div>
                <div className="bg-slate-50 p-3 rounded-2xl border border-slate-100">
                  <p className="text-lg font-black text-emerald-600">{progress.synonyms}</p>
                  <p className="text-[8px] font-black text-slate-400 uppercase tracking-widest">AI Synonyms</p>
                </div>
                <div className="bg-slate-50 p-3 rounded-2xl border border-slate-100">
                  <p className="text-lg font-black text-rose-600">{progress.antonyms}</p>
                  <p className="text-[8px] font-black text-slate-400 uppercase tracking-widest">AI Antonyms</p>
                </div>
                <div className="bg-slate-50 p-3 rounded-2xl border border-slate-100">
                  <p className="text-lg font-black text-indigo-600">{progress.examples}</p>
                  <p className="text-[8px] font-black text-slate-400 uppercase tracking-widest">AI Examples</p>
                </div>
                <div className="bg-slate-50 p-3 rounded-2xl border border-slate-100">
                  <p className="text-lg font-black text-amber-600">{progress.subjects}</p>
                  <p className="text-[8px] font-black text-slate-400 uppercase tracking-widest">AI Subjects</p>
                </div>
              </div>

              <button
                onClick={cancelImport}
                className="px-8 py-3 rounded-xl border-2 border-red-100 text-red-600 font-bold hover:bg-red-50 transition-all flex items-center gap-2 mx-auto"
              >
                <X size={18} />
                Cancel Import
              </button>
            </div>
          )}

          {status === "complete" && (
            <div className="py-8 text-center">
              <div className="bg-emerald-100 w-20 h-20 rounded-3xl flex items-center justify-center mx-auto mb-6 shadow-lg shadow-emerald-100">
                <CheckCircle2 size={40} className="text-emerald-600" />
              </div>
              <h3 className="text-3xl font-black text-slate-900 mb-2">Import Complete! 🎉</h3>
              <p className="text-slate-500 font-medium mb-8">
                {progress.processed} words added to Level {selectedLevel}.
              </p>

              <div className="bg-slate-50 rounded-3xl p-6 mb-8 text-left space-y-3">
                <div className="text-xs font-bold text-slate-600 flex items-center gap-2">
                  <div className="w-1.5 h-1.5 rounded-full bg-blue-500" />
                  AI successfully generated {progress.definitions} definitions.
                </div>
                <div className="text-xs font-bold text-slate-600 flex items-center gap-2">
                  <div className="w-1.5 h-1.5 rounded-full bg-emerald-500" />
                  AI successfully generated {progress.synonyms} synonyms.
                </div>
                <div className="text-xs font-bold text-slate-600 flex items-center gap-2">
                  <div className="w-1.5 h-1.5 rounded-full bg-rose-500" />
                  AI successfully generated {progress.antonyms} antonyms.
                </div>
                <div className="text-xs font-bold text-slate-600 flex items-center gap-2">
                  <div className="w-1.5 h-1.5 rounded-full bg-indigo-500" />
                  AI successfully generated {progress.examples} examples.
                </div>
                <div className="text-xs font-bold text-slate-600 flex items-center gap-2">
                  <div className="w-1.5 h-1.5 rounded-full bg-amber-500" />
                  AI successfully categorized {progress.subjects} words.
                </div>
                {progress.errors > 0 && (
                  <div className="text-xs font-bold text-red-500 flex items-center gap-2">
                    <AlertCircle size={14} />
                    Failed to process {progress.errors} words due to errors.
                  </div>
                )}
              </div>

              <button
                onClick={onClose}
                className="w-full bg-slate-900 text-white py-4 rounded-2xl font-black text-lg hover:bg-slate-800 transition-all"
              >
                Back to Dictionary
              </button>
            </div>
          )}
        </div>
      </motion.div>
    </motion.div>
  );
}

// --- Main App ---

function DictionaryApp({ isAdmin }: { isAdmin: boolean }) {
  const [words, setWords] = useState<WordEntry[]>([]);
  const [level, setLevel] = useState<Level | "All">("All");
  const [selectedSubjects, setSelectedSubjects] = useState<string[]>([]);
  const [search, setSearch] = useState("");
  const [modal, setModal] = useState(false);
  const [importModal, setImportModal] = useState(false);
  const [expandedSections, setExpandedSections] = useState<Record<string, boolean>>({ levels: true, subjects: true });
  const [isLoading, setIsLoading] = useState(true);
  const [isOffline, setIsOffline] = useState(false);

  useEffect(() => {
    const q = query(collection(db, 'words'), orderBy('createdAt', 'desc'));
    const unsubscribe = onSnapshot(q, { includeMetadataChanges: true }, (snapshot) => {
      const wordsData = snapshot.docs.map(doc => ({
        ...doc.data(),
        id: doc.id
      })) as WordEntry[];
      console.log("Total words found in DB:", wordsData.length, "From Cache:", snapshot.metadata.fromCache);
      setWords(wordsData);
      setIsOffline(snapshot.metadata.fromCache);
      setIsLoading(false);
    }, (error) => {
      console.error("Error fetching words:", error);
      setIsLoading(false);
    });

    return () => unsubscribe();
  }, []);

  const update = async (updated: WordEntry) => {
    try {
      await setDoc(doc(db, 'words', updated.id), updated);
    } catch (error) {
      console.error("Error updating word:", error);
    }
  };

  const remove = async (id: string) => {
    try {
      await deleteDoc(doc(db, 'words', id));
    } catch (error) {
      console.error("Error deleting word:", error);
    }
  };

  const add = async (w: WordEntry) => {
    try {
      // Use the provided ID or generate a new one
      const idToUse = w.id || crypto.randomUUID();
      const wordToSave = { ...w, id: idToUse, createdAt: Date.now() };
      await setDoc(doc(db, 'words', idToUse), wordToSave);
    } catch (error) {
      console.error("Error adding word:", error);
    }
  };

  const addBatch = async (newWords: WordEntry[]) => {
    try {
      const batch = writeBatch(db);
      newWords.forEach(nw => {
        const idToUse = nw.id || crypto.randomUUID();
        const wordRef = doc(db, 'words', idToUse);
        batch.set(wordRef, { ...nw, id: idToUse, createdAt: Date.now() });
      });
      await batch.commit();
    } catch (error) {
      console.error("Error adding batch of words:", error);
    }
  };

  const toggleSubject = (s: string) => {
    setSelectedSubjects(prev => 
      prev.includes(s) ? prev.filter(x => x !== s) : [...prev, s]
    );
  };

  const filtered = useMemo(() => {
    return words.filter((w) => {
      const lvlMatch = level === "All" || w.level === level;
      const wSubjects = w.subjects || [];
      const subjectMatch = selectedSubjects.length === 0 || 
        selectedSubjects.some(s => wSubjects.includes(s));
      
      const q = search.toLowerCase();
      const searchMatch =
        !q ||
        w.word.toLowerCase().includes(q) ||
        w.translation.toLowerCase().includes(q) ||
        w.definition.toLowerCase().includes(q);
      return lvlMatch && subjectMatch && searchMatch;
    });
  }, [words, level, selectedSubjects, search]);

  const toggleSection = (section: string) => {
    setExpandedSections(prev => ({ ...prev, [section]: !prev[section] }));
  };

  return (
    <div className="min-h-screen bg-[#F8FAFC] flex font-sans text-slate-900">
      {/* Sidebar */}
      <aside className="w-72 shrink-0 bg-white border-r border-slate-200 flex flex-col sticky top-0 h-screen hidden lg:flex">
        <div className="p-8">
          <div className="flex items-center gap-3 text-blue-600 mb-2">
            <div className="bg-blue-600 p-2 rounded-xl text-white shadow-lg shadow-blue-200">
              <BookOpen size={24} />
            </div>
            <h1 className="font-black text-xl tracking-tighter">IELTS DICT</h1>
          </div>
          <p className="text-xs font-bold text-slate-400 uppercase tracking-[0.2em]">Vocabulary Builder</p>
        </div>

        <nav className="px-4 flex-1 space-y-2 overflow-y-auto pb-8">
          {/* Levels Accordion */}
          <div className="space-y-1">
            <button 
              onClick={() => toggleSection('levels')}
              className="w-full flex items-center justify-between px-4 py-2 text-[10px] font-black text-slate-400 uppercase tracking-widest hover:text-slate-600 transition-colors"
            >
              <div className="flex items-center gap-2">
                <Layers size={14} />
                Proficiency Levels
              </div>
              <ChevronDown size={14} className={`transition-transform duration-300 ${expandedSections.levels ? '' : '-rotate-90'}`} />
            </button>
            
            <AnimatePresence initial={false}>
              {expandedSections.levels && (
                <motion.div
                  initial={{ height: 0, opacity: 0 }}
                  animate={{ height: 'auto', opacity: 1 }}
                  exit={{ height: 0, opacity: 0 }}
                  className="overflow-hidden space-y-1"
                >
                  {LEVELS.map((l) => {
                    const isActive = level === l;
                    const config = l !== "All" ? LEVEL_CONFIG[l] : null;
                    return (
                      <button
                        key={l}
                        onClick={() => setLevel(l)}
                        className={`w-full flex items-center justify-between px-4 py-3 rounded-xl text-sm font-bold transition-all group ${
                          isActive
                            ? "bg-blue-50 text-blue-600 shadow-sm"
                            : "text-slate-500 hover:bg-slate-50 hover:text-slate-900"
                        }`}
                      >
                        <div className="flex items-center gap-3">
                          <div className={`w-2 h-2 rounded-full ${isActive ? "bg-blue-600" : config ? config.color.split(' ')[0] : "bg-slate-300"}`} />
                          {l === "All" ? "All Vocabulary" : `Level ${l}`}
                        </div>
                        {isActive ? (
                          <ChevronRight size={14} />
                        ) : (
                          <span className="text-[10px] opacity-0 group-hover:opacity-100 transition-opacity">
                            {config?.label || "Browse"}
                          </span>
                        )}
                      </button>
                    );
                  })}
                </motion.div>
              )}
            </AnimatePresence>
          </div>

          {/* Subjects Accordion */}
          <div className="space-y-1 pt-4">
            <button 
              onClick={() => toggleSection('subjects')}
              className="w-full flex items-center justify-between px-4 py-2 text-[10px] font-black text-slate-400 uppercase tracking-widest hover:text-slate-600 transition-colors"
            >
              <div className="flex items-center gap-2">
                <Tag size={14} />
                IELTS Subjects
              </div>
              <ChevronDown size={14} className={`transition-transform duration-300 ${expandedSections.subjects ? '' : '-rotate-90'}`} />
            </button>
            
            <AnimatePresence initial={false}>
              {expandedSections.subjects && (
                <motion.div
                  initial={{ height: 0, opacity: 0 }}
                  animate={{ height: 'auto', opacity: 1 }}
                  exit={{ height: 0, opacity: 0 }}
                  className="overflow-hidden space-y-1"
                >
                  {SUBJECTS.map((s) => {
                    const isActive = selectedSubjects.includes(s);
                    return (
                      <button
                        key={s}
                        onClick={() => toggleSubject(s)}
                        className={`w-full flex items-center gap-3 px-4 py-2 rounded-xl text-[10px] font-bold transition-all text-left leading-tight ${
                          isActive
                            ? "bg-indigo-50 text-indigo-600 shadow-sm"
                            : "text-slate-500 hover:bg-slate-50 hover:text-slate-900"
                        }`}
                      >
                        <div className={`w-1.5 h-1.5 rounded-full shrink-0 ${isActive ? "bg-indigo-600" : "bg-slate-200"}`} />
                        {s}
                      </button>
                    );
                  })}
                  {selectedSubjects.length > 0 && (
                    <button 
                      onClick={() => setSelectedSubjects([])}
                      className="w-full text-center py-2 text-[10px] font-black text-red-400 hover:text-red-600 transition-colors uppercase tracking-widest"
                    >
                      Clear Subjects
                    </button>
                  )}
                </motion.div>
              )}
            </AnimatePresence>
          </div>
        </nav>

        <div className="p-8 border-t border-slate-100 space-y-4">
          {isAdmin && (
            <button
              onClick={() => setImportModal(true)}
              className="w-full flex items-center justify-center gap-2 bg-slate-900 text-white py-3 rounded-xl font-bold hover:bg-slate-800 transition-all shadow-lg shadow-slate-200"
            >
              <Upload size={18} />
              Import CSV
            </button>
          )}
          <div className="bg-slate-50 rounded-2xl p-4 flex items-center gap-4">
            <div className="bg-white p-2 rounded-lg shadow-sm">
              <GraduationCap size={20} className="text-blue-600" />
            </div>
            <div>
              <p className="text-xs font-black text-slate-900">{words.length} Words</p>
              <p className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">In Dictionary</p>
            </div>
          </div>
        </div>
      </aside>

      {/* Main Content */}
      <main className="flex-1 overflow-y-auto">
        {isOffline && (
          <div className="bg-amber-50 border-b border-amber-200 px-6 py-3 flex items-center justify-between">
            <div className="flex items-center gap-3 text-amber-800">
              <AlertCircle size={18} className="shrink-0" />
              <p className="text-sm font-medium">
                <strong>Connection Blocked:</strong> Your browser or network is blocking the connection to the database. 
                <span className="hidden md:inline"> To fix this, click the <strong>"Open in New Tab"</strong> icon at the top right of the preview window, or disable your adblocker.</span>
              </p>
            </div>
          </div>
        )}
        <div className="max-w-5xl mx-auto px-6 py-12">
          {/* Header Section */}
          <div className="flex flex-col md:flex-row md:items-end justify-between gap-6 mb-12">
            <div className="space-y-2">
              <h2 className="text-4xl font-black text-slate-900 tracking-tight">
                {level === "All" ? "Your Vocabulary" : `Level ${level} Words`}
              </h2>
              <p className="text-slate-500 font-medium">
                {filtered.length} entries found matching your criteria
              </p>
            </div>

            <div className="relative w-full md:w-96 group">
              <Search
                size={20}
                className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 group-focus-within:text-blue-600 transition-colors"
              />
              <input
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search words, definitions..."
                className="w-full pl-12 pr-6 py-4 bg-white border border-slate-200 rounded-2xl shadow-sm focus:ring-4 focus:ring-blue-500/10 focus:border-blue-500 outline-none transition-all font-medium"
              />
            </div>
          </div>

          {/* Grid */}
          <AnimatePresence mode="popLayout">
            {isLoading ? (
              <motion.div
                initial={{ opacity: 0, scale: 0.9 }}
                animate={{ opacity: 1, scale: 1 }}
                className="flex flex-col items-center justify-center py-32 text-center"
              >
                <Loader2 size={64} className="text-blue-600 animate-spin mb-6" />
                <h3 className="text-2xl font-black text-slate-900 mb-2">Loading Dictionary...</h3>
                <p className="text-slate-500 max-w-xs mx-auto font-medium">
                  Fetching the latest vocabulary from the cloud.
                </p>
              </motion.div>
            ) : filtered.length === 0 ? (
              <motion.div
                initial={{ opacity: 0, scale: 0.9 }}
                animate={{ opacity: 1, scale: 1 }}
                className="flex flex-col items-center justify-center py-32 text-center"
              >
                <div className="bg-white p-8 rounded-[2.5rem] shadow-xl shadow-slate-200/50 mb-6">
                  <BookOpen size={64} className="text-slate-200" />
                </div>
                <h3 className="text-2xl font-black text-slate-900 mb-2">No words found</h3>
                <p className="text-slate-500 max-w-xs mx-auto font-medium">
                  Try adjusting your filters or search terms to find what you're looking for.
                </p>
              </motion.div>
            ) : (
              <motion.div layout className="grid grid-cols-1 md:grid-cols-2 gap-6">
                {filtered.map((w) => (
                  <WordCard 
                    key={w.id} 
                    entry={w} 
                    onSave={update} 
                    onDelete={remove} 
                    isAdmin={isAdmin}
                  />
                ))}
              </motion.div>
            )}
          </AnimatePresence>
        </div>
      </main>

      {/* Mobile FAB */}
      {isAdmin && (
        <motion.button
          whileHover={{ scale: 1.1, rotate: 90 }}
          whileTap={{ scale: 0.9 }}
          onClick={() => setModal(true)}
          className="fixed bottom-8 right-8 w-16 h-16 bg-blue-600 text-white rounded-2xl shadow-2xl shadow-blue-400/40 flex items-center justify-center z-40"
        >
          <Plus size={32} />
        </motion.button>
      )}

      {/* Modals */}
      <AnimatePresence>
        {modal && <Modal onClose={() => setModal(false)} onAdd={add} />}
        {importModal && <ImportModal onClose={() => setImportModal(false)} onImport={addBatch} />}
      </AnimatePresence>
    </div>
  );
}

import { Routes, Route, Navigate, useNavigate } from "react-router-dom";

function Login({ onLogin }: { onLogin: (email: string, role: string) => void }) {
  const [isSignUp, setIsSignUp] = useState(false);
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [confirmPassword, setConfirmPassword] = useState("");
  const [error, setError] = useState("");
  const [isShaking, setIsShaking] = useState(false);

  const triggerError = (msg: string) => {
    setError(msg);
    setIsShaking(true);
    setTimeout(() => setIsShaking(false), 500);
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    setError("");

    // @ts-ignore - Vite replaces this statically
    const envAuthKey = import.meta.env.VITE_AUTH_KEY;
    // @ts-ignore
    const envAdminEmail = import.meta.env.VITE_ADMIN_EMAIL;

    const adminPassword = envAuthKey || "admin123";
    const adminEmail = (envAdminEmail || "bymhi9905@gmail.com").toLowerCase().trim();
    const inputEmail = email.toLowerCase().trim();

    if (isSignUp) {
      if (inputEmail === adminEmail) {
        triggerError("Admin account cannot be created here. Please Sign In.");
        return;
      }

      if (password !== confirmPassword) {
        triggerError("Passwords do not match");
        return;
      }
      
      // Mock Database for Users (Replace with Firebase/Supabase later)
      const usersStr = localStorage.getItem('dict_registered_users');
      const users = usersStr ? JSON.parse(usersStr) : [];
      
      if (users.find((u: any) => u.email.toLowerCase() === inputEmail)) {
        triggerError("Account already exists");
        return;
      }
      
      // Save new user
      users.push({ email: inputEmail, password });
      localStorage.setItem('dict_registered_users', JSON.stringify(users));
      
      // Default role to USER
      onLogin(inputEmail, "user");
    } else {
      // Sign In Logic
      if (inputEmail === adminEmail) {
        if (password === adminPassword) {
          onLogin(inputEmail, "admin");
        } else {
          triggerError("Invalid Admin Credentials");
        }
        return;
      }
      
      const usersStr = localStorage.getItem('dict_registered_users');
      const users = usersStr ? JSON.parse(usersStr) : [];
      const user = users.find((u: any) => u.email.toLowerCase() === inputEmail && u.password === password);
      
      if (user) {
        onLogin(inputEmail, "user");
      } else {
        triggerError("Invalid Credentials");
      }
    }
  };

  return (
    <div className="min-h-screen bg-[#F8FAFC] flex items-center justify-center p-4">
      <div className="bg-white p-8 rounded-2xl shadow-xl max-w-md w-full border border-slate-100">
        <div className="flex justify-center mb-6">
          <div className="bg-blue-100 p-3 rounded-full">
            <BookOpen size={32} className="text-blue-600" />
          </div>
        </div>
        <h2 className="text-2xl font-black text-slate-900 text-center mb-2">
          {isSignUp ? "Create Account" : "Welcome Back"}
        </h2>
        <p className="text-slate-500 text-center mb-8 font-medium">
          {isSignUp ? "Sign up to start saving words." : "Enter your credentials to access the dictionary."}
        </p>
        
        <form onSubmit={handleSubmit} className="space-y-4">
          <div>
            <label className="block text-sm font-bold text-slate-700 mb-1">Email Address</label>
            <input
              type="email"
              value={email}
              onChange={(e) => setEmail(e.target.value)}
              className="w-full px-4 py-3 bg-slate-50 border border-slate-200 rounded-xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
              placeholder="you@example.com"
              required
            />
          </div>
          <div>
            <label className="block text-sm font-bold text-slate-700 mb-1">Password</label>
            <input
              type="password"
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              className={`w-full px-4 py-3 bg-slate-50 border rounded-xl focus:ring-2 outline-none transition-all ${isShaking ? 'border-red-500 focus:ring-red-500 animate-shake' : 'border-slate-200 focus:ring-blue-500'}`}
              placeholder="••••••••"
              required
            />
          </div>
          
          {isSignUp && (
            <motion.div
              initial={{ opacity: 0, height: 0 }}
              animate={{ opacity: 1, height: 'auto' }}
              exit={{ opacity: 0, height: 0 }}
            >
              <label className="block text-sm font-bold text-slate-700 mb-1">Confirm Password</label>
              <input
                type="password"
                value={confirmPassword}
                onChange={(e) => setConfirmPassword(e.target.value)}
                className={`w-full px-4 py-3 bg-slate-50 border rounded-xl focus:ring-2 outline-none transition-all ${isShaking ? 'border-red-500 focus:ring-red-500 animate-shake' : 'border-slate-200 focus:ring-blue-500'}`}
                placeholder="••••••••"
                required={isSignUp}
              />
            </motion.div>
          )}

          {error && <p className="text-red-500 text-xs font-bold mt-2 text-center">{error}</p>}
          
          <button
            type="submit"
            className="w-full bg-blue-600 text-white font-bold py-3 rounded-xl hover:bg-blue-700 transition-colors mt-4"
          >
            {isSignUp ? "Create Account" : "Sign In"}
          </button>
        </form>

        <div className="mt-6 text-center">
          <button 
            type="button" 
            onClick={() => { setIsSignUp(!isSignUp); setError(""); setPassword(""); setConfirmPassword(""); }} 
            className="text-sm text-blue-600 font-bold hover:underline"
          >
            {isSignUp ? "Already have an account? Sign In" : "Don't have an account? Sign Up"}
          </button>
        </div>
      </div>
    </div>
  );
}

const SUPER_ADMIN = 'bymhi9905@gmail.com';

export default function App() {
  const navigate = useNavigate();
  const [user, setUser] = useState<{email: string, role: string} | null>(() => {
    const saved = localStorage.getItem('atomic_user_role') || localStorage.getItem('dict_user');
    if (saved) {
      const parsed = JSON.parse(saved);
      if (parsed.email?.toLowerCase().trim() === SUPER_ADMIN) {
        parsed.role = 'admin';
      }
      return parsed;
    }
    return null;
  });

  const handleLogin = (email: string, role: string) => {
    const isSuperAdmin = email.toLowerCase().trim() === SUPER_ADMIN;
    
    // Strict security guard: Only the exact admin email gets the admin role.
    // Everyone else is forced to be a 'user' (student).
    const finalRole = isSuperAdmin ? "admin" : "user";
    
    const userData = { email, role: finalRole };
    setUser(userData);
    localStorage.setItem('atomic_user_role', JSON.stringify(userData));
    if (isSuperAdmin) {
      localStorage.setItem('isAdmin', 'true');
    } else {
      localStorage.removeItem('isAdmin');
    }
    navigate('/');
  };

  const handleLogout = () => {
    setUser(null);
    localStorage.removeItem('atomic_user_role');
    localStorage.removeItem('dict_user');
    localStorage.removeItem('isAdmin');
    navigate('/login');
  };

  // Global Admin Override
  const isAdmin = user?.role === 'admin' || user?.email?.toLowerCase().trim() === SUPER_ADMIN || localStorage.getItem('isAdmin') === 'true';

  // Debug Console Log
  console.log("Current User:", user?.email, "Is Admin:", isAdmin);

  return (
    <>
      {/* Global Header for Auth */}
      <div className="fixed top-6 right-6 z-50">
        {user ? (
          <div className="flex items-center gap-4 bg-white p-2 pr-4 rounded-full shadow-sm border border-slate-100">
            <div className="w-8 h-8 bg-blue-100 rounded-full flex items-center justify-center text-blue-600 font-bold">
              {user.email.charAt(0).toUpperCase()}
            </div>
            <div className="flex flex-col">
              <span className="text-xs font-bold text-slate-900">{user.email.split('@')[0]}</span>
              <div className="flex items-center gap-1">
                <span className={`text-[10px] font-bold uppercase tracking-wider ${isAdmin ? 'text-amber-500' : 'text-slate-400'}`}>
                  {isAdmin ? 'ADMIN MODE' : 'Student'}
                </span>
                {isAdmin && <Shield size={10} className="text-amber-500" />}
              </div>
            </div>
            <button onClick={handleLogout} className="ml-2 text-slate-400 hover:text-red-600 transition-colors" title="Sign Out">
              <X size={16} />
            </button>
          </div>
        ) : (
          <button
            onClick={() => navigate('/login')}
            className="bg-white text-slate-900 px-6 py-2.5 rounded-full font-bold text-sm shadow-sm border border-slate-200 hover:bg-slate-50 transition-colors"
          >
            Sign In
          </button>
        )}
      </div>

      <Routes>
        <Route path="/login" element={user ? <Navigate to="/" /> : <Login onLogin={handleLogin} />} />
        <Route path="/" element={<DictionaryApp isAdmin={isAdmin} />} />
        {/* Redirect any unknown routes (like /settings) to home */}
        <Route path="*" element={<Navigate to="/" replace />} />
      </Routes>
    </>
  );
}
