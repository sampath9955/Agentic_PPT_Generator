
"use client";

import { useState } from "react";

export default function Home() {
  const [topic, setTopic] = useState("");
  const [slides, setSlides] = useState("10");
  const [presentationType, setPresentationType] = useState("Educational");
  const [theme, setTheme] = useState("Professional");

  const [status, setStatus] = useState("");
  const [downloadUrl, setDownloadUrl] = useState("");
  const [loading, setLoading] = useState(false);

  async function handleGenerate(
    e: React.FormEvent<HTMLFormElement>
  ) {
    e.preventDefault();

    if (!topic.trim()) {
      setStatus("Please enter a presentation topic.");
      setDownloadUrl("");
      return;
    }

    setLoading(true);
    setStatus("Creating your PowerPoint presentation...");
    setDownloadUrl("");

    try {
      const response = await fetch(
        "http://127.0.0.1:8000/generate",
        {
          method: "POST",
          headers: {
            "Content-Type": "application/json",
          },
          body: JSON.stringify({
            topic: topic.trim(),
            slides: Number(slides),
            presentation_type: presentationType,
            theme: theme,
          }),
        }
      );

      const data = await response.json();

      if (!response.ok) {
        throw new Error(
          data.detail || "PowerPoint generation failed."
        );
      }

      setDownloadUrl(
        `http://127.0.0.1:8000${data.download_url}`
      );

      setStatus(
        "PowerPoint created successfully! This version uses demo content."
      );

    } catch (error) {
      console.error("Generation error:", error);

      setStatus(
        error instanceof Error
          ? error.message
          : "Unable to connect to the backend."
      );

    } finally {
      setLoading(false);
    }
  }

  return (
    <main className="min-h-screen bg-slate-950 text-white">

      {/* Header */}
      <header className="border-b border-slate-800 bg-slate-900/80">
        <div className="mx-auto flex max-w-7xl items-center justify-between px-6 py-5">

          <div>
            <h1 className="text-2xl font-bold tracking-tight">
              <span className="text-blue-400">AI</span> PPT Generator
            </h1>

            <p className="mt-1 text-sm text-slate-400">
              Create editable presentations with automated layouts
            </p>
          </div>

          <span className="rounded-full border border-green-700 bg-green-950 px-3 py-1 text-xs text-green-400">
            Dashboard Preview
          </span>

        </div>
      </header>

      {/* Main dashboard */}
      <section className="mx-auto grid max-w-7xl gap-10 px-6 py-12 lg:grid-cols-2">

        {/* Left section */}
        <div className="flex flex-col justify-center">

          <p className="mb-4 text-sm font-semibold uppercase tracking-[0.2em] text-blue-400">
            Your presentation workspace
          </p>

          <h2 className="text-4xl font-bold leading-tight sm:text-5xl">
            Turn your ideas into
            <span className="text-blue-400">
              {" "}presentations.
            </span>
          </h2>

          <p className="mt-5 max-w-xl leading-7 text-slate-400">
            Enter a topic, choose your presentation style, and
            create downloadable PowerPoint presentations.
          </p>

          <div className="mt-8 grid grid-cols-2 gap-4">

            {[
              ["01", "Rule-based layout selection"],
              ["02", "Smart slide creation"],
              ["03", "Professional themes"],
              ["04", "PowerPoint export"],
            ].map(([number, label]) => (

              <div
                key={number}
                className="rounded-xl border border-slate-800 bg-slate-900 p-4"
              >
                <p className="text-sm font-bold text-blue-400">
                  {number}
                </p>

                <p className="mt-2 text-sm text-slate-300">
                  {label}
                </p>
              </div>

            ))}

          </div>
        </div>

        {/* Right section */}
        <div className="rounded-2xl border border-slate-800 bg-slate-900 p-6 shadow-2xl sm:p-8">

          <h3 className="text-2xl font-semibold">
            Create a presentation
          </h3>

          <p className="mt-2 text-sm text-slate-400">
            Configure your presentation below.
          </p>

          <form
            onSubmit={handleGenerate}
            className="mt-7 space-y-5"
          >

            {/* Topic */}
            <div>

              <label
                htmlFor="topic"
                className="mb-2 block text-sm font-medium text-slate-300"
              >
                Presentation topic
              </label>

              <textarea
                id="topic"
                value={topic}
                onChange={(e) => setTopic(e.target.value)}
                placeholder="Example: Artificial Intelligence and its Future"
                rows={4}
                maxLength={300}
                required
                className="w-full rounded-xl border border-slate-700 bg-slate-950 px-4 py-3 text-white outline-none transition focus:border-blue-500"
              />

              <p className="mt-1 text-right text-xs text-slate-500">
                {topic.length}/300 characters
              </p>

            </div>

            {/* Slides and presentation type */}
            <div className="grid gap-5 sm:grid-cols-2">

              <div>

                <label
                  htmlFor="slides"
                  className="mb-2 block text-sm font-medium text-slate-300"
                >
                  Number of slides
                </label>

                <select
                  id="slides"
                  value={slides}
                  onChange={(e) => setSlides(e.target.value)}
                  className="w-full rounded-xl border border-slate-700 bg-slate-950 px-4 py-3 outline-none focus:border-blue-500"
                >
                  {[5, 8, 10, 12, 15, 20].map((n) => (
                    <option key={n} value={n}>
                      {n} slides
                    </option>
                  ))}
                </select>

              </div>

              <div>

                <label
                  htmlFor="type"
                  className="mb-2 block text-sm font-medium text-slate-300"
                >
                  Presentation type
                </label>

                <select
                  id="type"
                  value={presentationType}
                  onChange={(e) => setPresentationType(e.target.value)}
                  className="w-full rounded-xl border border-slate-700 bg-slate-950 px-4 py-3 outline-none focus:border-blue-500"
                >
                  <option>Educational</option>
                  <option>Business</option>
                  <option>Research</option>
                  <option>Technology</option>
                  <option>Startup pitch</option>
                </select>

              </div>

            </div>

            {/* Theme */}
            <div>

              <label
                htmlFor="theme"
                className="mb-2 block text-sm font-medium text-slate-300"
              >
                Design theme
              </label>

              <select
                id="theme"
                value={theme}
                onChange={(e) => setTheme(e.target.value)}
                className="w-full rounded-xl border border-slate-700 bg-slate-950 px-4 py-3 outline-none focus:border-blue-500"
              >
                <option>Professional</option>
                <option>Minimal</option>
                <option>Modern</option>
                <option>Academic</option>
                <option>Creative</option>
              </select>

            </div>

            {/* Generate button */}
            <button
              type="submit"
              disabled={loading}
              className="w-full rounded-xl bg-blue-600 px-5 py-4 font-semibold transition hover:bg-blue-500 disabled:cursor-not-allowed disabled:opacity-50"
            >
              {loading
                ? "Generating presentation..."
                : "Generate PowerPoint →"}
            </button>

            {/* Status */}
            {status && (
              <div
                role="status"
                aria-live="polite"
                className="rounded-xl border border-blue-800 bg-blue-950/50 p-4 text-sm text-blue-200"
              >
                {status}
              </div>
            )}

            {/* Download */}
            {downloadUrl && (
              <a
                href={downloadUrl}
                className="block rounded-xl bg-green-600 px-5 py-4 text-center font-semibold text-white transition hover:bg-green-500"
              >
                Download PowerPoint (.pptx) ↓
              </a>
            )}

          </form>
        </div>

      </section>

      {/* Footer */}
      <footer className="border-t border-slate-800 px-6 py-6 text-center text-sm text-slate-500">
        AI PPT Generator · Built with Next.js and FastAPI
      </footer>

    </main>
  );
}
