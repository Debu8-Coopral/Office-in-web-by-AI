import { useCallback, useState } from "react";

interface H<T> {
  past: T[];
  present: T;
  future: T[];
}

/** Состояние с историей изменений (undo / redo) */
export function useUndo<T>(initial: T, limit = 100) {
  const [h, setH] = useState<H<T>>({ past: [], present: initial, future: [] });

  const set = useCallback(
    (u: T | ((p: T) => T), record = true) =>
      setH((s) => {
        const next = typeof u === "function" ? (u as (p: T) => T)(s.present) : u;
        if (next === s.present) return s;
        if (!record) return { ...s, present: next };
        return { past: [...s.past.slice(-(limit - 1)), s.present], present: next, future: [] };
      }),
    [limit]
  );

  const undo = useCallback(
    () =>
      setH((s) =>
        s.past.length
          ? { past: s.past.slice(0, -1), present: s.past[s.past.length - 1], future: [s.present, ...s.future] }
          : s
      ),
    []
  );

  const redo = useCallback(
    () =>
      setH((s) =>
        s.future.length
          ? { past: [...s.past, s.present], present: s.future[0], future: s.future.slice(1) }
          : s
      ),
    []
  );

  const reset = useCallback((v: T) => setH({ past: [], present: v, future: [] }), []);

  return { state: h.present, set, undo, redo, reset, canUndo: h.past.length > 0, canRedo: h.future.length > 0 };
}
