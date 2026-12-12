import { useCallback, useState } from "react";

interface H<T> {
  past: T[];
  present: T;
  future: T[];
}

export function useHistory<T>(initial: T | (() => T)) {
  const [s, setS] = useState<H<T>>(() => ({
    past: [],
    present: typeof initial === "function" ? (initial as () => T)() : initial,
    future: [],
  }));

  const set = useCallback((f: (p: T) => T, record = true) => {
    setS((st) => {
      const n = f(st.present);
      if (n === st.present) return st;
      return record
        ? { past: [...st.past.slice(-99), st.present], present: n, future: [] }
        : { ...st, present: n };
    });
  }, []);

  const undo = useCallback(() => {
    setS((st) => {
      if (!st.past.length) return st;
      const prev = st.past[st.past.length - 1];
      return { past: st.past.slice(0, -1), present: prev, future: [st.present, ...st.future] };
    });
  }, []);

  const redo = useCallback(() => {
    setS((st) => {
      if (!st.future.length) return st;
      const [next, ...rest] = st.future;
      return { past: [...st.past, st.present], present: next, future: rest };
    });
  }, []);

  const reset = useCallback((v: T) => setS({ past: [], present: v, future: [] }), []);

  return {
    state: s.present,
    set,
    undo,
    redo,
    reset,
    canUndo: s.past.length > 0,
    canRedo: s.future.length > 0,
  };
}
