// Four boxes for a 4-digit PIN. Typing moves to the next box, Backspace goes back, pasting
// "4821" fills all four, and the fourth digit calls onComplete: no "Sign in" button to find.
import { useEffect, useRef } from "react";

interface Props {
  value: string;
  onChange: (pin: string) => void;
  onComplete?: (pin: string) => void;
  autoFocus?: boolean;
  disabled?: boolean;
  error?: boolean;          // shakes and turns red
  label: string;            // read out by screen readers
}

export const PIN_LENGTH = 4;

export function PinInput({ value, onChange, onComplete, autoFocus, disabled, error, label }: Props) {
  const boxes = useRef<(HTMLInputElement | null)[]>([]);
  // The latest PIN, even between a keystroke and React's next render: focus moves synchronously,
  // so handlers must never decide from a stale copy (that's what once looped the focus forever).
  const current = useRef(value);
  current.current = value;
  const next = () => boxes.current[Math.min(current.current.length, PIN_LENGTH - 1)];

  // After a wrong PIN the parent clears the value: put the cursor back in the first box.
  useEffect(() => {
    if (value === "" && !disabled) boxes.current[0]?.focus();
  }, [value, disabled]);

  const set = (digits: string) => {
    const pin = digits.replace(/\D/g, "").slice(0, PIN_LENGTH);
    current.current = pin;
    onChange(pin);
    next()?.focus();
    if (pin.length === PIN_LENGTH) onComplete?.(pin);
  };

  return (
    <div className={`pin ${error ? "shake" : ""}`} role="group" aria-label={label}>
      {Array.from({ length: PIN_LENGTH }, (_, i) => (
        <input
          key={i}
          ref={(el) => { boxes.current[i] = el; }}
          type="password"
          inputMode="numeric"
          pattern="[0-9]*"
          autoComplete="off"
          maxLength={1}
          aria-label={`${label}, digit ${i + 1}`}
          autoFocus={autoFocus && i === 0}
          disabled={disabled}
          className={value[i] ? "filled" : ""}
          value={value[i] ?? ""}
          onMouseDown={(e) => {
            // A tap on a later box goes to the first empty one: no gaps in the PIN.
            // Decided here, before the box takes focus; never inside onFocus.
            if (i > current.current.length) {
              e.preventDefault();
              next()?.focus();
            }
          }}
          onFocus={(e) => e.target.select()}
          onChange={(e) => {
            const typed = e.target.value.replace(/\D/g, "");
            if (!typed) return;
            const pin = current.current;
            set(pin.slice(0, i) + typed + pin.slice(i + typed.length));
          }}
          onKeyDown={(e) => {
            if (e.key === "Backspace") {
              e.preventDefault();
              const pin = current.current;
              const at = pin[i] ? i : i - 1;
              if (at < 0) return;
              current.current = pin.slice(0, at);
              onChange(current.current);
              boxes.current[at]?.focus();
            } else if (e.key === "ArrowLeft") boxes.current[i - 1]?.focus();
            else if (e.key === "ArrowRight" && i < current.current.length) boxes.current[i + 1]?.focus();
          }}
          onPaste={(e) => {
            e.preventDefault();
            set(e.clipboardData.getData("text"));
          }}
        />
      ))}
    </div>
  );
}
