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

  // After a wrong PIN the parent clears the value: put the cursor back in the first box.
  useEffect(() => {
    if (value === "" && !disabled) boxes.current[0]?.focus();
  }, [value, disabled]);

  const set = (digits: string) => {
    const pin = digits.replace(/\D/g, "").slice(0, PIN_LENGTH);
    onChange(pin);
    boxes.current[Math.min(pin.length, PIN_LENGTH - 1)]?.focus();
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
          onFocus={(e) => {
            // Always type into the first empty box: no gaps in the PIN.
            if (i > value.length) boxes.current[value.length]?.focus();
            e.target.select();
          }}
          onChange={(e) => {
            const typed = e.target.value.replace(/\D/g, "");
            if (!typed) return;
            set(value.slice(0, i) + typed + value.slice(i + typed.length));
          }}
          onKeyDown={(e) => {
            if (e.key === "Backspace") {
              e.preventDefault();
              const at = value[i] ? i : i - 1;
              if (at < 0) return;
              onChange(value.slice(0, at));
              boxes.current[at]?.focus();
            } else if (e.key === "ArrowLeft") boxes.current[i - 1]?.focus();
            else if (e.key === "ArrowRight") boxes.current[i + 1]?.focus();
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
