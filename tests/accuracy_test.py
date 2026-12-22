# Runs the REAL model on known samples. Needs Ollama running.
import sys; from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent))
import proofread as p
CASES = [("ذهبت الى المدرسه", "ذهبت إلى المدرسة"), ("هاذا الكتاب مفيد جداً", "هذا الكتاب مفيد جداً"),
 ("إن الطلابُ مجتهدون.", "إن الطلابَ مجتهدون."), ("لم يكتبون الدرس.", "لم يكتبوا الدرس."),
 ("إذا أردت النجاح اعمل بجد.", "إذا أردت النجاح فاعمل بجد."),
 ("تبقى حقيقة أن الفقر مؤلم بارزةً للعيان.",) * 2, ("يحتاج الإنسان إلى مأوًى دافئ.",) * 2,
 ("وُلد واتلز عام 1860 في أمريكا.",) * 2, ("قال المؤلف: «الواحد هو الكل».",) * 2,
 ("نشرت دلال إسحق الترجمة.",) * 2,
 ("فكّر ثمّ قرّر.",) * 2, ("هاذا كتابٌ مفيدٌ.", "هذا كتابٌ مفيدٌ."), ("العلمُ نورٌ والجهلُ ظلامٌ.",) * 2]
lines, text_ok, marks_ok = [], 0, 0
for old, want in CASES:
    got = p.proofread_text(old)
    t = got is not None and p.HARAKAT.sub("", got) == p.HARAKAT.sub("", want)
    m = got is not None and p.HARAKAT.findall(got) == p.HARAKAT.findall(want)
    text_ok += t; marks_ok += m
    lines.append(f"spelling/grammar {'PASS' if t else 'FAIL'} | tashkeel {'PASS' if m else 'FAIL'}\n  input:    {old}\n  expected: {want}\n  got:      {got}")
lines.append(f"Model: {p.MODEL} (raw replies, before the tool's safety filters)")
lines.append(f"Spelling/grammar/punctuation: {text_ok}/{len(CASES)}")
lines.append(f"Tashkeel as expected: {marks_ok}/{len(CASES)}")
Path(__file__).with_name("accuracy_results.txt").write_text("\n".join(lines), encoding="utf-8")
print("\n".join(lines[-2:]))
