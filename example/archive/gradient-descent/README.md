# Gradient descent model comparison

This archive preserves an earlier generation experiment. Its scores describe those runs and do not measure the current fork. The PDFs were exported manually.

See the [original prompt](prompt.md) and [English document](Gradient_Descent_EN.docx).

| Original file stem | Editable file | Manual export |
| --- | --- | --- |
| claude haiku 4.5 - Gradient Descent | [Word](claude%20haiku%204.5%20-%20Gradient%20Descent.docx) | [PDF](claude%20haiku%204.5%20-%20Gradient%20Descent.pdf) |
| claude_3_haiku | [Word](claude_3_haiku.docx) | [PDF](claude_3_haiku.pdf) |
| deepseek v3.1 terminus gradient descent (1) | [Word](deepseek%20v3.1%20terminus%20gradient%20descent%20%281%29.docx) | [PDF](deepseek%20v3.1%20terminus%20gradient%20descent%20%281%29.pdf) |
| google_gemini_3_flash_preview_gradient_descent | [Word](google_gemini_3_flash_preview_gradient_descent.docx) | [PDF](google_gemini_3_flash_preview_gradient_descent.pdf) |
| gpt 5.1 codex mini gradient descent | [Word](gpt%205.1%20codex%20mini%20gradient%20descent.docx) | [PDF](gpt%205.1%20codex%20mini%20gradient%20descent.pdf) |
| gpt5-mini-gradient-descent | [Word](gpt5-mini-gradient-descent.docx) | [PDF](gpt5-mini-gradient-descent.pdf) |
| gpt_4.1_mini_gradient_descent | [Word](gpt_4.1_mini_gradient_descent.docx) | [PDF](gpt_4.1_mini_gradient_descent.pdf) |
| gpt_5.2_gradient_descent_detailed | [Word](gpt_5.2_gradient_descent_detailed.docx) | [PDF](gpt_5.2_gradient_descent_detailed.pdf) |
| grok code 4.1 fast | [Word](grok%20code%204.1%20fast.docx) | [PDF](grok%20code%204.1%20fast.pdf) |
| grok_code_fast_1_gradient_descent | [Word](grok_code_fast_1_gradient_descent.docx) | [PDF](grok_code_fast_1_gradient_descent.pdf) |
| kimi k2 - Gradient Descent Guide | [Word](kimi%20k2%20-%20Gradient%20Descent%20Guide.docx) | [PDF](kimi%20k2%20-%20Gradient%20Descent%20Guide.pdf) |
| qwen3 vl 8b thinking | [Word](qwen3%20vl%208b%20thinking.docx) | [PDF](qwen3%20vl%208b%20thinking.pdf) |

## Results Summary 📊

Scoring scale: `1 = full star`, `0.5 = half star`, `0 = empty star`.

Criteria (brief):
- **C1 Image Use**: correct and meaningful integration of provided images.
- **C2 Structure**: logical flow and coherence.
- **C3 Word Elements**: good use of title/sections/tables/lists/images/formatting.
- **C4 Depth**: ability to develop the topic with complete, well-elaborated paragraphs (not short, shallow ones).
- **C5 First-Try Success**: generated successfully on first attempt.

### Models that support images

<table align="center">
  <thead>
    <tr>
      <th>Model</th>
      <th>C1</th>
      <th>C2</th>
      <th>C3</th>
      <th>C4</th>
      <th>C5</th>
      <th>Total</th>
      <th>Stars</th>
    </tr>
  </thead>
  <tbody>
    <tr><td>GPT 4.1 mini</td><td>0</td><td>1</td><td>0.5</td><td>0.5</td><td>1</td><td>3.0</td><td>★★★☆☆</td></tr>
    <tr><td>GPT 5.1 mini</td><td>0.5</td><td>0.5</td><td>1</td><td>0.5</td><td>1</td><td>3.5</td><td>★★★⯪☆</td></tr>
    <tr><td>GPT 5.1 Codex mini</td><td>0.5</td><td>1</td><td>0.5</td><td>1</td><td>1</td><td>4.0</td><td>★★★★☆</td></tr>
    <tr><td>GPT 5.2</td><td>1</td><td>1</td><td>0.5</td><td>1</td><td>1</td><td>4.5</td><td>★★★★⯪</td></tr>
    <tr><td>Claude 3 Haiku</td><td>0</td><td>1</td><td>0.5</td><td>0.5</td><td>1</td><td>3.0</td><td>★★★☆☆</td></tr>
    <tr><td>Claude Haiku 4.5</td><td>1</td><td>1</td><td>1</td><td>1</td><td>1</td><td>5.0</td><td>★★★★★</td></tr>
    <tr><td>Google Gemini 3 Flash Preview</td><td>0.5</td><td>1</td><td>1</td><td>1</td><td>0</td><td>3.5</td><td>★★★⯪☆</td></tr>
    <tr><td>Gemini 3 Pro Preview</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0.0</td><td>☆☆☆☆☆</td></tr>
    <tr><td>Grok Code 4.1 Fast</td><td>1</td><td>1</td><td>0.5</td><td>0.5</td><td>1</td><td>4.0</td><td>★★★★☆</td></tr>
    <tr><td>Kimi K2.5</td><td>1</td><td>1</td><td>1</td><td>1</td><td>1</td><td>5.0</td><td>★★★★★</td></tr>
    <tr><td>Mistral 14B 2512</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0.0</td><td>☆☆☆☆☆</td></tr>
    <tr><td>Qwen3 VL 8B Thinking</td><td>0.5</td><td>0.5</td><td>1</td><td>0</td><td>1</td><td>3.0</td><td>★★★☆☆</td></tr>
  </tbody>
</table>

### Models that do not support images

<table align="center">
  <thead>
    <tr>
      <th>Model</th>
      <th>C1</th>
      <th>C2</th>
      <th>C3</th>
      <th>C4</th>
      <th>C5</th>
      <th>Total</th>
      <th>Stars</th>
    </tr>
  </thead>
  <tbody>
    <tr><td>Grok Code Fast 1</td><td>N/A</td><td>1</td><td>1</td><td>1</td><td>1</td><td>4.0</td><td>★★★★☆</td></tr>
    <tr><td>DeepSeek V3.1 Terminus</td><td>N/A</td><td>1</td><td>1</td><td>1</td><td>1</td><td>4.0</td><td>★★★★☆</td></tr>
  </tbody>
</table>


- 🏆 **Best overall**: Claude Haiku 4.5 and Kimi K2.5 (5.0/5).
- ✅ **Acceptable performance (4.0 to <5.0)**: GPT 5.2 (4.5), GPT 5.1 Codex mini (4.0), Grok Code 4.1 Fast (4.0), Grok Code Fast 1 (4.0), DeepSeek V3.1 Terminus (4.0).
- ⚠️ **Weakest results**: Gemini 3 Pro Preview (0.0) and Mistral 14B 2512 (0.0).
- ℹ️ In this evaluation, **C1 = 0** means the model failed to call the tool needed to identify attached images.
- 🔎 Content factuality, hallucinations, and technical correctness were **not** evaluated here, because this benchmark focuses on structure, tool use, and first-pass execution; users must validate factual quality independently.
