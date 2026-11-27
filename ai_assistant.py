"""
AI Archaeological Assistant Module
════════════════════════════════════════════════════════════════════════════
ඔයාගේ Archaeology Management System එකට AI feature එකක් add කරන module එක.

Setup:
    1. pip install anthropic --break-system-packages
    2. Windows: setx ANTHROPIC_API_KEY "your-key-here"  (then restart terminal)
       or set ANTHROPIC_API_KEY = "sk-ant-..." directly below (not recommended
       for shared/production machines — env var is safer).
    3. API key එකක් ලබාගන්න: https://console.anthropic.com/settings/keys

Integration (ඔයාගේ main .py file එකේ):

    from ai_assistant import open_ai_assistant_window

    # view_artifact() function එකේ btn_row1 එකට මේක add කරන්න:
    tk.Button(btn_row1, text="🤖 AI Assistant", bg="#8E44AD", fg="white",
              font=("Arial",9,"bold"),
              command=lambda: open_ai_assistant_window(
                  artifact_id, artifact['reg_number'], win,
                  get_artifact_by_id_fn=get_artifact_by_id,
                  log_action_fn=log_action,
                  get_connection_fn=get_connection,
                  add_context_menu_fn=add_context_menu),
              width=15).pack(side="left", padx=4)

Tabs 3ක්:
    1. 📝 Description Generator — artifact දත්ත අනුව formal write-up එකක්
    2. 📷 Photo Analysis — එක ඡායාරූපයක් analyze කරනවා
    3. 💬 Chat — නිදහස් සංවාදයක් (context එක මතක තියෙනවා, photo attach කරන්නත් පුළුවන්)

Window එක ඕන වෙලාවක "✖ Close" button එකෙන් වහන්න පුළුවන් — වහලා
තියෙනකොට background එකේ මොකුත් run වෙන්නේ නෑ, cost එකක් යන්නේ නෑ.

වැදගත් සටහන්:
    - ඡායාරූප Anthropic API එකට upload වෙනවා analysis සඳහා. Sensitive/
      confidential artifacts සඳහා මේක පාවිච්චි කරන්කලින් departmental
      data policy එක check කරන්න.
    - AI output එක "preliminary draft" විදිහට හදුන්වලා තියෙන්නේ intentionally —
      final descriptions වලට expert verification අවශ්‍යයි.
    - API calls වලට cost එකක් තියෙනවා (Anthropic pricing අනුව).
════════════════════════════════════════════════════════════════════════════
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
import base64
import os
import threading

try:
    import anthropic
except ImportError:
    anthropic = None

# ── CONFIGURATION ────────────────────────────────────────────────────────
# API key එක environment variable එකකින් කියවනවා (recommended).
# අවශ්‍ය නම් `.anthropic_api_key` file එකක් same folder එකේ create කරලා
# API key එක paste කරලා දාන්න පුළුවන්.
MODEL_NAME = "claude-sonnet-4-6"   # Text + vision දෙකටම පාවිච්චි කරන model එක


def get_api_key():
    env_key = os.environ.get("ANTHROPIC_API_KEY", "").strip()
    if env_key:
        return env_key

    key_file = os.path.join(os.path.dirname(__file__), ".anthropic_api_key")
    if os.path.exists(key_file):
        try:
            with open(key_file, "r", encoding="utf-8") as f:
                key = f.read().strip()
            if key:
                return key
        except Exception:
            pass
    return ""


def get_client():
    if anthropic is None:
        raise RuntimeError(
            "anthropic package එක install වී නැත.\n"
            "Terminal එකේ run කරන්න: pip install anthropic --break-system-packages"
        )
    api_key = get_api_key()
    if not api_key:
        raise RuntimeError(
            "AI API key එක සකසා නැත.\n"
            "1) Windows: setx ANTHROPIC_API_KEY \"your-key-here\" แล้ว restart කරන්න.\n"
            "2) හෝ .anthropic_api_key file එක ai_assistant.py folder එකේ create කරලා key එක paste කරන්න.\n"
            "3) ඔබට දැන්ම quick test කරන්න නම් PowerShell එකේ `$env:ANTHROPIC_API_KEY=\"your-key-here\"` use කරන්න."
        )
    return anthropic.Anthropic(api_key=api_key)


def get_api_key_file_path():
    return os.path.join(os.path.dirname(__file__), ".anthropic_api_key")


def prompt_for_api_key(parent=None):
    key = simpledialog.askstring(
        "Anthropic API Key required",
        "Please enter your Anthropic API key (sk-ant-...):",
        parent=parent,
        show="*"
    )
    if not key:
        return ""
    key = key.strip()
    if key:
        try:
            with open(get_api_key_file_path(), "w", encoding="utf-8") as f:
                f.write(key)
        except Exception:
            pass
    return key


def ensure_api_key(parent=None):
    api_key = get_api_key()
    if api_key:
        return api_key
    api_key = prompt_for_api_key(parent)
    return api_key


def extract_message_text(response_message):
    if response_message is None:
        return ""
    if isinstance(response_message, str):
        return response_message
    if hasattr(response_message, "text"):
        try:
            return response_message.text or ""
        except Exception:
            pass
    content = getattr(response_message, "content", None)
    if isinstance(content, str):
        return content
    if isinstance(content, list) and content:
        for item in content:
            if isinstance(item, str):
                return item
            if isinstance(item, dict):
                if "text" in item and isinstance(item["text"], str):
                    return item["text"]
                if "content" in item:
                    return extract_message_text(item["content"])
            if hasattr(item, "text"):
                try:
                    text_value = item.text
                    if isinstance(text_value, str):
                        return text_value
                except Exception:
                    pass
            if hasattr(item, "content"):
                inner = getattr(item, "content")
                found = extract_message_text(inner)
                if found:
                    return found
    if hasattr(response_message, "to_dict"):
        try:
            return str(response_message.to_dict())
        except Exception:
            pass
    return str(response_message)


# ══════════════════════════════════════════════════════════════════════════
# AI FUNCTIONS
# ══════════════════════════════════════════════════════════════════════════


def generate_description_sinhala(artifact_data, extra_notes=""):
    """
    artifact_data: dict — reg_number, name_en, material, condition, found_date,
                   layer, excavation_site, weight, grid_ref ආදිය.
    Returns: විධිමත් සිංහල + English archaeological description.
    """
    client = get_client()

    prompt = f"""ඔබ ශ්‍රී ලංකා පුරාවිද්‍යා දෙපාර්තමේන්තුවේ පළපුරුදු පුරාවිද්‍යාඥයෙක් ලෙස කටයුතු කරන්න.
පහත දත්ත මත පදනම්ව, විධිමත් පුරාවිද්‍යාත්මක විස්තරයක් සිංහල භාෂාවෙන් සකස් කරන්න.

පුරාවස්තු දත්ත:
- ලියාපදිංචි අංකය: {artifact_data.get('reg_number', 'නොදන්නා')}
- නම: {artifact_data.get('name_en', 'නොදන්නා')}
- ද්‍රව්‍යය: {artifact_data.get('material', 'නොදන්නා')}
- තත්ත්වය: {artifact_data.get('condition', 'නොදන්නා')}
- සොයාගත් දිනය: {artifact_data.get('found_date', 'නොදන්නා')}
- ස්තරය (Layer): {artifact_data.get('layer', 'නොදන්නා')}
- කැණීම් ස්ථානය: {artifact_data.get('excavation_site', 'නොදන්නා')}
- බර: {artifact_data.get('weight', 'නොදන්නා')}
- ග්‍රිඩ් යොමුව: {artifact_data.get('grid_ref', 'නොදන්නා')}
- අමතර සටහන්: {extra_notes or 'නැත'}

කරුණාකර පහත ව්‍යුහය අනුගමනය කරන්න:
1. පොදු විස්තරයක් (2-3 වාක්‍ය)
2. භෞතික ලක්ෂණ
3. සන්දර්භය (stratigraphic/spatial context) පිළිබඳ නිරීක්ෂණ
4. විය හැකි කාල පරාසය හෝ සංස්කෘතික සම්බන්ධතා (සුපරික්ෂාකාරීව, "විය හැක" වැනි
   වචන පාවිච්චි කරන්න, තහවුරු නොකළ නිගමන නොකරන්න)
5. වැඩිදුර පර්යේෂණ සඳහා නිර්දේශ (අවශ්‍ය නම්)

වැදගත්: මේ විස්තරය preliminary draft එකක් බවත්, expert verification අවශ්‍ය
බවත් අවසානයේ පැහැදිලිව සඳහන් කරන්න. ඉංග්‍රීසි භාෂාවෙන් කෙටි සාරාංශයක්ද
අවසානයේ එක් කරන්න."""

    message = client.messages.create(
        model=MODEL_NAME,
        max_tokens=1500,
        messages=[{"role": "user", "content": prompt}],
        timeout=60,
    )
    return extract_message_text(message)


def chat_with_claude(conversation_history, new_user_message, image_path=None,
                      artifact_context=""):
    """
    Free-form chat, keeping full conversation history each call (Claude has
    no memory between API calls — history must be resent every time).

    conversation_history: list of {"role": "user"/"assistant", "content": ...}
    new_user_message: str — user's new message
    image_path: optional — attach a photo to THIS message only
    artifact_context: optional — artifact details injected once as system-style context

    Returns: (reply_text, updated_conversation_history)
    """
    client = get_client()

    system_prompt = (
        "ඔබ ශ්‍රී ලංකා පුරාවිද්‍යා දෙපාර්තමේන්තුවේ පළපුරුදු පුරාවිද්‍යාඥයෙක්. "
        "පරිශීලකයාට පුරාවස්තු, කැණීම්, ස්තර විද්‍යාව (stratigraphy), ද්‍රව්‍ය "
        "හඳුනාගැනීම ආදිය ගැන සාකච්ඡා කරන්න. සිංහල භාෂාවෙන් ස්වභාවිකව පිළිතුරු දෙන්න "
        "(පරිශීලකයා ඉංග්‍රීසියෙන් ලිව්වොත් ඉංග්‍රීසියෙන් උත්තර දෙන්න). "
        "නිශ්චිත කාල නිර්ණයක් හෝ authentication එකක් ඉල්ලුවොත්, ඒක photo/text "
        "එකකින් විතරක් 100%් තහවුරු කළ නොහැකි බව සහ expert/lab verification "
        "අවශ්‍ය බව සඳහන් කරන්න."
        + (f"\n\nවර්තමාන පුරාවස්තුව ගැන සන්දර්භය: {artifact_context}" if artifact_context else "")
    )

    # Build the new user content block (text, optionally + image)
    if image_path and os.path.exists(image_path):
        with open(image_path, "rb") as f:
            image_data = base64.standard_b64encode(f.read()).decode("utf-8")
        ext = os.path.splitext(image_path)[1].lower()
        media_type = {
            ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
            ".png": "image/png", ".gif": "image/gif", ".webp": "image/webp",
        }.get(ext, "image/jpeg")
        user_content = [
            {"type": "image", "source": {"type": "base64", "media_type": media_type, "data": image_data}},
            {"type": "text", "text": new_user_message},
        ]
    else:
        user_content = new_user_message

    messages = conversation_history + [{"role": "user", "content": user_content}]

    response = client.messages.create(
        model=MODEL_NAME,
        max_tokens=1500,
        system=system_prompt,
        messages=messages,
        timeout=60,
    )
    reply_text = extract_message_text(response)

    # Store a text-only version in history (avoids re-sending large images every turn)
    updated_history = conversation_history + [
        {"role": "user", "content": new_user_message if not image_path else f"[photo attached] {new_user_message}"},
        {"role": "assistant", "content": reply_text},
    ]
    return reply_text, updated_history


def analyze_artifact_photo(image_path, artifact_context=""):
    """
    image_path: local file path (jpg/png/gif/webp)
    Returns: preliminary bilingual observations, with clear disclaimers.
    """
    client = get_client()

    with open(image_path, "rb") as f:
        image_data = base64.standard_b64encode(f.read()).decode("utf-8")

    ext = os.path.splitext(image_path)[1].lower()
    media_type_map = {
        ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
        ".png": "image/png", ".gif": "image/gif", ".webp": "image/webp",
    }
    media_type = media_type_map.get(ext, "image/jpeg")

    prompt = f"""ඔබ පුරාවිද්‍යා ක්ෂේත්‍රයේ පළපුරුදු නිරීක්ෂකයෙක්. මේ ඡායාරූපය බලා
පහත කරුණු පිළිබඳ *ප්‍රාථමික නිරීක්ෂණ* (preliminary observations) ලබා දෙන්න:

1. දෘශ්‍යමාන ද්‍රව්‍යය (material) - ඔබට පේන ආකාරයට
2. හැඩය සහ ව්‍යුහාත්මක ලක්ෂණ
3. දෘශ්‍යමාන තත්ත්වය (corrosion, breakage, wear ආදිය)
4. විය හැකි වර්ගීකරණයන් (ceramic / metal / stone tool ආදිය) — **ස්ථිර
   නිගමන නොකර**
5. සැසඳීම සඳහා යෝග්‍ය විය හැකි ප්‍රවර්ග (comparative categories)

අමතර සන්දර්භය: {artifact_context or 'නොමැත'}

**වැදගත් සීමාවන් — අනිවාර්යයෙන් සඳහන් කරන්න:**
- ඡායාරූපයකින් විතරක් නිශ්චිත කාල නිර්ණයක්, සංස්කෘතික සම්බන්ධතාවයක් හෝ
  සත්‍යතාවයක් තහවුරු කළ නොහැකි බව පැහැදිලිව සඳහන් කරන්න
- මේවා යෝජනා පමණක් බවත්, විශේෂඥ පරීක්ෂණයක් (lab analysis, comparative
  typology, stratigraphic context) අවශ්‍ය බවත් අවසානයේ අවධාරණය කරන්න

සිංහල භාෂාවෙන් ප්‍රතිචාරය ලබා දී, අවසානයේ ඉංග්‍රීසි සාරාංශයක්ද එක් කරන්න."""

    message = client.messages.create(
        model=MODEL_NAME,
        max_tokens=1500,
        messages=[{
            "role": "user",
            "content": [
                {
                    "type": "image",
                    "source": {
                        "type": "base64",
                        "media_type": media_type,
                        "data": image_data,
                    },
                },
                {"type": "text", "text": prompt},
            ],
        }],
        timeout=60,
    )
    return extract_message_text(message)


# ══════════════════════════════════════════════════════════════════════════
# TKINTER UI
# ══════════════════════════════════════════════════════════════════════════


def open_ai_assistant_window(artifact_id, reg_number, parent_win=None,
                              get_artifact_by_id_fn=None, log_action_fn=None,
                              get_connection_fn=None, add_context_menu_fn=None):
    """
    Main AI Assistant window.

    ඔයාගේ existing app එකෙන් helper functions pass කරන්න:
        get_artifact_by_id_fn -> your get_artifact_by_id()
        log_action_fn         -> your log_action()
        get_connection_fn     -> your get_connection()
        add_context_menu_fn   -> your add_context_menu()  (optional, right-click menu)
    """
    win = tk.Toplevel(parent_win)
    win.title(f"🤖 AI Archaeological Assistant — {reg_number}")
    win.geometry("780x680")
    win.configure(bg="#f0f0f0")

    tk.Label(win, text=f"🤖  AI Archaeological Assistant — {reg_number}",
             font=("Arial", 11, "bold"), bg="#8E44AD", fg="white").pack(fill="x", pady=0)
    tk.Label(win,
             text="⚠  AI-generated content is preliminary and requires expert verification.",
             bg="#FDEBD0", fg="#7B241C", font=("Arial", 8, "italic")).pack(fill="x")

    nb = ttk.Notebook(win)
    nb.pack(fill="both", expand=True, padx=8, pady=8)

    # ═══ TAB 1: Description Generator ═══════════════════════════════════════
    tab1 = tk.Frame(nb, bg="#f0f0f0")
    nb.add(tab1, text="  📝 Description Generator  ")

    tk.Label(tab1, text="Additional Notes (optional):", bg="#f0f0f0",
             font=("Arial", 9, "bold")).pack(anchor="w", padx=10, pady=(10, 2))
    notes_entry = tk.Text(tab1, height=3, width=70, wrap="word")
    notes_entry.pack(padx=10, pady=2, fill="x")
    if add_context_menu_fn:
        add_context_menu_fn(notes_entry)

    result_box1 = tk.Text(tab1, height=22, width=90, wrap="word", bg="#FDFEFE",
                          font=("Arial", 10))
    result_box1.pack(padx=10, pady=8, fill="both", expand=True)

    status1 = tk.Label(tab1, text="", bg="#f0f0f0", fg="#555", font=("Arial", 8, "italic"))
    status1.pack(anchor="w", padx=10)

    def run_generate():
        if get_artifact_by_id_fn is None:
            messagebox.showerror("Setup Error", "get_artifact_by_id_fn not provided.")
            return
        art = get_artifact_by_id_fn(artifact_id)
        if not art:
            messagebox.showerror("Error", "Artifact not found.")
            return

        artifact_data = {
            "reg_number": art["reg_number"], "name_en": art["name_en"],
            "material": art["material"], "condition": art["condition"],
            "found_date": art["found_date"], "layer": art["layer"],
            "excavation_site": art["excavation_site"], "weight": art["weight"],
            "grid_ref": art["grid_ref"],
        }
        extra = notes_entry.get("1.0", "end").strip()

        status1.config(text="⏳ Generating... (10-20 seconds ගතවෙයි)")
        result_box1.delete("1.0", "end")
        gen_btn.config(state="disabled")
        win.update()

        def worker():
            try:
                text = generate_description_sinhala(artifact_data, extra)
                def on_done():
                    result_box1.insert("1.0", text)
                    status1.config(text="✅ සම්පූර්ණයි. Save කරන්න කලින් review කරන්න.")
                    gen_btn.config(state="normal")
                win.after(0, on_done)
                if log_action_fn:
                    log_action_fn("AI_DESCRIPTION_GENERATED", f"{reg_number}")
            except Exception as e:
                err = str(e)
                def on_err():
                    result_box1.insert("1.0", "")
                    status1.config(text=f"❌ Error: {err}")
                    gen_btn.config(state="normal")
                win.after(0, on_err)

        threading.Thread(target=worker, daemon=True).start()

    def save_to_description():
        text = result_box1.get("1.0", "end").strip()
        if not text:
            messagebox.showwarning("Empty", "කලින් description එකක් generate කරන්න.")
            return
        if not get_connection_fn:
            messagebox.showerror("Setup Error", "get_connection_fn not provided.")
            return
        if not messagebox.askyesno("Confirm",
                "මේකෙන් AI-generated text එක artifact එකේ Description field එකට\n"
                "APPEND කරනවා. Continue කරන්නද?\n\n"
                "(නිර්දේශය: කලින් text එක review කරලා edit කරන්න)"):
            return
        conn = get_connection_fn()
        cursor = conn.cursor()
        cursor.execute("SELECT description FROM artifacts WHERE id=?", (artifact_id,))
        existing = cursor.fetchone()[0] or ""
        new_desc = (existing + "\n\n--- AI-Generated Draft (verify before finalizing) ---\n" + text).strip()
        cursor.execute("UPDATE artifacts SET description=? WHERE id=?", (new_desc, artifact_id))
        conn.commit()
        conn.close()
        if log_action_fn:
            log_action_fn("AI_DESCRIPTION_SAVED", f"{reg_number}")
        messagebox.showinfo("Saved ✓", "AI description artifact record එකට save කළා.")
        if not messagebox.askyesno("Confirm",
                "මේකෙන් AI-generated text එක artifact එකේ Description field එකට\n"
                "APPEND කරනවා. Continue කරන්නද?\n\n"
                "(නිර්දේශය: කලින් text එක review කරලා edit කරන්න)"):
            return
        conn = get_connection_fn()
        cursor = conn.cursor()
        cursor.execute("SELECT description FROM artifacts WHERE id=?", (artifact_id,))
        existing = cursor.fetchone()[0] or ""
        new_desc = (existing + "\n\n--- AI-Generated Draft (verify before finalizing) ---\n" + text).strip()
        cursor.execute("UPDATE artifacts SET description=? WHERE id=?", (new_desc, artifact_id))
        conn.commit()
        conn.close()
        if log_action_fn:
            log_action_fn("AI_DESCRIPTION_SAVED", f"{reg_number}")
        messagebox.showinfo("Saved ✓", "AI description artifact record එකට save කළා.")

    btn_f1 = tk.Frame(tab1, bg="#f0f0f0")
    btn_f1.pack(pady=6)
    gen_btn = tk.Button(btn_f1, text="🪄  Generate Description", command=run_generate,
                        bg="#8E44AD", fg="white", font=("Arial", 10, "bold"), width=22)
    gen_btn.pack(side="left", padx=4)
    tk.Button(btn_f1, text="💾  Save to Artifact Record", command=save_to_description,
              bg="#1E8449", fg="white", font=("Arial", 9), width=22).pack(side="left", padx=4)

    # ═══ TAB 2: Photo Analysis ═══════════════════════════════════════════════
    tab2 = tk.Frame(nb, bg="#f0f0f0")
    nb.add(tab2, text="  📷 Photo Analysis  ")

    photo_path_var = tk.StringVar()
    pf = tk.Frame(tab2, bg="#f0f0f0")
    pf.pack(fill="x", padx=10, pady=10)
    tk.Label(pf, text="Photo:", bg="#f0f0f0", font=("Arial", 9, "bold")).pack(side="left")
    photo_lbl = tk.Label(pf, text="No photo selected", bg="#e8e8e8", width=45, anchor="w")
    photo_lbl.pack(side="left", padx=6)

    def browse_photo():
        f = filedialog.askopenfilename(
            title="Select Artifact Photo",
            filetypes=[("Image Files", "*.jpg *.jpeg *.png *.gif *.webp")])
        if f:
            photo_path_var.set(f)
            photo_lbl.config(text=os.path.basename(f))

    tk.Button(pf, text="Browse...", command=browse_photo,
              bg="#854F0B", fg="white").pack(side="left", padx=4)

    tk.Label(tab2, text="Context Notes (optional):", bg="#f0f0f0",
             font=("Arial", 9, "bold")).pack(anchor="w", padx=10, pady=(6, 2))
    ctx_entry = tk.Text(tab2, height=2, width=70, wrap="word")
    ctx_entry.pack(padx=10, fill="x")
    if add_context_menu_fn:
        add_context_menu_fn(ctx_entry)

    result_box2 = tk.Text(tab2, height=20, width=90, wrap="word", bg="#FDFEFE",
                          font=("Arial", 10))
    result_box2.pack(padx=10, pady=8, fill="both", expand=True)

    status2 = tk.Label(tab2, text="", bg="#f0f0f0", fg="#555", font=("Arial", 8, "italic"))
    status2.pack(anchor="w", padx=10)

    def run_analyze():
        path = photo_path_var.get()
        if not path or not os.path.exists(path):
            messagebox.showwarning("No Photo", "කලින් photo එකක් select කරන්න.")
            return
        ctx = ctx_entry.get("1.0", "end").strip()

        status2.config(text="⏳ Analyzing photo... (10-20 seconds ගතවෙයි)")
        result_box2.delete("1.0", "end")
        analyze_btn.config(state="disabled")
        win.update()

        def worker():
            try:
                text = analyze_artifact_photo(path, ctx)
                def on_done():
                    result_box2.insert("1.0", text)
                    status2.config(text="✅ සම්පූර්ණයි. මේවා preliminary observations විතරයි.")
                    analyze_btn.config(state="normal")
                win.after(0, on_done)
                if log_action_fn:
                    log_action_fn("AI_PHOTO_ANALYZED", f"{reg_number}")
            except Exception as e:
                err = str(e)
                def on_err():
                    result_box2.insert("1.0", "")
                    status2.config(text=f"❌ Error: {err}")
                    analyze_btn.config(state="normal")
                win.after(0, on_err)

        threading.Thread(target=worker, daemon=True).start()

    btn_f2 = tk.Frame(tab2, bg="#f0f0f0")
    btn_f2.pack(pady=6)
    analyze_btn = tk.Button(btn_f2, text="🔍  Analyze Photo", command=run_analyze,
                            bg="#8E44AD", fg="white", font=("Arial", 10, "bold"), width=22)
    analyze_btn.pack(side="left", padx=4)

    # ═══ TAB 3: Chat ═════════════════════════════════════════════════════════
    tab3 = tk.Frame(nb, bg="#f0f0f0")
    nb.add(tab3, text="  💬 Chat  ")

    chat_state = {"history": [], "photo_path": None}

    # Build artifact context once (so the AI knows what artifact you're discussing)
    artifact_ctx_str = f"Reg No: {reg_number}"
    if get_artifact_by_id_fn:
        art = get_artifact_by_id_fn(artifact_id)
        if art:
            artifact_ctx_str = (
                f"Reg No: {art['reg_number']}, Name: {art['name_en']}, "
                f"Material: {art['material']}, Condition: {art['condition']}, "
                f"Site: {art['excavation_site']}, Layer: {art['layer']}"
            )

    chat_display = tk.Text(tab3, height=24, width=90, wrap="word", bg="#FDFEFE",
                           font=("Arial", 10), state="disabled")
    chat_display.pack(padx=10, pady=(10, 4), fill="both", expand=True)
    chat_vsb = ttk.Scrollbar(tab3, command=chat_display.yview)
    chat_display.configure(yscrollcommand=chat_vsb.set)

    chat_display.tag_config("user_tag", foreground="#1A5276", font=("Arial", 10, "bold"))
    chat_display.tag_config("ai_tag", foreground="#6C3483", font=("Arial", 10, "bold"))
    chat_display.tag_config("body", foreground="#1C2833")
    chat_display.tag_config("err_tag", foreground="#A32D2D")

    def append_chat(sender, text, tag):
        chat_display.config(state="normal")
        chat_display.insert("end", f"{sender}\n", tag)
        chat_display.insert("end", f"{text}\n\n", "body")
        chat_display.see("end")
        chat_display.config(state="disabled")

    # Intro message
    append_chat("🤖 AI Assistant",
                "ආයුබෝවන්! මම ඔයාට පුරාවස්තු, ස්තර විද්‍යාව, ද්‍රව්‍ය හඳුනාගැනීම ගැන "
                "උදව් කරන්නම්. පහළින් type කරලා Enter එබන්න හෝ Send click කරන්න.",
                "ai_tag")

    input_frame = tk.Frame(tab3, bg="#f0f0f0")
    input_frame.pack(fill="x", padx=10, pady=(0, 4))

    chat_photo_lbl = tk.Label(input_frame, text="", bg="#f0f0f0",
                              fg="#1E8449", font=("Arial", 8, "italic"))
    chat_photo_lbl.pack(anchor="w")

    entry_row = tk.Frame(input_frame, bg="#f0f0f0")
    entry_row.pack(fill="x")

    chat_entry = tk.Text(entry_row, height=3, width=65, wrap="word")
    chat_entry.pack(side="left", fill="x", expand=True)
    if add_context_menu_fn:
        add_context_menu_fn(chat_entry)

    def attach_chat_photo():
        f = filedialog.askopenfilename(
            title="Attach Photo to Message",
            filetypes=[("Image Files", "*.jpg *.jpeg *.png *.gif *.webp")])
        if f:
            chat_state["photo_path"] = f
            chat_photo_lbl.config(text=f"📎 Attached: {os.path.basename(f)}  (clear with ✖)")

    def clear_chat_photo():
        chat_state["photo_path"] = None
        chat_photo_lbl.config(text="")

    btn_col = tk.Frame(entry_row, bg="#f0f0f0")
    btn_col.pack(side="left", padx=6)
    tk.Button(btn_col, text="📎", command=attach_chat_photo, width=3,
              bg="#854F0B", fg="white").pack(pady=1)
    tk.Button(btn_col, text="✖", command=clear_chat_photo, width=3,
              bg="#5F5E5A", fg="white").pack(pady=1)

    chat_status = tk.Label(tab3, text="", bg="#f0f0f0", fg="#555", font=("Arial", 8, "italic"))
    chat_status.pack(anchor="w", padx=10)

    def send_chat_message(event=None):
        text = chat_entry.get("1.0", "end").strip()
        if not text:
            return "break" if event else None

        photo = chat_state["photo_path"]
        display_text = text + (f"\n📎 [{os.path.basename(photo)}]" if photo else "")
        append_chat("👤 ඔබ", display_text, "user_tag")

        chat_entry.delete("1.0", "end")
        clear_chat_photo()
        chat_status.config(text="⏳ AI ලියමින්...")
        send_btn.config(state="disabled")
        win.update()

        def worker():
            try:
                reply, updated_history = chat_with_claude(
                    chat_state["history"], text,
                    image_path=photo, artifact_context=artifact_ctx_str)
                chat_state["history"] = updated_history

                def on_done():
                    append_chat("🤖 AI Assistant", reply, "ai_tag")
                    chat_status.config(text="✅ සූදානම්")
                    send_btn.config(state="normal")
                win.after(0, on_done)
                if log_action_fn:
                    log_action_fn("AI_CHAT", f"{reg_number}")
            except Exception as e:
                err = str(e)
                def on_err():
                    append_chat("⚠ Error", err, "err_tag")
                    chat_status.config(text="❌ Error — ඉහත බලන්න")
                    send_btn.config(state="normal")
                win.after(0, on_err)

        threading.Thread(target=worker, daemon=True).start()
        return "break" if event else None

    # Enter = send, Shift+Enter = newline
    chat_entry.bind("<Return>", send_chat_message)
    chat_entry.bind("<Shift-Return>", lambda e: None)

    chat_btn_row = tk.Frame(tab3, bg="#f0f0f0")
    chat_btn_row.pack(pady=(4, 8))
    send_btn = tk.Button(chat_btn_row, text="📤  Send  (Enter)", command=send_chat_message,
                         bg="#8E44AD", fg="white", font=("Arial", 10, "bold"), width=18)
    send_btn.pack(side="left", padx=4)

    def clear_conversation():
        if messagebox.askyesno("Confirm", "Chat history එක clear කරන්නද?"):
            chat_state["history"] = []
            chat_display.config(state="normal")
            chat_display.delete("1.0", "end")
            chat_display.config(state="disabled")
            append_chat("🤖 AI Assistant", "Conversation එක clear කළා. අලුතින් start කරමු.", "ai_tag")

    tk.Button(chat_btn_row, text="🗑  Clear Chat", command=clear_conversation,
              bg="#922B21", fg="white", font=("Arial", 9), width=14).pack(side="left", padx=4)

    # ═══ Window-level close ══════════════════════════════════════════════════
    tk.Button(win, text="✖  Close", bg="#5F5E5A", fg="white",
              command=win.destroy, width=12).pack(pady=6)


# ══════════════════════════════════════════════════════════════════════════
# Standalone test (module එක තනියම run කරලා test කරන්න)
# ══════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()

    fake_artifact = {
        "reg_number": "2024/001", "name_en": "Test Ceramic Sherd",
        "material": "Clay", "condition": "Fragmented",
        "found_date": "2024-05-12", "layer": "Layer 3",
        "excavation_site": "Test Site", "weight": "45g",
        "grid_ref": "A-12",
    }

    def fake_get_artifact_by_id(_id):
        class Row(dict):
            def __getitem__(self, k):
                return self.get(k)
        return Row(fake_artifact)

    def fake_log_action(action, details=""):
        print(f"[LOG] {action}: {details}")

    open_ai_assistant_window(
        1, "2024/001", None,
        get_artifact_by_id_fn=fake_get_artifact_by_id,
        log_action_fn=fake_log_action,
        get_connection_fn=None,
        add_context_menu_fn=None,
    )
    root.mainloop()
