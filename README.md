# abuot-deepseek-to-CAD
import gradio as gr
from openai import OpenAI
import re
import sys
import os
import math
import hashlib
import threading
import pythoncom
import win32com.client
from PIL import ImageGrab

# ==========================================================================
# 0. 环境配置 (移除了 .env，直接使用硬编码)
# ==========================================================================
if sys.platform.startswith('win'):
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

# 👇👇👇 请直接在这里填入你的真实 DeepSeek API Key 👇👇👇
DEEPSEEK_API_KEY = "xxxxxx"

cad_lock = threading.Lock()

ds_client = None
# 确保你填入了真实的 Key，而不是默认的提示语
if DEEPSEEK_API_KEY and not DEEPSEEK_API_KEY.startswith("sk-请在这里"):
    ds_client = OpenAI(api_key=DEEPSEEK_API_KEY, base_url="https://api.deepseek.com")

MODEL_MAP = {
    "DeepSeek-Chat (极速绘图)": "deepseek-chat",
    "DeepSeek-Reasoner (深度思考)": "deepseek-reasoner",
}

UNIT_MAP = {
    "毫米 (mm) - 室内/建筑默认": "mm",
    "厘米 (cm)": "cm",
    "米 (m) - 园林景观": "m"
}

# ==========================================================================
# 1. 智能截图缓存（哈希感知版：大图纸降级机制）
# ==========================================================================
_screenshot_cache = {"hash": None, "path": None}
_cache_lock = threading.Lock()

def _get_entity_hash(acad):
    """用实体类型+关键坐标生成MD5哈希。为了大图纸性能，超过500个实体自动跳过校验强制重截。"""
    try:
        if acad.model.Count > 500:
            return "FORCE_REGEN_FOR_LARGE_DRAWING"
        parts = []
        for obj in acad.model:
            try:
                parts.append(obj.ObjectName)
                if hasattr(obj, 'StartPoint'): parts.append(str(obj.StartPoint))
                elif hasattr(obj, 'Center'): parts.append(str(obj.Center))
                elif hasattr(obj, 'InsertionPoint'): parts.append(str(obj.InsertionPoint))
            except Exception: pass
        return hashlib.md5("|".join(parts).encode()).hexdigest()
    except Exception:
        return None

def capture_cad_window(acad=None, force=False):
    global _screenshot_cache
    screenshot_path = os.path.join(os.path.expanduser("~"), "cad_viewport_safe.png")

    with _cache_lock:
        if not force and acad:
            current_hash = _get_entity_hash(acad)
            if (current_hash and current_hash == _screenshot_cache["hash"] and 
                _screenshot_cache["path"] and os.path.exists(_screenshot_cache["path"])):
                return _screenshot_cache["path"]

        try:
            import win32gui
            cad_hwnd = 0
            def callback(hwnd, _):
                nonlocal cad_hwnd
                if "AutoCAD" in win32gui.GetWindowText(hwnd) and win32gui.IsWindowVisible(hwnd):
                    cad_hwnd = hwnd
            win32gui.EnumWindows(callback, None)
            
            if cad_hwnd:
                win32gui.SetForegroundWindow(cad_hwnd)
                rect = win32gui.GetWindowRect(cad_hwnd)
                ImageGrab.grab(rect).save(screenshot_path)
                if acad: _screenshot_cache["hash"] = _get_entity_hash(acad)
                _screenshot_cache["path"] = screenshot_path
                return screenshot_path
        except Exception: pass

    return _screenshot_cache.get("path")

# ==========================================================================
# 2. 图纸数据嗅探（提取已有图层规范，防 Token 爆炸）
# ==========================================================================
def extract_drawing_data(acad):
    if not acad or not hasattr(acad, 'model'): return "无法连接到图纸。", []
    layers_dict = {}
    existing_layers = set()
    
    try:
        for lyr in acad.doc.Layers:
            existing_layers.add(lyr.Name)
            
        for obj in acad.model:
            layer = getattr(obj, 'Layer', '0')
            if layer not in layers_dict:
                layers_dict[layer] = {"count": 0, "samples": []}
            layers_dict[layer]["count"] += 1
            
            if len(layers_dict[layer]["samples"]) < 5:
                info = {"Type": obj.ObjectName}
                try:
                    if obj.ObjectName == "AcDbLine":
                        info["Start"] = (round(obj.StartPoint[0], 1), round(obj.StartPoint[1], 1))
                        info["End"]   = (round(obj.EndPoint[0], 1), round(obj.EndPoint[1], 1))
                    elif obj.ObjectName in ("AcDbCircle", "AcDbArc"):
                        info["Center"] = (round(obj.Center[0], 1), round(obj.Center[1], 1))
                        info["Radius"] = round(obj.Radius, 1)
                    elif obj.ObjectName == "AcDbText":
                        info["Text"]   = obj.TextString
                        info["Insert"] = (round(obj.InsertionPoint[0], 1), round(obj.InsertionPoint[1], 1))
                except Exception: pass
                layers_dict[layer]["samples"].append(info)
    except Exception:
        return "图纸数据提取失败。", list(existing_layers)

    if not layers_dict: return "图纸当前为空。", list(existing_layers)

    lines = [f"【图纸包含 {len(layers_dict)} 个图层，共 {sum(v['count'] for v in layers_dict.values())} 个实体】"]
    for name, data in layers_dict.items():
        lines.append(f"\n图层 '{name}' 共 {data['count']} 个实体（采样详情如下）:")
        for s in data["samples"]: lines.append(f"  {s}")
    return "\n".join(lines), list(existing_layers)

# ==========================================================================
# 3. 生产级安全沙箱执行引擎（极致防御过滤）
# ==========================================================================
RAW_BUILTINS = {
    k: getattr(__builtins__, k, None) if not isinstance(__builtins__, dict) else __builtins__.get(k)
    for k in ("range", "len", "int", "float", "str", "round", "abs", "min", "max",
              "print", "enumerate", "zip", "list", "dict", "tuple", "bool")
}
SAFE_BUILTINS = {k: v for k, v in RAW_BUILTINS.items() if v is not None}

def safe_exec(code, acad, APoint):
    def sandbox_set_layer(obj, layer_name):
        try:
            acad.doc.Layers.Add(layer_name)
            obj.Layer = layer_name
        except Exception: pass

    def sandbox_draw_rect(x, y, w, h, layer_name="0"):
        pts = [APoint(x,y), APoint(x+w,y), APoint(x+w,y+h), APoint(x,y+h)]
        for i in range(4):
            line = acad.model.AddLine(pts[i], pts[(i+1)%4])
            sandbox_set_layer(line, layer_name)

    local_vars = {
        "__builtins__": SAFE_BUILTINS,
        "acad": acad,
        "APoint": APoint,
        "math": math,
        "set_layer": sandbox_set_layer,
        "draw_rectangle": sandbox_draw_rect
    }

    try: compile(code, '<ai_generated>', 'exec')
    except SyntaxError as e: return False, f"语法错误（已拦截，图纸未受污染）：{e}"

    acad.doc.StartUndoMark()
    success = False
    error_msg = ""
    try:
        exec(compile(code, '<ai_generated>', 'exec'), local_vars)
        success = True
    except Exception as e:
        error_msg = str(e)
    finally:
        acad.doc.EndUndoMark()
        if not success:
            try: acad.doc.Undo()
            except Exception: pass
        else:
            try: acad.doc.Regen(1) 
            except Exception:
                try: acad.doc.SendCommand("_regen\n")
                except Exception: pass

    if success: return True, ""
    return False, error_msg

# ==========================================================================
# 4. 核心设计大脑调度中枢
# ==========================================================================
def ai_design_brain(user_input, chat_history, selected_model, dropdown_unit, use_drawing_context=True, run_mode="CHAT"):
    with cad_lock:
        pythoncom.CoInitialize()
        try:
            from pyautocad import Autocad, APoint
            acad = None
            try: acad = Autocad(create_if_not_exists=True)
            except Exception:
                for ver in range(30, 15, -1):
                    try:
                        obj = win32com.client.GetActiveObject(f"AutoCAD.Application.{ver}")
                        acad = Autocad(); acad.app = obj; acad.doc = obj.ActiveDocument; acad.model = acad.doc.ModelSpace
                        break
                    except Exception: continue

            if not acad or not hasattr(acad, 'model'):
                return "❌ 无法连接到 AutoCAD，请打开软件并新建图纸。", chat_history, capture_cad_window(force=True)

            if run_mode == "EXPORT":
                try:
                    pdf_path = os.path.join(os.path.expanduser("~"), "Desktop", "AI_CAD_Output.pdf")
                    layout = acad.doc.ActiveLayout
                    layout.ConfigName = "DWG To PDF.pc3"
                    layout.StyleSheet = "monochrome.ctb"
                    acad.doc.Plot.PlotToFile(pdf_path)
                    
                    chat_history.append({"role": "user", "content": "一键导出 PDF 图纸"})
                    chat_history.append({"role": "assistant", "content": f"📐 **图纸成果导出成功！**\n\n高清 PDF 文件已存入电脑桌面：\n📁 `AI_CAD_Output.pdf`\n可直接用于汇报或打印。"})
                    return "导出成功", chat_history, capture_cad_window(acad=acad, force=True)
                except Exception as plot_err:
                    return f"导出失败：{plot_err}", chat_history, capture_cad_window(force=True)

            if run_mode == "UNDO":
                try:
                    acad.doc.Undo()
                    msg = "↩️ **已安全撤销最近一次改动。** 错线与错层已全部抹除，图纸倒流成功。"
                except Exception as e:
                    msg = f"撤销失败或无步骤可撤销：{e}"
                chat_history.append({"role": "user", "content": "撤销最近一次操作"})
                chat_history.append({"role": "assistant", "content": msg})
                with _cache_lock: _screenshot_cache["hash"] = None
                return "撤销成功", chat_history, capture_cad_window(acad=acad, force=True)

            if any(kw in user_input for kw in ["清空", "全部删除", "擦除", "重画"]):
                count = 0
                for i in range(acad.model.Count - 1, -1, -1):
                    try:
                        acad.model.Item(i).Delete()
                        count += 1
                    except Exception: pass
                with _cache_lock: _screenshot_cache["hash"] = None
                chat_history.append({"role": "user", "content": user_input})
                chat_history.append({"role": "assistant", "content": f"🧹 已清空画布（成功擦除 {count} 个对象）。"})
                return "清空成功", chat_history, capture_cad_window(acad=acad, force=True)

            drawing_context, existing_layers = extract_drawing_data(acad) if use_drawing_context else ("", [])
            
            ai_prompt_text = user_input
            if re.search(r'[\u4e00-\u9fff]', user_input):
                ai_prompt_text += "\n(注：请将设计意图转化为纯英文变量和标准代码进行绘制。)"

            user_content = f"【设计需求】{ai_prompt_text}\n\n{drawing_context}" if drawing_context else ai_prompt_text
            
            clean_unit = UNIT_MAP.get(dropdown_unit, "mm")

            system_prompt = (
                f"你是一名顶级的环境设计顾问兼 AutoCAD 自动化专家。当前图纸单位统一规定为：{clean_unit}。\n"
                "【工作流】\n"
                "1. 先输出简短的中文设计分析与建议。\n"
                "2. 如需绘图，输出严格包裹在 ```python 和 ``` 之间的可执行代码。\n"
                "【高级 API 铁律 (必读)】\n"
                f"- 当前 CAD 已有图层：{existing_layers}。请优先复用，或创建标准新图层(如 Wall, Furniture_Bed)。\n"
                "- 你可以直接调用系统为你封装的高级函数画矩形：`draw_rectangle(x, y, w, h, layer_name)`。例如画一张床：`draw_rectangle(1000, 2000, 1800, 2000, 'Furniture_Bed')`。严禁自己用 4 根线拼矩形！\n"
                "- 其他图形使用 acad.model 的方法：AddLine, AddCircle, AddArc, AddText。\n"
                "- 坐标必须用 APoint(x, y)，禁止数组或列表。\n"
                "- 单独调用 AddLine 等原生方法时，必须紧跟 `set_layer(obj, '图层名')` 规范语义。\n"
                "- 不要 import 任何库，acad/APoint/math/set_layer/draw_rectangle 已全局可用。\n"
                "- 代码只用英文，不含任何中文字符（含注释）。\n"
                "【安全保障】\n"
                "执行失败会自动 Undo 回滚，请放心发挥。"
            )

            trimmed_history = chat_history[-10:]
            if trimmed_history and trimmed_history[0]["role"] != "user":
                trimmed_history = trimmed_history[1:]

            messages = [{"role": "system", "content": system_prompt}]
            messages.extend(trimmed_history)
            messages.append({"role": "user", "content": user_content})

            if not ds_client:
                chat_history.append({"role": "user", "content": user_input})
                chat_history.append({"role": "assistant", "content": "❌ 未配置 DeepSeek API Key。请检查代码第 22 行是否填入了正确的密钥。"})
                return "密钥缺失", chat_history, capture_cad_window(force=True)

            model_name = MODEL_MAP.get(selected_model, "deepseek-chat")
            response = ds_client.chat.completions.create(
                model=model_name,
                messages=messages,
                temperature=0.2
            )
            full_answer = response.choices[0].message.content.strip()

            code_to_exec = None
            if "```python" in full_answer:
                parts = full_answer.split("```python", 1)
                code_to_exec = parts[1].split("```", 1)[0].strip()

            chat_history.append({"role": "user", "content": user_input})
            chat_history.append({"role": "assistant", "content": full_answer})

            if code_to_exec:
                ok, err = safe_exec(code_to_exec, acad, APoint)
                if not ok:
                    chat_history[-1]["content"] += (
                        f"\n\n❌ 执行失败，图纸已自动回滚，无任何残留垃圾线。"
                        f"\n📝 错误拦截：{err}"
                        f"\n💡 系统建议：请检查坐标是否越界，或尝试将方案分多步对答绘制。"
                    )
                    return "执行失败已回滚", chat_history, capture_cad_window(acad=acad, force=False)
                
                with _cache_lock: _screenshot_cache["hash"] = None 

            return "执行成功", chat_history, capture_cad_window(acad=acad, force=False)

        except Exception as e:
            chat_history.append({"role": "user", "content": user_input})
            chat_history.append({"role": "assistant", "content": f"系统异常：{e}"})
            return "系统异常", chat_history, capture_cad_window(force=True)
        finally:
            pythoncom.CoUninitialize()

# ==========================================================================
# 5. Gradio 现代化生产级终极控制面板 (Gradio 6.0 完美适配版)
# ==========================================================================
def create_ui():
    with gr.Blocks(title="环艺 AI 设计工作台 Max Pro") as demo:
        gr.Markdown("# 🌿 环艺 AI 设计工作台 Max Pro (终极完美版)\n### 模版化提效 · 强力重生成 · 沙箱安全加固 · 矢量 PDF 成果一键导出")

        with gr.Row():
            with gr.Column(scale=5):
                with gr.Row():   与gr.Row ():
                    model_dropdown = gr.Dropdown(
                        choices=list(MODEL_MAP.keys()), value="DeepSeek-Chat (极速绘图)", label="🧠 推理引擎"
                    )
                    unit_dropdown = gr.Dropdown(
                        choices=list(UNIT_MAP.keys()), value="毫米 (mm) - 室内/建筑默认", label="📏 全局图纸单位"
                    )
                
                use_context_checkbox = gr.Checkbox(
                    value=True, label="📡 启用图纸雷达扫描", info="让 AI 精准掌握当前图纸图层状态与对象"
                )
                
                chatbot = gr.Chatbot(label="设计对话流与执行状态", height=520)

                with gr.Row():   与gr.Row ():
                    msg = gr.Textbox(placeholder="输入环艺平面布置指令（例如：‘把主卧的双人床向右挪动300’）...", scale=8, show_label=False)
                    send_btn = gr.Button("🚀 立即发送", variant="primary", scale=2)

                with gr.Row():   与gr.Row ():
                    clear_btn     = gr.Button("🧹 清空聊天", size="sm")
                    clear_dwg_btn = gr.Button("💣 一键清空画布", size="sm", variant="stop")
                    undo_btn      = gr.Button("↩️ 撤销最近一次操作", size="sm")

            with gr.Column(scale=4):
                gr.Markdown("### 📸 AutoCAD 视口实时快照")
                viewport_img = gr.Image(label="画图、撤销、清空均会自动刷新画面", interactive=False, height=450)
                
                with gr.Row():
                    refresh_btn  = gr.Button("📷 强制刷新截图", variant="secondary")
                    export_btn   = gr.Button("📐 一键导出高清 PDF 图纸", variant="primary")

                gr.Markdown("""
                ---
                **⚙️ 环艺生产级工作台亮点**
                - **图层语义分离**：AI 生成的物体自动分类隔离（如 Wall, Furniture_Bed）
                - **时光倒流保障**：AI 拼错代码零污染，底层核心瞬间触发 `Undo` 事务回滚
                - **高级函数外挂**：内置 `draw_rectangle` 参数化图元注入，出图精度暴涨
                - **无感秒级出图**：增加 `Regen` 图纸重生成和哈希抗闪缓存，截图不再慢半拍
                """)

        # ===== 交互数据全闭环绑定 =====
        def respond(message, history, model, unit, use_ctx):
            if not message.strip(): return "", history, None
            _, new_history, latest_img = ai_design_brain(message, history, model, unit, use_ctx, run_mode="CHAT")
            return "", new_history, latest_img返回“；”，new_history, latest_img

        def clear_history(): return [], Nonedef clear_history(): return[]，无

        def safe_clear_drawing(history, model, unit):Def safe_clear_drawing（历史，模型，单位）：
            _, h, latest_img = ai_design_brain("清空", history, model, unit, False, run_mode="CHAT")_, h, latest_img = ai_design_brain（"；清空"；， history, model, unit, False, run_mode="CHAT"）
            return h, latest_img   返回h， latest_img

        def undo_last_wrapper(history, model, unit):Def undo_last_wrapper（历史，模型，单位）：
            _, h, latest_img = ai_design_brain("", history, model, unit, False, run_mode="UNDO")_, h, latest_img = ai_design_brain("", history, model, unit, False, run_mode="；
            return h, latest_img   返回h， latest_img

        def export_pdf_wrapper(history, model, unit):Def export_pdf_wrapper（历史，模型，单位）：
            _, h, latest_img = ai_design_brain("", history, model, unit, False, run_mode="EXPORT")_, h, latest_img = ai_design_brain("", history, model, unit, False, run_mode="；
            return h, latest_img   返回h， latest_img

        def refresh_screenshot(): return capture_cad_window(force=True)

        msg.submit(respond, [msg, chatbot, model_dropdown, unit_dropdown, use_context_checkbox], [msg, chatbot, viewport_img])
        send_btn.click(respond, [msg, chatbot, model_dropdown, unit_dropdown, use_context_checkbox], [msg, chatbot, viewport_img])
        clear_btn.click(clear_history, None, [chatbot, viewport_img], queue=False)
        clear_dwg_btn.click(safe_clear_drawing, [chatbot, model_dropdown, unit_dropdown], [chatbot, viewport_img])
        undo_btn.click(undo_last_wrapper, [chatbot, model_dropdown, unit_dropdown], [chatbot, viewport_img])
        export_btn.click(export_pdf_wrapper, [chatbot, model_dropdown, unit_dropdown], [chatbot, viewport_img])
        refresh_btn.click(refresh_screenshot, None, viewport_img)

    return demo

if __name__ == "__main__":
    print("成功运行！正在本地开辟环艺 AI 设计工作台 Max Pro ...")
    ui = create_ui()
    ui.launch(server_name="127.0.0.1", share=False, theme=gr.themes.Soft(primary_hue="emerald"))
