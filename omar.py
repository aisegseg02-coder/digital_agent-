import streamlit as st
import json
import os
import tempfile
import sys
from io import StringIO

# Import from the robust design agent
try:
    from design_agent_fixed import run_full_pipeline, format_final_output
except:
    st.error(" Could not import design_agent_fixed_v2. Make sure it's in the same folder.")
    st.stop()

import pandas as pd

# Page config
st.set_page_config(
    page_title="Design Agent - AI Prompt Generator",
    page_icon="🎨",
    layout="wide"
)

# Custom CSS
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1f77b4;
        text-align: center;
        margin-bottom: 1rem;
    }
    .sub-header {
        font-size: 1.2rem;
        color: #666;
        text-align: center;
        margin-bottom: 2rem;
    }
    .success-box {
        background-color: #d4edda;
        border-left: 4px solid #28a745;
        padding: 1rem;
        border-radius: 0.25rem;
        margin: 1rem 0;
    }
    .error-box {
        background-color: #f8d7da;
        border-left: 4px solid #dc3545;
        padding: 1rem;
        border-radius: 0.25rem;
        margin: 1rem 0;
    }
    .warning-box {
        background-color: #fff3cd;
        border-left: 4px solid #ffc107;
        padding: 1rem;
        border-radius: 0.25rem;
        margin: 1rem 0;
    }
    .info-box {
        background-color: #e7f3ff;
        border-left: 4px solid #2196F3;
        padding: 1rem;
        border-radius: 0.25rem;
        margin: 1rem 0;
    }
    .arabic-text {
        direction: rtl;
        text-align: right;
        font-family: 'Arial', sans-serif;
    }
</style>
""", unsafe_allow_html=True)

# Header
st.markdown('<div class="main-header">🎨 وكيل التصميم الذكي</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">مولد الأوامر المدعوم بالذكاء الاصطناعي</div>', unsafe_allow_html=True)

# Sidebar
with st.sidebar:
    st.header("🔑 إعدادات API")
    
    # Check for API key
    api_key = None
    
    # Try to get from Streamlit secrets first
    try:
        if 'GROQ_API_KEY' in st.secrets:
            api_key = st.secrets['GROQ_API_KEY']
            st.success("✓ تم تحميل مفتاح API")
    except:
        pass
    
    # If not in secrets, ask user to input
    if not api_key:
        api_key_input = st.text_input(
            "مفتاح Groq API",
            type="password",
            help="أدخل مفتاح Groq API الخاص بك"
        )
        if api_key_input:
            api_key = api_key_input
            st.success("✓ تم إدخال مفتاح API")
        else:
            st.warning("⚠️ يرجى إدخال مفتاح Groq API للمتابعة")
    
    st.divider()

    st.header("🖼️ توليد الصور (اختياري)")
    generate_images = st.checkbox("تفعيل توليد الصور", value=False)
    
    google_project_id = None
    gemini_api_key = None
    
    if generate_images:
        # Use Tabs for different providers
        img_tab1, img_tab2 = st.tabs(["Gemini (Imagen 3)", "Vertex AI"])
        
        with img_tab1:
            # Try to get from secrets
            try:
                if 'GEMINI_API_KEY' in st.secrets:
                    gemini_api_key = st.secrets['GEMINI_API_KEY']
            except:
                pass
                
            gemini_api_key = st.text_input(
                "مفتاح Gemini API",
                value=gemini_api_key if gemini_api_key else "",
                type="password",
                help="أدخل مفتاح Gemini API لتفعيل Imagen 3 مباشرة"
            )
            
        with img_tab2:
            # Try to get from secrets
            try:
                if 'GOOGLE_CLOUD_PROJECT' in st.secrets:
                    google_project_id = st.secrets['GOOGLE_CLOUD_PROJECT']
            except:
                pass
                
            google_project_id = st.text_input(
                "معرف مشروع Google Cloud",
                value=google_project_id if google_project_id else "",
                help="أدخل معرف مشروع Google Cloud الخاص بك لتفعيل Vertex AI"
            )
            
        if not google_project_id and not gemini_api_key:
            st.warning("⚠️ أدخل مفتاح Gemini أو معرف المشروع لتفعيل توليد الصور عالي الجودة")
    
    st.divider()
    
    st.header("📋 كيفية الاستخدام")
    st.markdown("""
    ### الخطوات:
    1. أدخل مفتاح API في الجانب
    2. ارفع ملف Excel الخاص بك
    3. تأكد من اسم الورقة (Sheet)
    4. اضغط على "توليد الأوامر"
    5. قم بتحميل النتائج
    """)
    
    st.divider()
    
    st.header("⚙️ الإعدادات")
    sheet_name = st.text_input(
        "اسم الورقة", 
        value="Content Plan",
        help="اتركه كما هو أو أدخل اسم الورقة في ملف Excel"
    )
    
    st.divider()
    st.success("✨ This version handles different Excel formats automatically!")

# Main area
st.header("📁 رفع ملف Excel")

# Check if API key is available
if not api_key:
    st.warning("⚠️ يرجى إدخال مفتاح Groq API في الجانب للمتابعة")
    st.stop()

uploaded_file = st.file_uploader(
    "اختر ملف Excel (.xlsx)",
    type=['xlsx'],
    help="ارفع خطة المحتوى الخاصة بك"
)

if uploaded_file:
    col1, col2 = st.columns(2)
    
    with col1:
        st.info(f"📄 **الملف:** {uploaded_file.name}")
        st.info(f"📊 **الحجم:** {uploaded_file.size / 1024:.1f} KB")
    
    with col2:
        # Quick preview
        try:
            preview_df = pd.read_excel(uploaded_file, nrows=3)
            st.metric("الأعمدة", len(preview_df.columns))
            st.metric("الصفوف", len(preview_df))
        except Exception as e:
            st.error(f"خطأ في المعاينة: {str(e)}")
    
    st.divider()
    
    # Generate button
    if st.button("🚀 توليد أوامر الذكاء الاصطناعي", type="primary", use_container_width=True):
        
        # Save temp file
        with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_file:
            tmp_file.write(uploaded_file.getvalue())
            tmp_path = tmp_file.name
        
        try:
            # Create containers
            progress_container = st.container()
            log_container = st.expander("🔍 سجل المعالجة", expanded=False)
            
            with progress_container:
                progress_bar = st.progress(0)
                status = st.empty()
                
                status.info("🔄 بدء الأنبوب...")
                progress_bar.progress(5)
                
                # Capture output
                old_stdout = sys.stdout
                sys.stdout = captured = StringIO()
                
                try:
                    # Run pipeline with API key and image generation settings
                    results = run_full_pipeline(
                        tmp_path, 
                        sheet_name, 
                        api_key=api_key,
                        generate_images=generate_images,
                        project_id=google_project_id,
                        gemini_api_key=gemini_api_key
                    )
                    
                    # Restore stdout
                    sys.stdout = old_stdout
                    log_output = captured.getvalue()
                    
                    # Show log
                    with log_container:
                        st.code(log_output, language="text")
                    
                    progress_bar.progress(100)
                    
                    # Check results
                    if results.get("error"):
                        status.empty()
                        st.markdown(
                            f'<div class="error-box"><b>❌ Error:</b> {results["error"]}</div>',
                            unsafe_allow_html=True
                        )
                        
                        # Show what we got
                        if results.get('stage0'):
                            with st.expander("🔍 Debug Info - Stage 0 (Excel Extraction)"):
                                st.json(results['stage0'])
                        
                        if results.get('stage1'):
                            with st.expander("🔍 Debug Info - Stage 1 (Analysis)"):
                                st.json(results['stage1'])
                        
                        if results.get('stage2'):
                            with st.expander("🔍 Debug Info - Stage 2 (Pippit)"):
                                st.json(results['stage2'])
                    
                    elif not results.get("stage3") or len(results["stage3"]) == 0:
                        status.empty()
                        st.markdown(
                            '<div class="warning-box"><b>⚠️ تحذير:</b> لم يتم توليد أي أوامر. تحقق من بيانات Excel ومفتاح API.</div>',
                            unsafe_allow_html=True
                        )
                        
                        # Show intermediate results
                        if results.get("stage0", {}).get("designs"):
                            with st.expander("📊 البيانات المستخرجة (Stage 0)"):
                                st.json(results.get("stage0", {}))
                        
                        if results.get("stage1"):
                            with st.expander("🎨 التحليل (Stage 1)"):
                                st.json(results.get("stage1", []))
                        
                        if results.get("stage2"):
                            with st.expander("🖼️ أوامر Pippit (Stage 2)"):
                                st.json(results.get("stage2", []))
                    
                    else:
                        # Success!
                        status.empty()
                        st.balloons()
                        
                        st.markdown(
                            f'<div class="success-box"><b>✅ نجاح!</b> تم توليد {len(results["stage3"])} أمر ذكاء اصطناعي</div>',
                            unsafe_allow_html=True
                        )
                        
                        # Stats
                        col1, col2, col3, col4 = st.columns(4)
                        with col1:
                            st.metric("📊 مستخرج", len(results.get('stage0', {}).get('designs', [])))
                        with col2:
                            st.metric("🎨 محلل", len(results.get('stage1', [])))
                        with col3:
                            st.metric("🖼️ Pippit", len(results.get('stage2', [])))
                        with col4:
                            st.metric("✨ نهائي", len(results.get('stage3', [])))
                        
                        # Store in session
                        st.session_state['results'] = results
                        st.session_state['filename'] = uploaded_file.name
                
                except Exception as e:
                    sys.stdout = old_stdout
                    log_output = captured.getvalue()
                    
                    with log_container:
                        st.code(log_output)
                    
                    status.empty()
                    st.markdown(
                        f'<div class="error-box"><b>❌ خطأ في الأنبوب:</b><br>{str(e)}</div>',
                        unsafe_allow_html=True
                    )
                    
                    import traceback
                    with st.expander("🔧 التفاصيل التقنية"):
                        st.code(traceback.format_exc())
        
        finally:
            if os.path.exists(tmp_path):
                os.unlink(tmp_path)

# Results display
if 'results' in st.session_state:
    st.divider()
    st.header("📦 النتائج المولدة")
    
    results = st.session_state['results']
    
    # Tabs
    tab0, tab1, tab2, tab3, tab4 = st.tabs([
        "✨ الأوامر النهائية (عرض سريع)",
        "📊 بيانات Excel",
        "🎨 التحليل",
        "🖼️ أوامر Pippit",
        "📸 الصور المولدة"
    ])
    
    # Tab 0: Quick view of final prompts
    with tab0:
        st.markdown('<div class="info-box arabic-text">🎯 <b>جاهز للاستخدام!</b> انسخ هذه الأوامر إلى ImgFX أو Nano Banana</div>', unsafe_allow_html=True)
        
        if results.get('stage3'):
            # Download buttons first
            col1, col2 = st.columns(2)
            
            formatted = format_final_output(results['stage3'])
            
            with col1:
                st.download_button(
                    "📥 تحميل جميع الأوامر (TXT)",
                    formatted,
                    f"prompts_{st.session_state['filename'].replace('.xlsx', '')}.txt",
                    "text/plain",
                    use_container_width=True
                )
            
            with col2:
                json_str = json.dumps(results['stage3'], ensure_ascii=False, indent=2)
                st.download_button(
                    "📥 تحميل جميع الأوامر (JSON)",
                    json_str,
                    "final_prompts.json",
                    "application/json",
                    use_container_width=True
                )
            
            st.divider()
            
            # Show each design
            for i, prompt in enumerate(results['stage3'], 1):
                num = prompt.get('design_num') or str(i)
                
                with st.expander(f"🎨 تصميم #{num}", expanded=(i==1)):
                    
                    col1, col2 = st.columns([3, 1])
                    
                    with col1:
                        st.markdown("**✏️ أمر ImgFX:**")
                        st.text_area(
                            "imgfx",
                            prompt.get('imgfx_prompt', 'N/A'),
                            height=120,
                            key=f"img_{num}_{i}",
                            label_visibility="collapsed"
                        )
                        
                        st.markdown("**🚫 الأمر السلبي (Negative):**")
                        st.text_area(
                            "negative",
                            prompt.get('negative_prompt', 'N/A'),
                            height=80,
                            key=f"neg_{num}_{i}",
                            label_visibility="collapsed"
                        )
                    
                    with col2:
                        st.markdown("**📐 الإعدادات:**")
                        st.code(prompt.get('aspect_ratio', '4:5'), language="text")
                        
                        st.markdown("**💎 الجودة:**")
                        st.info(prompt.get('quality_notes', 'N/A'))
        else:
            st.warning("No final prompts available")
    
    # Tab 1: Excel data
    with tab1:
        st.subheader("البيانات المستخرجة من Excel")
        
        if results.get('stage0', {}).get('designs'):
            designs = results['stage0']['designs']
            st.success(f"✓ تم استخراج {len(designs)} تصميم")
            
            # Show as table
            df = pd.DataFrame(designs)
            st.dataframe(df, use_container_width=True)
            
            # Download
            json_str = json.dumps(results['stage0'], ensure_ascii=False, indent=2)
            st.download_button(
                "📥 تحميل بيانات Excel (JSON)",
                json_str,
                "stage0_data.json",
                "application/json"
            )
        else:
            st.warning("لم يتم استخراج بيانات")
    
    # Tab 2: Analysis
    with tab2:
        st.subheader("التحليل الإبداعي")
        
        if results.get('stage1'):
            for design in results['stage1']:
                with st.expander(f"تصميم #{design.get('design_num', '?')}"):
                    st.json(design)
            
            json_str = json.dumps(results['stage1'], ensure_ascii=False, indent=2)
            st.download_button(
                "📥 تحميل التحليل (JSON)",
                json_str,
                "stage1_analysis.json",
                "application/json"
            )
        else:
            st.warning("لا يوجد تحليل متاح")
    
    # Tab 3: Pippit
    with tab3:
        st.subheader("أوامر Pippit.ai")
        
        if results.get('stage2'):
            for prompt in results['stage2']:
                with st.expander(f"تصميم #{prompt.get('design_num', '?')}"):
                    st.markdown("**الأمر:**")
                    st.code(prompt.get('pippit_prompt', 'N/A'), language="text")
                    
                    if 'layout_notes' in prompt:
                        st.markdown("**ملاحظات التنسيق:**")
                        for note in prompt.get('layout_notes', []):
                            st.write(f"• {note}")
            
            json_str = json.dumps(results['stage2'], ensure_ascii=False, indent=2)
            st.download_button(
                "📥 تحميل أوامر Pippit (JSON)",
                json_str,
                "stage2_pippit.json",
                "application/json"
            )
        else:
            st.warning("لا توجد أوامر Pippit متاحة")

    # Tab 4: Generated Images
    with tab4:
        st.subheader("الصور المولدة (Gemini / Vertex AI / Pollinations)")
        
        if results.get('stage4'):
            images = results['stage4']
            st.success(f"✓ عرض {len(images)} صورة مولدة")
            
            # Create a lookup for prompts
            prompt_lookup = {str(p.get('design_num')): p for p in results.get('stage3', [])}
            
            # Display images
            for i, img_data in enumerate(images):
                num = str(img_data.get('design_num', i+1))
                img_path = img_data.get('image_path')
                prompt_info = prompt_lookup.get(num, {})
                
                with st.container():
                    col1, col2 = st.columns([1, 1])
                    
                    with col1:
                        if img_path and os.path.exists(img_path):
                            st.image(img_path, caption=f"تصميم #{num}", use_container_width=True)
                            with open(img_path, "rb") as file:
                                st.download_button(
                                    label=f"تحميل الصورة #{num}",
                                    data=file,
                                    file_name=f"design_{num}.png",
                                    mime="image/png",
                                    key=f"dl_{num}"
                                )
                        else:
                            st.error(f"الصورة للتصميم #{num} غير موجودة")
                    
                    with col2:
                        st.markdown(f"### 🎨 تصميم #{num}")
                        st.markdown("**الأمر المستخدم:**")
                        st.info(prompt_info.get('imgfx_prompt', 'N/A'))
                        st.markdown("**ملاحظات الجودة:**")
                        st.write(prompt_info.get('quality_notes', 'N/A'))
                        st.markdown(f"**نسبة العرض إلى الارتفاع:** `{prompt_info.get('aspect_ratio', 'N/A')}`")
                    
                    st.divider()
        else:
            if generate_images:
                st.info("لم يتم توليد صور بعد. تأكد من توفير مفتاح Gemini API أو معرف مشروع Google Cloud صالح.")
            else:
                st.info("توليد الصور معطل. قم بتفعيله من الجانب لتوليد الصور مباشرة.")

# Footer
st.divider()
st.markdown("""
<div style="text-align: center; color: #666; padding: 1.5rem;">
    <p><b>🎨 وكيل التصميم v2.2 (عربي)</b></p>
    <p>مدعوم بواسطة Groq LLaMA 3.3 70B | مصمم للمحتوى المتميز</p>
</div>
""", unsafe_allow_html=True)