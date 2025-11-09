import streamlit as st
import os
from julius_engine.v29_engine import process_pptx

# -------------------------------
# SIMPLE LOGIN SYSTEM
# -------------------------------
def login():

    st.title("🔐 Julius Login")

    password = st.text_input("Enter password", type="password")

    if st.button("Login"):
        if password == "mtn_cvm2025":     # ✅ Change this to your preferred password
            st.session_state["logged_in"] = True
            st.success("Login successful!")
        else:
            st.error("Incorrect password. Please try again.")

    st.stop()


# -------------------------------
# MAIN APP AFTER LOGIN
# -------------------------------
def app():

    st.sidebar.title("⚙️ Settings & Inputs")

    # Client brand entry
    brand_input = st.sidebar.text_input(
        "Client Brand(s)",
        placeholder="e.g., Sprite, Fanta"
    )

    # File upload
    uploaded_file = st.sidebar.file_uploader(
        "Upload PPTX file",
        type=["pptx"]
    )

    st.title("📊 Julius Automated Insight Engine")

    st.markdown("""
    This tool automatically:
    - Generates **crisp, insight-driven commentary**  
    - Builds slide-by-slide **storytelling narratives**  
    - Creates an **executive summary**  
    """)

    # Error handling for file uploads
    if uploaded_file is not None:

        # ✅ File size validation (e.g., max 20MB)
        max_size_mb = 20
        file_size_mb = uploaded_file.size / (1024 * 1024)

        if file_size_mb > max_size_mb:
            st.error(f"File too large ({file_size_mb:.1f} MB). Max allowed size is {max_size_mb} MB.")
            st.stop()

        st.success(f"File uploaded: {uploaded_file.name} ({file_size_mb:.1f} MB)")

        # Convert brands text → list
        client_brands = [b.strip() for b in brand_input.split(",") if b.strip()]

        if st.button("Run Julius Engine ✅"):

            if not client_brands:
                st.error("Please enter at least one client brand.")
                st.stop()

            with st.spinner("🔄 Processing your deck... This may take a few minutes."):

                # Save upload to temp path
                input_path = "temp_input.pptx"
                output_path = "julius_output.pptx"

                with open(input_path, "wb") as f:
                    f.write(uploaded_file.getbuffer())

                # Run your processing engine (from v29_engine.py)
                result = process_pptx(
                    input_path,
                    output_path,
                    client_brands
                )

            st.success("✅ Julius has finished processing your deck!")

            # Provide download link
            with open(output_path, "rb") as f:
                st.download_button(
                    label="📥 Download Processed PPTX",
                    data=f,
                    file_name="Julius_Annotated_Deck.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )

            # Show diagnostic results
            st.subheader("📄 Processing Summary")
            st.json(result)

    else:
        st.info("Upload a PPTX file to get started.")


# -------------------------------
# ENTRYPOINT
# -------------------------------
if "logged_in" not in st.session_state:
    st.session_state["logged_in"] = False

if not st.session_state["logged_in"]:
    login()
else:
    app()
