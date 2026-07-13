from pathlib import Path


def test_streamlit_requirement_includes_android_upload_timeout_mitigation():
    requirements = Path(__file__).resolve().parents[1] / "requirements.txt"
    streamlit_requirement = next(
        line.strip() for line in requirements.read_text(encoding="utf-8").splitlines()
        if line.strip().startswith("streamlit")
    )

    assert streamlit_requirement == "streamlit==1.52.0"