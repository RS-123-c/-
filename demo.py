import os

import app._langchain_compat  # noqa: F401 — 须在加载 LangChain 前修补 langchain.verbose

from app.api import app

if __name__ == "__main__":
    import uvicorn

    port = int(os.getenv("BISHE2_PORT", os.getenv("PORT", "8000")))
    uvicorn.run(app, host="127.0.0.1", port=port, reload=False)
