# Initial setup details

PROJECT_NAME="dagnabit"
PYTHON_VERSION="3.14"

if ! command -v uv &>/dev/null; then
  echo "Installing uv..."
  curl -LsSf https://astral.sh/uv/install.sh | sh
  export PATH="$HOME/.local/bin:$PATH"
fi

echo "Creating library project: $PROJECT_NAME"
uv init --lib "$PROJECT_NAME"
cd "$PROJECT_NAME"
. .venv/bin/activate
uv python pin "$PYTHON_VERSION"

cat <<EOF> .pre-commit-config.yaml
repos:
  - repo: https://github.com/astral-sh/ruff-pre-commit
    rev: v0.17.6   # update to latest Ruff tag
    hooks:
      - id: ruff-check
        args: [--fix]
      - id: ruff-format

  - repo: https://github.com/astral-sh/ty-pre-commit
    rev: v1.3.0    # update to latest ty tag
    hooks:
      - id: ty
EOF
uv add --dev ruff ty prek pytest pytest-cov
uv run prek install
mkdir -p tests
touch tests/__init__.py

cat <<EOF>tests/test_placeholder.py
def test_placeholder():
    assert True
EOF

cat <<EOF>pyproject.toml
[project]
name = "${PROJECT_NAME}"
version = "0.1.0"
requires-python = ">=3.14"

[tool.ruff]
line-length = 88
target-version = "py314"

[tool.ruff.lint]
select = ["E", "F", "I", "UP", "B"]

[tool.pytest.ini_options]
testpaths = ["tests"]
addopts = [
    "--strict-markers",
    "--strict-config",
    "-ra",
    "--cov=src",
    "--cov-report=term-missing",
]
EOF
uv run pytest -q
