from fastmcp import FastMCP
from fastmcp.server.auth.providers.jwt import JWTVerifier
from fastmcp.server.dependencies import get_access_token
from fastmcp.server.middleware.rate_limiting import RateLimitingMiddleware
from fastmcp.server.middleware.response_limiting import ResponseLimitingMiddleware

from config import settings
from services.project import project_lifespan
from tools import TOOLS

INSTRUCTIONS = (
    "Creates and edits PowerPoint, Word and Excel files from a stored template "
    "or an attached file, faithful to its design. Workflow: `list_templates` "
    "unless a file is attached, `start_project`, `run_commands` in few "
    "whole-step batches, `preview_project` after building, `export_project` "
    "at the end. Every tool result stays in the chat, so read narrowly: "
    "`view` (outline, text, issues), `get` on one path with a small `depth`, "
    "`query` with a narrow selector, `get_reference` with a verb (e.g. "
    "`add chart`) only for props the hints leave open."
)

MAX_RESPONSE_BYTES = 100_000

mcp = FastMCP(
    name="OWUI-Office-MCP",
    instructions=INSTRUCTIONS,
    auth=JWTVerifier(
        jwks_uri=settings.jwt_jwks_uri,
        issuer=settings.jwt_issuer,
        algorithm="RS256",
    ),
    middleware=[
        *([RateLimitingMiddleware(
            max_requests_per_second=settings.rate_limit_rps,
            burst_capacity=settings.rate_limit_burst,
            # Keycloak access tokens carry the user in the `sub` claim.
            get_client_id=lambda context: (
                token.claims.get("sub", "anonymous")
                if (token := get_access_token()) else "anonymous"
            ),
        )] if settings.rate_limit_rps else []),
        ResponseLimitingMiddleware(
            max_size=MAX_RESPONSE_BYTES,
            truncation_suffix=(
                "\n\n[Output truncated. Narrow the read: a more specific path or "
                "selector, a smaller depth, or fewer reads per batch.]"
            ),
            # Only OfficeCLI read output grows without bound.
            tools=["run_commands"],
        ),
    ],
    lifespan=project_lifespan,
    tools=TOOLS,
    mask_error_details=True,
)


if __name__ == "__main__":
    mcp.run(
        host="0.0.0.0",
        port=8000,
        transport="http",
        # All state lives in OpenWebUI, so any replica answers any request.
        stateless_http=True,
        show_banner=False,
    )
