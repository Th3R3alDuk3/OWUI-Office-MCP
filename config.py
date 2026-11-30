from pydantic import PositiveFloat, PositiveInt
from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    model_config = SettingsConfigDict(
        env_file=".env",
        env_file_encoding="utf-8",
        extra="ignore",
        # An empty value counts as unset.
        env_ignore_empty=True,
    )

    jwt_issuer: str
    jwt_jwks_uri: str

    owui_base_url: str

    max_concurrent_requests: PositiveInt
    max_concurrent_requests_per_user: PositiveInt

    # unset for no limit
    rate_limit_rps: PositiveFloat | None = None
    # unset for twice rate_limit_rps
    rate_limit_burst: PositiveInt | None = None

    officecli_max_processes: PositiveInt
    # MB; managed heap of one OfficeCLI run
    officecli_max_memory: PositiveInt
    # seconds; one OfficeCLI run
    officecli_timeout: PositiveFloat
    # seconds; waiting for an OfficeCLI process
    officecli_queue_timeout: PositiveFloat


settings = Settings()  # pyright: ignore[reportCallIssue]
