export interface ApiErrorPayload {
  code: string;
  message: string;
  details?: unknown;
}

export class BusinessError extends Error {
  public readonly code: string;
  public readonly details?: unknown;

  constructor(payload: ApiErrorPayload) {
    super(payload.message);
    this.code = payload.code;
    this.details = payload.details;
  }
}

export class ApiClient {
  constructor(private readonly baseUrl: string) {}

  async get<T>(path: string): Promise<T> {
    return this.request<T>(path, { method: "GET" });
  }

  async post<T>(path: string, body: unknown): Promise<T> {
    return this.request<T>(path, {
      method: "POST",
      body: JSON.stringify(body)
    });
  }

  async patch<T>(path: string, body: unknown): Promise<T> {
    return this.request<T>(path, {
      method: "PATCH",
      body: JSON.stringify(body)
    });
  }

  private async request<T>(path: string, init: RequestInit): Promise<T> {
    const response = await fetch(`${this.baseUrl}${path}`, {
      ...init,
      headers: {
        "Content-Type": "application/json",
        ...(init.headers ?? {})
      }
    });
    const data = await response.json();
    if (!response.ok) {
      const payload: ApiErrorPayload = {
        code: data?.code ?? "UNEXPECTED_ERROR",
        message: data?.message ?? "Error de negocio.",
        details: data?.details
      };
      throw new BusinessError(payload);
    }
    return data as T;
  }
}
