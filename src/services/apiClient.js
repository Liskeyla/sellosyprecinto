export class BusinessError extends Error {
    code;
    details;
    constructor(payload) {
        super(payload.message);
        this.code = payload.code;
        this.details = payload.details;
    }
}
export class ApiClient {
    baseUrl;
    constructor(baseUrl) {
        this.baseUrl = baseUrl;
    }
    async get(path) {
        return this.request(path, { method: "GET" });
    }
    async post(path, body) {
        return this.request(path, {
            method: "POST",
            body: JSON.stringify(body)
        });
    }
    async patch(path, body) {
        return this.request(path, {
            method: "PATCH",
            body: JSON.stringify(body)
        });
    }
    async request(path, init) {
        const response = await fetch(`${this.baseUrl}${path}`, {
            ...init,
            headers: {
                "Content-Type": "application/json",
                ...(init.headers ?? {})
            }
        });
        const data = await response.json();
        if (!response.ok) {
            const payload = {
                code: data?.code ?? "UNEXPECTED_ERROR",
                message: data?.message ?? "Error de negocio.",
                details: data?.details
            };
            throw new BusinessError(payload);
        }
        return data;
    }
}
