export async function graphFetchJson<T>(url: string, accessToken: string, init: RequestInit = {}, attempt = 0): Promise<T> {
  const response = await fetch(url, {
    ...init,
    headers: {
      accept: "application/json",
      authorization: `Bearer ${accessToken}`,
      ...(init.headers ?? {})
    }
  });

  if ([429, 500, 502, 503, 504].includes(response.status) && attempt < 8) {
    const retryAfter = Number(response.headers.get("retry-after"));
    const delay = Number.isFinite(retryAfter) && retryAfter > 0
      ? retryAfter * 1000
      : Math.min(60000, 1000 * 2 ** attempt);
    await new Promise((resolve) => setTimeout(resolve, delay));
    return graphFetchJson<T>(url, accessToken, init, attempt + 1);
  }

  const body = await response.json().catch(() => ({}));
  if (!response.ok) {
    const message = typeof body?.error?.message === "string" ? body.error.message : response.statusText;
    throw new Error(`${response.status} ${message}`);
  }

  return body as T;
}

export async function graphFetchArray<T>(url: string, accessToken: string): Promise<T[]> {
  const all: T[] = [];
  let next: string | undefined = url;
  while (next) {
    const currentUrl = next;
    const page: { value?: T[]; "@odata.nextLink"?: string } = await graphFetchJson(currentUrl, accessToken);
    all.push(...(page.value ?? []));
    next = page["@odata.nextLink"];
  }
  return all;
}
