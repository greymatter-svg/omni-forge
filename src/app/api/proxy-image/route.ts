import { NextRequest, NextResponse } from 'next/server';

const USER_AGENT = 'PPTXForge/1.0 (https://github.com/pptx-forge; local-client)';

export async function GET(req: NextRequest) {
  const targetUrl = req.nextUrl.searchParams.get('url') || '';

  let parsed: URL;
  try {
    parsed = new URL(targetUrl);
  } catch {
    return NextResponse.json({ error: 'Invalid URL' }, { status: 400 });
  }

  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    return NextResponse.json({ error: 'Unsupported protocol' }, { status: 400 });
  }

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 8000);

  try {
    const res = await fetch(parsed.toString(), {
      redirect: 'follow',
      signal: controller.signal,
      headers: {
        'User-Agent': USER_AGENT,
        Accept: 'image/png,image/jpeg,image/webp,image/gif,*/*;q=0.8',
      },
    });

    if (!res.ok) {
      return NextResponse.json(
        { error: `Upstream returned ${res.status}` },
        { status: 502 }
      );
    }

    const contentType = res.headers.get('content-type') || 'application/octet-stream';
    if (!contentType.startsWith('image/')) {
      return NextResponse.json({ error: 'Upstream did not return an image' }, { status: 415 });
    }

    const bytes = await res.arrayBuffer();
    if (bytes.byteLength === 0) {
      return NextResponse.json({ error: 'Empty image response' }, { status: 502 });
    }

    return new NextResponse(bytes, {
      status: 200,
      headers: {
        'Content-Type': contentType,
        'Cache-Control': 'no-store',
      },
    });
  } catch (err) {
    return NextResponse.json(
      { error: err instanceof Error ? err.message : 'Proxy fetch failed' },
      { status: 502 }
    );
  } finally {
    clearTimeout(timer);
  }
}
