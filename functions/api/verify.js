export async function onRequestPost(context) {
  const corsHeaders = {
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Methods': 'POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type',
    'Content-Type': 'application/json'
  };

  try {
    const body = await context.request.json().catch(() => ({}));
    const licenseKey = String(body.license_key || '').trim();
    const productId = (context.env && context.env.GUMROAD_PRODUCT_ID) || 'I-urbHNGOs_d1gazEoC4sw==';

    if (!licenseKey || licenseKey.length < 8) {
      return new Response(JSON.stringify({ valid: false, message: 'Invalid license key format.' }), {
        status: 400, headers: corsHeaders
      });
    }

    const form = new URLSearchParams();
    form.set('product_id', productId);
    form.set('license_key', licenseKey);
    form.set('increment_uses_count', 'true');

    const gmResp = await fetch('https://api.gumroad.com/v2/licenses/verify', {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: form.toString()
    });
    const data = await gmResp.json().catch(() => ({}));

    if (gmResp.ok && data && data.success) {
      const p = data.purchase || {};
      if (p.refunded || p.chargebacked || p.disputed) {
        return new Response(JSON.stringify({ valid: false, message: 'License was refunded or disputed.' }), {
          status: 403, headers: corsHeaders
        });
      }
      return new Response(JSON.stringify({ valid: true, success: true, message: 'DiffSheet Pro Lifetime unlocked!' }), {
        status: 200, headers: corsHeaders
      });
    }
    return new Response(
      JSON.stringify({ valid: false, message: (data && data.message) || 'License key not found for DiffSheet Pro.' }),
      { status: 400, headers: corsHeaders }
    );
  } catch (err) {
    return new Response(JSON.stringify({ valid: false, message: 'Verification service temporarily unavailable.' }), {
      status: 500, headers: corsHeaders
    });
  }
}

export async function onRequestOptions() {
  return new Response(null, {
    status: 204,
    headers: {
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Allow-Methods': 'POST, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type'
    }
  });
}
