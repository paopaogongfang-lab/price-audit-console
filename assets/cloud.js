/* ============================================================
 * 云服务封装：提交记录 / 汇总查询 / 登录
 * 依赖 vendor/cloud-sdk.global.js
 * ============================================================ */

var PUBLIC_CONFIG = {
  /* 本演示版未接入云服务。
   * 如需启用「提交到汇总台账 / 登录查看汇总」，请填入自己的服务地址与 publishable key。
   * 公开仓库中切勿写入真实凭据——汇总表的写入权限会被任何访客继承。 */
  endpoint: '',
  oauthRelayBaseUrl: '',
  publishableKey: ''
};

var Cloud = (function () {
  var client = null;
  var session = null;
  var listeners = [];
  var TABLE = 'audit_submissions';

  var isSecureHost = /^https?:$/.test(location.protocol);

  function init() {
    if (client) return client;
    if (!PUBLIC_CONFIG.endpoint || !PUBLIC_CONFIG.publishableKey) return null;
    if (typeof WorkBuddyCloud === 'undefined' || !WorkBuddyCloud.createWorkBuddyCloud) return null;
    try {
      client = WorkBuddyCloud.createWorkBuddyCloud({
        endpoint: PUBLIC_CONFIG.endpoint,
        oauthRelayBaseUrl: PUBLIC_CONFIG.oauthRelayBaseUrl,
        publishableKey: PUBLIC_CONFIG.publishableKey
      });
    } catch (e) {
      console.warn('cloud init failed', e && e.message);
      client = null;
    }
    return client;
  }

  function emit() {
    listeners.forEach(function (fn) { try { fn(session); } catch (e) {} });
  }

  function onChange(fn) { listeners.push(fn); }

  async function restore() {
    if (!init()) return null;
    try {
      var r = await client.auth.getSession();
      session = (r && r.data) || null;
    } catch (e) { session = null; }
    emit();
    return session;
  }

  /* 处理 OAuth 回调：必须在任何路由判断之前调用 */
  async function handleCallback() {
    if (!init()) return { handled: false };
    var url = new URL(location.href);
    if (!url.searchParams.has('code') && !url.searchParams.has('error')) return { handled: false };

    var provider = url.searchParams.get('provider');
    if (provider !== 'workbuddy' && provider !== 'wechat') {
      return { handled: true, error: '授权回调缺少有效的登录方式，请重新登录。' };
    }
    var fn = provider === 'workbuddy' ? client.auth.handleWorkBuddyCallback : client.auth.handleWechatWebCallback;
    if (typeof fn !== 'function') return { handled: true, error: '暂时无法使用此方式登录，请联系经营部。' };

    try {
      var r = await fn.call(client.auth);
      if (r.error) return { handled: true, error: r.error.message };
      if (r.data) {
        session = r.data;
        for (var k of ['code', 'state', 'provider']) url.searchParams.delete(k);
        history.replaceState(null, '', url.pathname + url.search + url.hash);
        emit();
        return { handled: true, session: session };
      }
      return { handled: true };
    } catch (e) {
      return { handled: true, error: e.message || '登录失败' };
    }
  }

  async function signIn() {
    if (!init()) throw new Error('云服务未加载完成，请刷新页面重试。');
    var back = new URL(location.href);
    back.pathname = '/';
    ['code', 'state', 'provider'].forEach(function (k) { back.searchParams.delete(k); });
    var r = await client.auth.signInWithOAuth({ provider: 'workbuddy', redirectTo: back.toString() });
    if (r.error) throw new Error(r.error.message);
    location.assign(r.data.url);
  }

  async function signOut() {
    if (!client) return;
    await client.auth.signOut();
    session = null;
    emit();
  }

  function currentUser() {
    return session && session.user ? session.user : null;
  }

  /* 提交一条审核记录（匿名可写） */
  async function submit(payload) {
    if (!init()) throw new Error('本演示版未接入云端汇总');
    var row = {
      batch: payload.batch || null,
      division: payload.division || '未填写',
      project: payload.project || null,
      submitter: payload.submitter || null,
      contact: payload.contact || null,
      file_name: payload.fileName || null,
      sheet_name: (payload.sheetNames || []).join(' / ') || null,
      row_count: payload.rowCount || 0,
      amount_total: Math.round(payload.amountTotal || 0),
      score: payload.score || 0,
      verdict: payload.verdict || null,
      blocker_cnt: payload.stats ? payload.stats.blocker : 0,
      major_cnt: payload.stats ? payload.stats.major : 0,
      warn_cnt: payload.stats ? payload.stats.warn : 0,
      info_cnt: payload.stats ? payload.stats.info : 0,
      issue_groups: payload.issueGroups || [],
      issues: payload.issues || [],
      col_map: payload.colMap || {},
      summary: payload.summary || {}
    };
    /* 不加 .select()：匿名角色没有 SELECT 权限，加 RETURNING 会整条被拒 */
    var r = await client.database.from(TABLE).insert(row);
    if (r.error) throw new Error(r.error.message || '提交失败');
    return true;
  }

  /* 汇总列表（需登录；未登录会因 RLS 返回空数组） */
  async function list(limit) {
    if (!init()) throw new Error('本演示版未接入云端汇总');
    var r = await client.database
      .from(TABLE)
      .select('id,batch,division,project,submitter,file_name,sheet_name,row_count,amount_total,score,verdict,blocker_cnt,major_cnt,warn_cnt,info_cnt,created_at')
      .order('created_at', { ascending: false })
      .limit(limit || 500);
    if (r.error) throw new Error(r.error.message);
    return r.data || [];
  }

  async function detail(id) {
    if (!init()) throw new Error('本演示版未接入云端汇总');
    var r = await client.database.from(TABLE).select('*').eq('id', id).maybeSingle();
    if (r.error) throw new Error(r.error.message);
    return r.data;
  }

  return {
    init: init,
    restore: restore,
    handleCallback: handleCallback,
    signIn: signIn,
    signOut: signOut,
    currentUser: currentUser,
    onChange: onChange,
    submit: submit,
    list: list,
    detail: detail,
    isSecureHost: isSecureHost
  };
})();
