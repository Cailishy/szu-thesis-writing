/**
 * Native PowerPoint OOXML "Float In / Ascend" (上浮) animation builder.
 *
 * Emits standard <p:timing> XML recognized natively by PowerPoint as:
 *   EffectType = 39 (msoAnimEffectAscend / presetID="42" presetClass="entr")
 *
 * Usage inside a SlideBuilder:
 *   const { buildFloatInTimingXml } = require('./pptx_anim_helper');
 *   // Record steps: { mode: 'auto' | 'click' | 'after', delay: 0, ids: [104, 105] }
 *   const timingXml = buildFloatInTimingXml(this.animSteps, { dur: 500, offsetY: '.06' });
 */

function buildFloatInTimingXml(animSteps, opts = {}) {
  if (!animSteps || animSteps.length === 0) return '';

  const dur = opts.dur || 500;
  const offsetY = opts.offsetY || '.06';
  let cTnId = 3;
  const nextCtn = () => cTnId++;
  const allSpids = [];

  const makeFloatPar = (spid, nodeType, delay) => {
    const idMain = nextCtn();
    const idSet = nextCtn();
    const idFade = nextCtn();
    const idMove = nextCtn();
    return `
        <p:par>
          <p:cTn id="${idMain}" presetID="42" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="${nodeType}">
            <p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>
            <p:childTnLst>
              <p:set>
                <p:cBhvr>
                  <p:cTn id="${idSet}" dur="1" fill="hold">
                    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                  </p:cTn>
                  <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
                  <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                </p:cBhvr>
                <p:to><p:strVal val="visible"/></p:to>
              </p:set>
              <p:animEffect transition="in" filter="fade">
                <p:cBhvr>
                  <p:cTn id="${idFade}" dur="${dur}"/>
                  <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
                </p:cBhvr>
              </p:animEffect>
              <p:anim calcmode="lin" valueType="num">
                <p:cBhvr additive="base">
                  <p:cTn id="${idMove}" dur="${dur}" decel="100000"/>
                  <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
                  <p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst>
                </p:cBhvr>
                <p:tavLst>
                  <p:tav tm="0"><p:val><p:strVal val="#ppt_y+${offsetY}"/></p:val></p:tav>
                  <p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav>
                </p:tavLst>
              </p:anim>
            </p:childTnLst>
          </p:cTn>
        </p:par>`;
  };

  // Group steps into outer <p:par> buckets:
  // Leading 'auto'/'after' steps start automatically (delay="0") so slides never open blank;
  // each 'click' step starts a new click-triggered bucket (delay="indefinite").
  const buckets = [];
  for (const st of animSteps) {
    if (!st.ids || st.ids.length === 0) continue;
    if (st.mode === 'click' || buckets.length === 0) {
      buckets.push({ isClick: st.mode === 'click', steps: [st] });
    } else {
      buckets[buckets.length - 1].steps.push(st);
    }
  }
  if (buckets.length === 0) return '';

  const bucketXml = buckets.map((bucket) => {
    const outerId = nextCtn();
    const outerDelay = bucket.isClick ? 'indefinite' : '0';
    const innerPars = bucket.steps.map((st, si) => {
      const innerId = nextCtn();
      const innerDelay = st.delay || 0;
      const firstNodeType = (bucket.isClick && si === 0)
        ? 'clickEffect'
        : (st.mode === 'after' ? 'afterEffect' : 'withEffect');
      const itemsXml = st.ids.map((spid, idx) => {
        allSpids.push(spid);
        return makeFloatPar(spid, idx === 0 ? firstNodeType : 'withEffect', 0);
      }).join('');
      return `
          <p:par>
            <p:cTn id="${innerId}" fill="hold">
              <p:stCondLst><p:cond delay="${innerDelay}"/></p:stCondLst>
              <p:childTnLst>${itemsXml}</p:childTnLst>
            </p:cTn>
          </p:par>`;
    }).join('');
    return `
        <p:par>
          <p:cTn id="${outerId}" fill="hold">
            <p:stCondLst><p:cond delay="${outerDelay}"/></p:stCondLst>
            <p:childTnLst>${innerPars}</p:childTnLst>
          </p:cTn>
        </p:par>`;
  }).join('');

  const bldLstXml = allSpids.map((spid) => `<p:bldP spid="${spid}" grpId="0"/>`).join('');

  return `
  <p:timing>
    <p:tnLst>
      <p:par>
        <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
          <p:childTnLst>
            <p:seq concurrent="1" nextAc="seek">
              <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                <p:childTnLst>${bucketXml}</p:childTnLst>
              </p:cTn>
              <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
              <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
            </p:seq>
          </p:childTnLst>
        </p:cTn>
      </p:par>
    </p:tnLst>
    <p:bldLst>${bldLstXml}</p:bldLst>
  </p:timing>`;
}

module.exports = { buildFloatInTimingXml };
