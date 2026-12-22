/**
 * Measurements of Cambria Math, the font Word sets every equation in, from
 * the Windows font: numbers only, no glyph outlines. The font itself cannot
 * ship with NusaPDF, so equations are drawn with an open serif font (see
 * math.ts) placed and stretched to these measurements — an equation then
 * takes the room it takes in Word, and the lines around it break the same.
 *
 * Generated. All values in font units (MATH_UNITS per em), base 36.
 */

export const MATH_UNITS = 2048;

/**
 * "codepoint:width:height:depth:sup:sub" with trailing zeros left out.
 * Italic letters stand under their mathematical code points (U+1D44E is an
 * italic a). `sup` is how far a superscript keeps clear of a slanting
 * letter, `sub` how far a subscript tucks under it.
 */
export const MATH_GLYPHS =
  'w:cj x:g9:11x y:md:13r:-qs z:z8:11y 10:ss:16h:4c 11:1em:12d:34 12:134:12d:g 13:dh:13r:-qi 14:nm:145:ck 15:nm:145:ck 16:ob:13r:-it 17:16i:y4:1l ' +
  '18:bo:6g:7o 19:iw:gs:-ch 1a:bo:6g 1b:rw:13r:by 1c:vi:12d:g 1d:vi:12d 1e:vi:12d 1f:vi:12d:g 1g:vi:124 1h:vi:13r:g 1i:vi:12d:g 1j:vi:11x:7 1k:vi:12d:g ' +
  '1l:vi:12d:g 1m:f0:p3 1n:f0:p3:7o 1o:16m:xi:10 1p:16i:nv:-8n 1q:16m:xi:10 1r:o1:12d 1s:1ed:12d:4c 1t:zg:12d:0:-23:14 1u:ys:11x:0:1t 1v:w0:12d:g ' +
  '1w:11n:11x 1x:wq:11x:0:1t 1y:uj:11x:0:-14 1z:yr:12d:g:u 20:132:11x:0:1t 21:ig:11x:0:1t 22:hg:11x:aw:1t 23:zt:11x:0:28:28 24:uj:11x:0:-4l ' +
  '25:1ae:11x:0:1t 26:12q:11x:6:1t 27:116:12d:g 28:wb:11x:0:1t:-7o 29:116:12d:am:0:1t 2a:zc:11x:0:0:28 2b:s8:12d:g:1t 2c:xq:11x:0:-14:-5c 2d:10v:11x:g:1t ' +
  '2e:yc:11x:g:-14:-50 2f:1gf:11x:7:-14:-50 2g:wi:11x:0:28:1o 2h:wg:11x:0:-18:-46 2i:ul:11x:0:1t 2j:jx:149:cq 2k:rw:13r:by 2l:jx:149:cq 2m:vi:12d:-ir ' +
  '2n:l3:-3h:6p 2o:g7:142:-tq 2p:rs:r1:g:0:14 2q:v5:13r:g 2r:p3:r1:g:28 2s:vk:13r:g 2t:rr:r1:g 2u:h8:13w:0:6y 2v:s4:r1:cf:28:28 2w:ve:13r 2x:ft:11g ' +
  '2y:f5:11g:cb 2z:tu:13r:0:28:28 30:fg:13r 31:1bc:r0 32:vr:r0 33:u7:r1:g 34:vn:r0:by 35:v4:r1:by:0:1o 36:nj:r1:0:28 37:og:r1:g:1t 38:j9:xf:g:28:28 ' +
  '39:vf:qk:g 3a:so:qk:a:28 3b:182:qk:5:2i 3c:ri:qk:0:28:14 3d:so:qk:c6:28 3e:pv:qk:0:28 3f:m1:149:cq 3g:i0:13r:by 3h:m1:149:cq 3i:14j:l4:-bf 4g:cj ' +
  '4x:16i:11f:5o 5z:14n:vh:-u 6v:16i:tc:-37 53:g2:jx:-cv 4s:16i:ih:15 4w:ld:12d:-lr 50:g7:142:-tq 4o:g7:117:-wb jq:g7:142:-tq jr:g7:14g:-u4 k8:g7:137:-uy ' +
  'k9:g7:11g:-w2 kc:g7:11y:-vc 4v:g7:10h:-x0 6cy:ep:17k:-pv 6cz:oh:17k:-pv 6d0:yj:17k:-pv 6cm:16s:6g 6cg:te:12d:8i 6ch:te:12d:7x 6ci:p8:op:-7s ' +
  '6pu:v0:13x:g 6pz:xw:11x:g 6qm:1ce:rn:-4u 6ps:zr:zk:1 6pv:xe:zf 6pw:yd:14b:4w 6px:zq:14b:4w 6q0:zg:wq 6q1:10f:11m:4w 6q3:zg:wq 6q7:1a7:13r:by ' +
  '6q8:1a7:13r:by 6q9:14b:13r:by 6qa:16i:i4:-ef 6qb:16i:15m:1l 6qf:rh:qr:-5t 6qg:p8:p5:-7d 6qh:e2:m9:-fh 6qi:11d:1ge:2d 6ql:13z:u4:-2e 6qo:11g:vz:-q ' +
  '6qr:go:11x:5k 6qt:qe:11x:5k 6qv:xk:wt 6qw:xk:wq:3 6qx:12r:x5 6qy:12r:wq:f 6qz:xd:1dw:bp:bj 6r0:1gj:1dw:bp:bj 6r1:1zp:1dw:bp:bj 6r2:y7:1dw:bp:bj ' +
  '6r8:wm:rm:-4x 6r9:wm:rl:-4w 6rg:14j:l4:-bf 6rn:16i:qu:-82 6rp:16i:vk:-1t 6rs:15v:qj:-5t 6sg:16i:ws:15 6sh:16i:tn:-2w 6sk:16m:zk:32 6sl:16m:zk:32 ' +
  '6sq:1eo:y6:1g 6sr:1eo:y6:1g 6t6:15p:vl:-15 6t7:15p:vl:-15 6te:16i:td:-3a 6tf:16i:td:-3a 6ti:16i:yf 6tj:16i:yf 6tx:1km:145:7n 6tz:1km:145:7n 6ud:11q:zf ' +
  '6v9:g2:jn:-cv 6we:ho:10a:g 6wf:1cq:ju:-co 6wh:z6:wt:-31 6mo:1bo:rq:-4s 6mp:qn:155:g 6mq:1bo:rq:-4s 6mr:qn:155:f 6ms:1ge:rq:-4s 6og:1d9:up:-1r ' +
  '6oi:1d9:up:-1r 6ok:1mw:up:-1r 6na:1dm:rq:-4s 7vs:kg:13w:c3 7vt:kg:13w:c3 6x4:jx:13r:by 6x5:jx:13r:by 6x6:jx:13r:by 6x7:jx:13r:by 6c6:u3:13r:by ' +
  '6j3:xh:13q:g 6j7:th:13l:g 6j9:14y:11x 6jo:ya:11x 6je:17h:12d:an 6jh:16d:11x 6iq:yd:12d:g 6k5:xy:11i:p 6bn:1kw 6bm:sg 6bp:e8 6bt:9h pd:zg:12d:0:-1y:14 ' +
  'pe:ys:11x:0:1t pf:ui:122:0:28:-68 pg:xw:12d:0:-1y ph:wq:11x:0:1t pi:ul:11x:0:1t pj:132:11x:0:1t pk:116:12d:g pl:ig:11x:0:1t pm:zt:11x:0:28:28 ' +
  'pn:yg:12d:0:-1y:1o po:1ae:11x:0:1t pp:12q:11x:6:1t pq:wj:11x:0:1t pr:116:12d:g ps:12d:11x:0:1t pt:wb:11x:0:1t:-7o pv:v6:11x:0:1t pw:xq:11x:0:-14:-5c ' +
  'px:yk:12d:0:-14:-5c py:18o:11x:0:14 pz:wi:11x:0:28:1o q0:18j:11x:0:1t:-4k q1:12n:12d q2:ig:1ay q3:yk:1ay q4:wo:15b:g q5:p9:15b:g q6:uw:15b:by ' +
  'q7:g6:15b:g q8:us:15b:g q9:wo:r1:g qa:vl:13w:c0 qb:su:r5:b5 qc:tv:13u:g qd:p9:r5:g qe:mr:12d:by qf:uw:r0:by qg:v4:13h:g qh:g6:qk:g qi:tz:r5:g ' +
  'qj:rr:13r:g qk:v2:ql:b5 ql:rf:qk:9 qm:n1:13v:by qn:u7:r1:g qo:y9:qk:g qp:ua:r5:c0 qq:oj:r1:by qr:wj:qm:g qs:r7:qm:g qt:us:r5:g qu:14i:r5:c0 ' +
  'qv:rn:r1:aw qw:14x:12d:by qx:16q:r5:g r5:vr:12w:h r9:147:12x:by ra:19b:qk:g s1:u5:r1:cd s5:q0:r1:g 2khg:101:12d:0:-k 2khh:11c:11x:0:1j:-50 ' +
  '2khi:xy:12d:g:3c:-3c 2khj:13e:11x:0:1o:-3c 2khk:zj:11x:0:28:-32 2khl:yr:11x:0:28:-b4 2khm:zu:12d:h:3h:-3c 2khn:15f:11x:0:1o:-3c 2kho:lk:11x:0:1t:-3c ' +
  '2khp:lq:11x:ar:14:-3c 2khq:13q:11x:0:2z:-4k 2khr:u9:11x:0:-3a 2khs:1cf:11x:0:1e:-3c 2kht:15o:11x:0:34:-4q 2khu:12h:12d:h:1e:-50 2khv:za:11x:0:1e:-b4 ' +
  '2khw:12h:12d:am:1o:-1t 2khx:109:11x:0:1o:-z 2khy:u4:12d:h:2x:-2i 2khz:xv:11x:0:32:-7s 2ki0:137:11x:h:23:-3h 2ki1:zl:11x:g:35:-dc 2ki2:1i1:11x:d:3k:-c8 ' +
  '2ki3:10p:11x:0:2q:-2i 2ki4:ya:11x:0:2d:-9c 2ki5:xp:11x:0:2d:-1o 2ki6:vp:r1:g:1e 2ki7:uo:13q:g:1t:-1t 2ki8:q6:r0:h:2s:-1e 2ki9:wz:13q:g:1t ' +
  '2kia:s8:r1:g:32:-1o 2kib:va:13w:cf:3h:-b4 2kic:yt:r1:cf:z:-1y 2kie:i1:11g:g:1t 2kif:kg:11g:cf:z:-3c 2kig:ve:13q:g:2s 2kih:hz:13q:g:1t 2kii:1bp:r1:g:z ' +
  '2kij:wn:r1:g:z 2kik:ub:r0:h:1t:-28 2kil:vq:r1:by:19:-28 2kim:un:r1:by:1q:-14 2kin:r2:r1:0:2s:-9g 2kio:qa:r0:h:2p:-2i 2kip:mg:xf:g:u:-u 2kiq:wn:r1:g:1g ' +
  '2kir:uy:r5:h:3c:-3c 2kis:161:qk:g:3h:-3m 2kit:ua:r1:g:34:-k 2kiu:vu:r0:c4:2s:-50 2kiv:ri:qk:0:2s:-1e 6j2:vk:13q:g:z 2l0i:101:12d:0:-k ' +
  '2l0j:11c:11x:0:1j:-5c 2l0k:yl:11x:0:3h:-c4 2l0l:yv:12d:0:-z 2l0m:zj:11x:0:28:-32 2l0n:xp:11x:0:2d:-1o 2l0o:15f:11x:0:1o:-3c 2l0p:12p:12d:h:1i:-50 ' +
  '2l0q:lk:11x:0:1t:-3c 2l0r:13q:11x:0:2z:-4k 2l0s:zl:12e:-1:-f 2l0t:1cf:11x:0:1e:-3c 2l0u:15o:11x:0:34:-3c 2l0v:ya:11x:0:1o:-3h 2l0w:12h:12d:h:1e:-50 ' +
  '2l0x:14q:11x:0:1g:-3c 2l0y:za:11x:0:1e:-b4 2l0z:12p:12d:h:1e:-50 2l10:yj:11x:0:1v:-2c 2l11:xv:11x:0:32:-7s 2l12:zg:12d:0:-d:-ak 2l13:15l:11x:0:1q:-5w ' +
  '2l14:10p:11x:0:2q:-2i 2l15:17d:11x:0:2u:-8s 2l16:12m:12d:0:1j:-w 2l17:yv:12c:1:-i:-as 2l18:y4:r0:g:2u 2l19:yh:13r:by:1q:-5k 2l1a:tw:r0:b5:3c:-5g ' +
  '2l1b:ul:13w:g:3c:-1o 2l1c:pw:r1:g:37:-10 2l1d:r0:12e:bq:28:-38 2l1e:tu:r0:c0:1o 2l1f:w0:12y:g:2s:-3c 2l1g:es:qk:g:z 2l1h:us:r1:g:2n 2l1i:tg:13r:g:-u ' +
  '2l1j:v7:qk:b5:1j 2l1k:sy:r0:9:2s:-2c 2l1l:rf:13q:bq:2s:-1w 2l1m:ub:r0:h:1t:-28 2l1n:xq:qk:g:36 2l1o:w4:r0:c0:19:-28 2l1p:ol:r0:br:3c ' +
  '2l1q:xa:qk:g:3c:-3w 2l1r:q3:qk:g:36 2l1s:ss:r0:g:2d:-2c 2l1t:12j:r3:c0:1s:-28 2l1u:x2:r0:aw:2d:-14 2l1v:141:12y:by:28:-28 2l1w:15a:r1:g:19:-28 ' +
  '2l1x:vn:13x:g:2k:-3c 2l1y:qh:r1:g:3h 2l1z:xd:12w:g:2d:-3c 2l20:wt:r0:g:32 2l21:12v:12y:by:2c:-28 2l22:uh:r0:c6:1t 2l23:19g:qk:g:37:-58';

/** "width:height:depth" of each size a stretching glyph comes in, smallest first. */
export const MATH_SIZES: Record<string, string> = {
  '(': 'nm:145:ck pk:1em:i4 rw:1r7:un s4:20g:13y wn:2gt:1k9 yo:2sb:1vt 12s:3e0:2hg 15q:3vl:2z3',
  '[': 'jx:149:cq k9:1em:i4 ks:1qy:ue lk:20u:14c lu:2g2:1jj mp:2sm:1w4 n8:3ck:2g3 nz:3tu:2xc',
  '{': 'm1:149:cq m1:1eg:hy o4:1qv:ud m1:20y:14g sc:2g8:1jq mk:2sr:1w8 xu:3d2:2gk 10q:3uh:2xz',
  '|': 'i0:13r:by i0:1em:i4 i9:1qx:uf id:20u:14c iq:2g1:1jj iv:2sm:1w4 jd:3ck:2g3 jp:3tu:2xd',
  '⌊': 'jx:13r:by k9:1em:i4 ks:1qx:uf lk:20u:14c lu:2g1:1jj nz:2sm:1w4 n8:3ck:2g2 nz:3tu:2xc',
  '⟨': 'kg:13w:c3 kg:1ea:hs kg:1z8:12p lx:2qv:1ue nw:3ry:2vh',
  '√': '11d:1ge:2d 169:1it:fu 16p:29h:19f 17i:35f:249 17o:41d:307 16m:4xb:3w5',
  '∑': '14b:13r:by 1sj:1cc:fv 23f:1yk:122 3ae:2qc:1tu 4kx:3rk:2v1',
  '∏': '1a7:13r:by 1lg:1cc:fu 2du:1yk:122 3e9:2qc:1tu 4m2:3rk:2v2',
  '∫': 'xd:1dw:bp xt:1in:m9 19w:25a:193 1mu:2z5:23p 226:42y:37t',
  '‖': 'u3:13r:by u3:1em:i4 10h:1qx:uf va:20u:14c y4:2g1:1jj ww:2sm:1w4 zy:3ck:2g3 11q:3tu:2xd',
};
