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
 * "codepoint:width:height:depth:slant" with trailing zeros left out, then
 * after a ; the same for the glyph the font has for scripts, and after
 * another for scripts of scripts (left out when it is the same glyph).
 * Italic letters stand under their mathematical code points (U+1D44E is an
 * italic a). `slant` is how far a letter leans past its own width.
 */
export const MATH_GLYPHS =
  'w:cj x:g9:11x y:md:13r:-qs z:z8:11y 10:ss:16h:4c 11:1em:12d:34 12:134:12d:g 13:dh:13r:-qi 14:nm:145:ck 15:nm:145:ck 16:ob:13r:-it ' +
  '17:16i:y4:1l;15e:x0:h;16i:xk:11 18:bo:6g:7o 19:iw:gs:-ch 1a:bo:6g 1b:rw:13r:by 1c:vi:12d:g;wx:zz:l;xu:ye:n 1d:vi:12d;wx:zs;xu:y5 1e:vi:12d;wx:zz;xu:ye ' +
  '1f:vi:12d:g;wx:zz:h;xu:ye:j 1g:vi:124;wx:zl;xu:xy 1h:vi:13r:g;wx:11b:l;xu:zn:n 1i:vi:12d:g;wx:zz:l;xu:ye:n 1j:vi:11x:7;wx:zg:5;xu:xr:6 ' +
  '1k:vi:12d:g;wx:zz:n;xu:ye:r 1l:vi:12d:g;vd:zz:i;xu:yg:m 1m:f0:p3 1n:f0:p3:7o 1o:16m:xi:10;15x:xm:v;15x:z3:28 1p:16i:nv:-8n;15e:of:-83;16i:oz:-7j ' +
  '1q:16m:xi:10;15x:xm:v;15x:z3:28 1r:o1:12d 1s:1ed:12d:4c 1t:zg:12d;13r:12d;171:12f 1u:ys:11x;12s:11x;15s:11x 1v:w0:12d:g;zt:12h:n;12p:12n:q ' +
  '1w:11n:11x;15u:11x;18w:11x 1x:wq:11x;10f:11x;135:11x 1y:uj:11x;xo:11x;zx:11x 1z:yr:12d:g;12z:12h:n;162:12n:q 20:132:11x;177:11x;1a8:11x ' +
  '21:ig:11x;kq:11x;mk:11x 22:hg:11x:aw;k4:11x:at;m7:11x:at 23:zt:11x;13x:11x;16z:11x 24:uj:11x;xs:11x;107:11x 25:1ae:11x;1f5:11x;1in:11x ' +
  '26:12q:11x:6;16z:11x:6;1a1:11x:7 27:116:12d:g;15i:12h:n;18p:12n:q 28:wb:11x;105:11x;12z:11x 29:116:12d:am;15i:12h:aj;18p:12n:ah 2a:zc:11x;137:11x;15z:11x ' +
  '2b:s8:12d:g;vw:12h:n;yq:12n:q 2c:xq:11x;10y:11x;137:11x 2d:10v:11x:g;15c:11x:n;18o:11x:q 2e:yc:11x:g;12m:11x:i;15r:11x:l 2f:1gf:11x:7;1m8:11x:e;1qh:11x:i ' +
  '2g:wi:11x;10m:11x;13n:11x 2h:wg:11x;10h:11x;13k:11x 2i:ul:11x;y2:11x;10k:11x 2j:jx:149:cq 2k:rw:13r:by 2l:jx:149:cq 2m:vi:12d:-ir 2n:l3:-3h:6p 2o:g7:142:-tq ' +
  '2p:rs:r1:g;vf:sd:i;y8:t8:l 2q:v5:13r:g;z4:14b:i;127:14r:l 2r:p3:r1:g;si:sd:i;v5:t8:l 2s:vk:13r:g;zl:14f:i;12k:14w:l 2t:rr:r1:g;vf:sd:i;y6:t8:l ' +
  '2u:h8:13w;k4:14q;me:159 2v:s4:r1:cf;vs:sd:ce;yl:t8:ce 2w:ve:13r;zd:14f;12c:14w 2x:ft:11g;ig:13a;ki:14i 2y:f5:11g:cb;hr:13a:c8;jv:14i:c9 ' +
  '2z:tu:13r;xg:14f;105:14w 30:fg:13r;i1:14f;k4:14w 31:1bc:r0;1gp:sd;1kn:t8 32:vr:r0;zr:sd;12s:t8 33:u7:r1:g;y2:sd:i;110:t8:l 34:vn:r0:by;zn:sd:bw;12n:t8:bt ' +
  '35:v4:r1:by;z4:sd:bw;127:t8:bt 36:nj:r1;qu:sd;td:t8 37:og:r1:g;rt:sd:i;ue:t8:l 38:j9:xf:g;m9:yu:i;om:zv:l 39:vf:qk:g;zf:rs:i;12f:sm:l ' +
  '3a:so:qk:a;wr:rs:a;zv:sm:a 3b:182:qk:5;1dh:rs:4;1hk:sm:5 3c:ri:qk;v5:rs;xx:sm 3d:so:qk:c6;wr:rs:c6;zv:sm:c6 3e:pv:qk;td:rs;w1:sm 3f:m1:149:cq 3g:i0:13r:by ' +
  '3h:m1:149:cq 3i:14j:l4:-bf 4g:cj 4x:16i:11f:5o 5z:14n:vh:-u 6v:16i:tc:-37 53:g2:jx:-cv 4s:16i:ih:15 4w:ld:12d:-lr 50:g7:142:-tq 4o:g7:117:-wb jq:g7:142:-tq ' +
  'jr:g7:14g:-u4 k8:g7:137:-uy k9:g7:11g:-w2 kc:g7:11y:-vc 4v:g7:10h:-x0 6cy:ep:17k:-pv;ka:tg:-51;o9:yb:-51 6cz:oh:17k:-pv;x1:tg:-51;13a:yb:-51 ' +
  '6d0:yj:17k:-pv;19p:tg:-51;1ib:yb:-51 6cm:16s:6g 6cg:te:12d:8i;x8:12o:8e;103:12x:8e 6ch:te:12d:7x 6ci:p8:op:-7s 6pu:v0:13x:g;yn:14n:g;yn:159:g 6pz:xw:11x:g ' +
  '6qm:1ce:rn:-4u;1gk:s2:-4k;1lw:ui:-23 6ps:zr:zk:1 6pv:xe:zf 6pw:yd:14b:4w 6px:zq:14b:4w 6q0:zg:wq 6q1:10f:11m:4w 6q3:zg:wq 6q7:1a7:13r:by 6q8:1a7:13r:by ' +
  '6q9:14b:13r:by 6qa:16i:i4:-ef;15e:ie:-e5;16i:io:-dv 6qb:16i:15m:1l 6qf:rh:qr:-5t 6qg:p8:p5:-7d 6qh:e2:m9:-fh 6qi:11d:1ge:2d 6ql:13z:u4:-2e 6qo:11g:vz:-q ' +
  '6qr:go:11x:5k 6qt:qe:11x:5k 6qv:xk:wt 6qw:xk:wq:3 6qx:12r:x5 6qy:12r:wq:f 6qz:xd:1dw:bp:bj 6r0:1gj:1dw:bp:bj 6r1:1zp:1dw:bp:bj 6r2:y7:1dw:bp:bj 6r8:wm:rm:-4x ' +
  '6r9:wm:rl:-4w 6rg:14j:l4:-bf 6rn:16i:qu:-82 6rp:16i:vk:-1t 6rs:15v:qj:-5t 6sg:16i:ws:15;15e:vv:-p;16i:w1:-k 6sh:16i:tn:-2w 6sk:16m:zk:32;zj:x3:-a;12i:xt ' +
  '6sl:16m:zk:32;zj:x3:-a;12i:xt 6sq:1eo:y6:1g 6sr:1eo:y6:1g 6t6:15p:vl:-15 6t7:15p:vl:-15 6te:16i:td:-3a 6tf:16i:td:-3a 6ti:16i:yf 6tj:16i:yf 6tx:1km:145:7n ' +
  '6tz:1km:145:7n 6ud:11q:zf;144:zs;17e:100 6v9:g2:jn:-cv 6we:ho:10a:g 6wf:1cq:ju:-co 6wh:z6:wt:-31 6mo:1bo:rq:-4s 6mp:qn:155:g 6mq:1bo:rq:-4s 6mr:qn:155:f ' +
  '6ms:1ge:rq:-4s 6og:1d9:up:-1r 6oi:1d9:up:-1r 6ok:1mw:up:-1r 6na:1dm:rq:-4s 7vs:kg:13w:c3 7vt:kg:13w:c3 6x4:jx:13r:by 6x5:jx:13r:by 6x6:jx:13r:by ' +
  '6x7:jx:13r:by 6c6:u3:13r:by 6j3:xh:13q:g 6j7:th:13l:g 6j9:14y:11x 6jo:ya:11x 6je:17h:12d:an 6jh:16d:11x 6iq:yd:12d:g 6k5:xy:11i:p 6bn:1kw 6bm:sg 6bp:e8 ' +
  '6bt:9h pd:zg:12d;13r:12d;171:12f pe:ys:11x;12s:11x;15s:11x pf:ui:122;xk:11x;zs:11x pg:xw:12d;124:12o;159:12x ph:wq:11x;10f:11x;135:11x ' +
  'pi:ul:11x;y2:11x;10k:11x pj:132:11x;177:11x;1a8:11x pk:116:12d:g;15i:12h:n;18p:12n:q pl:ig:11x;kq:11x;mk:11x pm:zt:11x;13x:11x;16z:11x ' +
  'pn:yg:12d;12s:12d;161:12h:2 po:1ae:11x;1f5:11x;1in:11x pp:12q:11x:6;16z:11x:6;1a1:11x:7 pq:wj:11x;107:11x;12v:11x pr:116:12d:g;15i:12h:n;18p:12n:q ' +
  'ps:12d:11x;16e:11x;19e:11x pt:wb:11x;105:11x;12z:11x pv:v6:11x;yr:11x;11d:11x pw:xq:11x;10y:11x;137:11x px:yk:12d;12e:12h;159:12n ' +
  'py:18o:11x;1d2:11x;1g5:11z:-2 pz:wi:11x;10m:11x;13n:11x q0:18j:11x;1dn:11x;1hf:11x q1:12n:12d;177:12h;1ao:12n q2:ig:1ay q3:yk:1ay q4:wo:15b:g q5:p9:15b:g ' +
  'q6:uw:15b:by q7:g6:15b:g q8:us:15b:g q9:wo:r1:g;11a:rs:i;14x:t8:l qa:vl:13w:c0;zp:14q:bw;12r:159:bt qb:su:r5:b5;xi:sd:bk;117:t8:bt ' +
  'qc:tv:13u:g;xo:14n:i;10i:157:l qd:p9:r5:g;so:sf:i;v9:t8:l qe:mr:12d:by;px:13m:c0;sc:14h:c1 qf:uw:r0:by;zd:sd:bw;12s:t8:bt qg:v4:13h:g;yz:14d:i;11z:159:l ' +
  'qh:g6:qk:g;jn:rs:i;mk:sm:l qi:tz:r5:g;yf:sf:i;11u:t8:l qj:rr:13r:g;wl:14n:i;10d:159:l qk:v2:ql:b5;zf:rs:bm;12r:sm:bt ql:rf:qk:9;v1:rs:8;xq:sm:8 ' +
  'qm:n1:13v:by;qn:15n:c0;tg:16r:c1 qn:u7:r1:g;y2:sd:i;110:t8:l qo:y9:qk:g;12g:rs:i;15j:sm:l qp:ua:r5:c0;y2:sf:bw;10x:t8:bt qq:oj:r1:by;rv:sd:c0;ud:t8:c1 ' +
  'qr:wj:qm:g;10w:rs:i;147:sm:l qs:r7:qm:g;ts:rs:i;vi:sm:l qt:us:r5:g;yn:sf:i;11k:t8:l qu:14i:r5:c0;18v:sf:bw;1c3:tb:bt qv:rn:r1:aw;vl:sd:bq;yo:t8:cb ' +
  'qw:14x:12d:by;19m:13m:bw;1d5:14h:bt qx:16q:r5:g;1ay:sh:i;1dy:td:l r5:vr:12w:h;wk:12w:h;xg:14h:h r9:147:12x:by;16k:12x:by;17e:12x:by ' +
  'ra:19b:qk:g;1ah:qz:g;1b5:sk:g s1:u5:r1:cd;u5:rn:cs;v5:t8:cs s5:q0:r1:g;re:rn:g;re:t8:g 2khg:101:12d:0:k;11o:10i:0:k;167:12k ' +
  '2khh:11c:11x:0:1j;12l:101:0:1j;16x:11x 2khi:xy:12d:g:2i;yi:10k:m:2i;11s:12n:q 2khj:13e:11x:0:1o;14q:101:0:1e;199:11x 2khk:zj:11x:0:28;10d:101:0:28;13z:11x ' +
  '2khl:yr:11x:0:28;zm:101:0:1y;13c:11x 2khm:zu:12d:h:2i;117:10k:m:2i;15f:12n:q 2khn:15f:11x:0:1o;16r:101:0:1j;1bg:11x 2kho:lk:11x:0:1t;m8:101:0:1t;om:11x ' +
  '2khp:lq:11x:ar:14;rf:101:a4:19;uv:11x:al 2khq:13q:11x:0:1q;14z:101:0:1q;19h:11x 2khr:u9:11x:0:16;v4:101:0:1j;yi:11x 2khs:1cf:11x:0:1e;1e2:101:0:1e;1jk:11x ' +
  '2kht:15o:11x:0:1e;170:101:0:1c;1bt:11x 2khu:12h:12d:h:1e;13p:10k:m:1e;184:12n:q 2khv:za:11x:0:1e;10s:101:0:1c;154:11x ' +
  '2khw:12h:12d:am:1o;13p:10k:a6:1j;184:12n:aq 2khx:109:11x:0:1o;11e:101:0:1q;15j:11x 2khy:u4:12d:h:14;vg:10k:m:14;za:12n:q 2khz:xv:11x:0:19;yy:101:0:1q;12s:11x ' +
  '2ki0:137:11x:h:14;155:101:m:1g;1ac:11x:q 2ki1:zl:11x:g:1t;113:101:j:1q;15e:11x:n 2ki2:1i1:11x:d:28;1js:101:f:14;1pz:11x:l ' +
  '2ki3:10p:11x:0:1e;135:101:0:19;18j:11x 2ki4:ya:11x:0:1e;zj:101:0:19;13m:11x 2ki5:xp:11x:0:1e;z7:101:0:19;13f:11x 2ki6:vp:r1:g:1e;zj:sd:i:1e;12f:t8:l ' +
  '2ki7:uo:13q:g:19;y2:11x:i:1j;10l:142:l 2ki8:q6:r0:h:1t;sq:sd:i:1t;uj:t8:l 2ki9:wz:13q:g:1t;10d:11x:i:1t;12r:142:l 2kia:s8:r1:g:19;uv:sd:i:1q;wn:t8:l ' +
  '2kib:va:13w:cf:1o;y5:12u:b2:1j;105:14f:c1 2kic:yt:r1:cf:z;11k:sd:b6:z;13d:t8:c9 2kie:i1:11g:g:1t;jy:13a:i:1y;ld:14i:l 2kif:kg:11g:cf:z;qp:13a:b3:1y;ru:14i:c1 ' +
  '2kig:ve:13q:g:1o;yf:11x:i:1o;10k:142:l 2kih:hz:13q:g:1t;k2:11x:i:1y;lm:142:l 2kii:1bp:r1:g:z;1h7:sd:i:z;1la:t8:l 2kij:wn:r1:g:z;10y:sd:i:z;147:t8:l ' +
  '2kik:ub:r0:h:19;xi:sd:i:19;zu:t8:l 2kil:vq:r1:by:p;zt:sd:as:p;12u:t8:bt 2kim:un:r1:by:1q;y2:sd:as:1q;10l:t8:bt 2kin:r2:r1:0:19;u4:sd:0:1t;wb:t8 ' +
  '2kio:qa:r0:h:16;rj:sd:i:16;s6:t8:l 2kip:mg:xf:g:1e;p2:yu:i:1j;qw:zv:l 2kiq:wn:r1:g:1g;10y:sd:i:z;147:t8:l 2kir:uy:r5:h:1o;w6:sd:h:1g;wp:t8:h ' +
  '2kis:161:qk:g:1o;1ak:rs:g:1g;1ds:sm:g 2kit:ua:r1:g:1q;xm:sd:i:1j;102:t8:l 2kiu:vu:r0:c4:z;101:sd:ay:1e;135:t8:c1 2kiv:ri:qk:0:z;u4:rs:0:19;vy:sm ' +
  '6j2:vk:13q:g:z;zd:11x:i:1g;124:142:l 2l0i:101:12d:0:k;13n:10i:0:k;167:12k 2l0j:11c:11x:0:1j;14m:101:0:1j;16x:11x 2l0k:yl:11x:0:1o;zf:101:0:1o;132:11x ' +
  '2l0l:yv:12d:0:k;zx:10k:0:k;13u:12m 2l0m:zj:11x:0:28;12a:101:0:1g;13z:11x 2l0n:xp:11x:0:1e;112:101:0:19;13f:11x 2l0o:15f:11x:0:1o;190:101:0:1j;1bg:11x ' +
  '2l0p:12p:12d:h:1e;11t:yq:l:1e;184:12n:q 2l0q:lk:11x:0:1t;ne:101:0:1c;om:11x 2l0r:13q:11x:0:1q;175:101:0:1g;19h:11x 2l0s:zl:12e:-1:14;113:10k:0:14;15e:12k ' +
  '2l0t:1cf:11x:0:1e;1gp:101:0:1e;1jk:11x 2l0u:15o:11x:0:1e;19a:101:0:1c;1bt:11x 2l0v:ya:11x:0:1o;10n:101:0:1j;15p:11x 2l0w:12h:12d:h:1e;15s:10k:m:1e;184:12n:q ' +
  '2l0x:14q:11x:0:1g;16f:101:0:1g;1bg:11x 2l0y:za:11x:0:1e;12q:101:0:14;154:11x 2l0z:12p:12d:h:1e;13t:10k:m:1e;184:12n:q 2l10:yj:11x:0:1q;zf:101:0:1q;132:11x ' +
  '2l11:xv:11x:0:19;10s:101:0:14;12s:11x 2l12:zg:12d:0:1g;11e:10k:0:1g;169:12n 2l13:15l:11x:0:1q;181:101:0:1g;1dv:11x 2l14:10p:11x:0:1e;135:101:0:19;18j:11x ' +
  '2l15:17d:11x:0:1q;19y:101:0:1o;1g3:11x 2l16:12m:12d:0:1j;151:10k:0:1j;1ao:12n 2l17:yv:12c:1:1q;zo:101:j:1q;13c:11x:p 2l18:y4:r0:g:1q;11v:sd:i:1q;14k:t8:l ' +
  '2l19:yh:13r:by:1q;131:14n:bw:1q;16h:159:bt 2l1a:tw:r0:b5:1j;xq:sd:b1:1j;10n:t8:az 2l1b:ul:13w:g:28;xy:14q:i:28;10c:159:l 2l1c:pw:r1:g:1t;so:sd:i:1t;uq:t8:l ' +
  '2l1d:r0:12e:bq:28;u4:13m:bu:2i;wd:14h:bz 2l1e:tu:r0:c0:1o;y9:sd:bw:1q;11q:t8:bt 2l1f:w0:12y:g:1o;101:14d:i:1o;134:159:l 2l1g:es:qk:g:z;i3:rs:i:z;ku:sm:l ' +
  '2l1h:us:r1:g:1j;y2:sd:i:1j;10g:t8:l 2l1i:tg:13r:g:z;x4:14n:i:z;zs:159:l 2l1j:v7:qk:b5:1j;10s:rs:b3:1j;157:sm:b4 2l1k:sy:r0:9:1o;wp:sd:g:1o;zk:t8:l ' +
  '2l1l:rf:13q:bq:28;ut:15h:bu:2i;xa:16j:bz 2l1m:ub:r0:h:19;xi:sd:i:19;zu:t8:l 2l1n:xq:qk:g:18;11k:rs:i:18;14h:sm:l 2l1o:w4:r0:c0:p;10m:sd:bw:z;142:t8:bt ' +
  '2l1p:ol:r0:br:1j;rl:sd:bw:1j;tt:t8:bz 2l1q:xa:qk:g:1e;112:rs:i:1t;13u:sm:l 2l1r:q3:qk:g:18;su:rs:i:18;uv:sm:l 2l1s:ss:r0:g:z;wr:sd:i:z;zs:t8:l ' +
  '2l1t:12j:r3:c0:18;16x:sd:bw:18;1a8:t8:bt 2l1u:x2:r0:aw:k;120:sd:bu:z;15r:t8:ce 2l1v:141:12y:by:u;192:13v:bw:u;1cr:14h:bt ' +
  '2l1w:15a:r1:g:19;1a5:sd:i:19;1dq:t8:l 2l1x:vn:13x:g:1g;z6:14q:i:1g;11s:159:l 2l1y:qh:r1:g:1t;ti:sd:g:1t;vo:t8:g 2l1z:xd:12w:g:19;128:14b:i:19;15z:159:l ' +
  '2l20:wt:r0:g:19;114:sd:i:19;14c:t8:l 2l21:12v:12y:by:18;17h:13v:bw:18;1az:14h:bt 2l22:uh:r0:c6:19;y7:sd:c4:19;10z:t8:c3 2l23:19g:qk:g:19;1e6:rs:i:19;1hk:sm:l ' +
  '8h:ft:qt;ig:s3;ki:sz fr:f5:qt:cb;hr:s3:c8;jv:sz:c9 2kys:i1:qt:g:a;jy:s3:i;ld:sz:l 2kyt:kg:qt:cf:k;qp:s3:b3;ru:sz:c1';

/**
 * How close a script may come to a glyph, and a glyph to what it is a script
 * of: "codepoint:top right:top left:bottom right:bottom left", a dot after
 * the code point for the script glyph, two for the one after. A corner is
 * "distance,height,distance,height,…,distance": each distance holds below
 * the height that follows it.
 */
export const MATH_CORNERS =
  '1d.:0,c3,-50:-1t::-1o 1g.:1s,ku,-1e:0,qc,-3c 1j.:-1o,js,0 1t:0,h8,-23::14 1u:1t 1v:0,oo,1t 1x:1t 1y:-14,rs,28 1z:2i,j4,u 20:1t 21:1t 22:1t 23:0,jc,28::28 ' +
  '24:0,d0,-4l 25:1t 26:1t 28:0,h0,1t::-7o,hk,0 29:::1t 2a:::28 2b:1t 2c:-14,p0,28::-5c,mw,-4 2d:1t 2e:-14,po,28::-50,m8,0 2f:-14,rs,28::-50,m8,0 2g:0,jc,28::1o ' +
  '2h:-18,rs,28::-46,m8,0 2i:0,jc,1t 2p:::14 2q:28,j8,0 2r:0,iw,28 2u:-u,iw,6y 2v:0,ik,28::28 2z:0,iw,28::28 33:14,kc,0 34:14,kc,0 35:::1o 36:0,gw,28 37:0,iw,1t ' +
  '38:28::28 3a:-k,js,28 3b:0,js,2i 3c:0,ic,28::14 3d:-14,hw,28 3e:0,h8,28 pd:0,h8,-1y::14 pe:1t pf:-14,k0,28::-68,q8,0 pg:0,j4,-1y ph:1t pi:0,jc,1t pj:1t pl:1t ' +
  'pm:0,jc,28::28 pn:0,is,-1y::1o po:1t pp:1t pq:1t ps:1t pt:0,h0,1t::-7o,hk,0 pv:1t pw:-14,p0,28::-5c,mw,-4 px:-14,rg,28::-5c,mw,-4 py:14 pz:0,jc,28::1o ' +
  'q0:0,jc,1t::-4k,i0,-4 2khg:0,h8,-14:0,h4,-3w::2i,bk,0 2khg.:14,h3,-14:0,dc,-3w::28,bo,-46 2khh:::-50,bs,-2i,j6,0 2khh.:::-3c,j6,0:0,jg,-46 ' +
  '2khi:-28,iw,u::-3c,j4,0 2khi.:-28,nk,1t::-2o,j6,0 2khj:::-3c,hw,0 2khj.:::-3k,j6,0:0,jg,-46 2khk:-1o,j0,0::-32,j6,0 2khk.:-1o,ns,0::-32,j6,0:0,jg,-46 ' +
  '2khl:-1w,jg,0::-b4,a8,-68,j0,0 2khl.:-1w,po,0::-7s,j6,0:0,jg,-46 2khm:-1e,h4,z::-3c,bo,-1o,j6,0 2khm.:-u,q0,0::-32,j6,0 2khn:-u,iw,0::-3c,j6,0 ' +
  '2khn.:0,ok,19::-32,j6,0:0,jg,-46 2kho:-u,iw,0::-3c,j6,0 2kho.:-p,k8,0::-32,j6,0:0,jg,-46 2khp:-u,iw,0::-3c,j6,0:6o,0,0 ' +
  '2khp.:-p,k8,0:0,dc,-3w:-32,j6,0:28,bs,-5k 2khq:-2s,iw,19::-4k,j6,0 2khq.:-2d,r8,0::-3w,j6,0:0,jg,-46 2khr:-1o,dw,-4g 2khr.:0,h0,-46:::0,jg,-46 ' +
  '2khs:-u,is,0::-3c,j6,0 2khs.:::-32,j6,0:0,jg,-46 2kht:-u,j8,1q::-4q,j6,0 2kht.:::-32,j6,0:0,jg,-46 2khu:::-50,bo,-2i,j6,0 2khu.:::-2s,j6,0 ' +
  '2khv:-14,h0,0::-b4,bo,-64,hs,0 2khv.:::-69,i0,0:0,jg,-46 2khw:-14,h0,0::-1t,j6,0 2khw.:::-2s,j6,0 2khx:-14,h0,0::-z,j6,0 2khx.:::-14,j6,0:0,jg,-46 ' +
  '2khy:-14,i0,1t::-2i,j6,0:1t,bo,0 2khy.:0,ku,1o:0,dc,-28:-2i,j6,0:1t,bo,-37 2khz:-1j,j0,1t::-7s,bo,-64,ks,0 2khz.:-1j,k8,u:0,og,2s:-82,j6,0 ' +
  '2ki0:-1o,jo,z::-3h,jg,0 2ki0.:0,ku,19::-2x,j6,0:0,jg,-32 2ki1:-1o,jo,1c::-dc,ag,-7k,lg,4 2ki1.:-1e,qo,1o::-8w,j6,0 2ki2:-1o,jo,1c::-c8,bo,-7k,k0,0 ' +
  '2ki2.:-1e,qo,1o::-8w,j6,0 2ki3:-1o,jo,1c::-2i,j6,0:28,bo,0 2ki3.:-1e,qo,1o:0,dc,-1e:-3c,j6,0:28,bo,-37 2ki4:-28,j0,z::-9c,l0,0 2ki4.:-1e,qo,1o::-9g,j6,0 ' +
  '2ki5:-28,j0,z::-1o,j6,0:28,bo,0 2ki5.:-28,ku,19::-32,j6,0:1t,bo,-2i 2ki7:0,cc,k::-1t,j6,0 2ki7.:::-2c,hs,0:0,jg,-2s 2ki8:0,j0,z::-1e,j6,0 ' +
  '2ki8.:0,i2,1e::-1e,j6,0 2kia:0,is,1t::-1o,j6,0 2kia.:0,ik,1t::-2n,hs,0 2kib:0,h8,1t::-b4,bo,-8w,k0,0:2s,0,0 2kib.::0,dc,-4q:-a8,is,0:28,0,0,bo,-3w ' +
  '2kic:::-1y,j6,0:1t,0,0 2kic.::0,dc,-3c:-1e,j6,0:28,1o,-20 2kie:0,rc,14 2kie.:0,us,14 2kif:0,rc,1o::-3c,bs,-1y,j6,0:6o,0,0 ' +
  '2kif.:0,us,14:0,dc,-6y:-28,j6,0:1t,5k,-50 2kig:0,kw,14 2kig.:0,kw,14:::0,jg,-2s 2kih.::::0,jg,-2s 2kii:-14,h0,0 2kij:-k,h0,0 2kik:0,ig,k::-28,aw,-1t,j6,0 ' +
  '2kik.:::-1o,j6,0 2kil:0,cc,k::-28,ak,-1t,j6,0:1t 2kil.:::-1o,j6,0 2kim:::-14,j6,0 2kim.:::-u,j6,0:-90,-64,0 2kin:0,is,1j::-9g,bs,-69,i0,0 ' +
  '2kin.:0,j8,u::-5k,j6,0 2kio:0,jo,1j::-2i,aw,-1e,hw,0:1t,bo,0 2kio.:0,j8,u::-1y,j6,0:1t,bo,-4 2kip:-k,ms,1t::-u,j6,0 2kip.:-k,kw,1t:::0,bo,-1o ' +
  '2kir:-u,i4,1o::-3c,9w,-k,hs,0 2kir.:0,j4,14::-1s,j6,0 2kis:-o,kw,1t::-3m,bo,-1w,j6,0 2kis.:0,j4,14::-19,j6,-4 2kit:1e::-k,j6,0:1t,bo,0 ' +
  '2kit.:0,j4,14:::1t,bo,0 2kiu:1t::-50,bg,-1q,j6,0:28,0,0 2kiu.:0,j4,u::-2s,j6,0:1t,0,0 2kiv:0,iw,1t::-1e,j6,0:1t,bo,0 2kiv.:0,j4,1t::-1e,j6,0:28,bo,-4 ' +
  '6j2.::::0,jg,-2s 2l0i:0,h8,-14:0,h4,-3w::28,bo,0 2l0i.:0,h4,-14:0,dc,-3w::28,bo,-3c 2l0j:::-5c,bs,-2i,jg,0 2l0k:-1j,j0,1t::-c4,p4,0 2l0k.:::-9o,k0,0 ' +
  '2l0l:0,h8,-1j:0,h4,-3w::1t,bo,0 2l0l.:0,h4,-14:0,dc,-3c::28,bo,-1o 2l0m:-1o,j0,0::-32,j6,0 2l0n:-28,j0,z::-1o,j6,0:28,bo,0 2l0n.::::1t,bo,4 ' +
  '2l0o:-u,iw,0::-3c,j6,0 2l0p:4::-50,bo,-2i,j6,0 2l0q:-u,iw,0::-3c,j6,0 2l0r:-2s,iw,19::-4k,j6,0 2l0s:0,h8,-1j:0,h4,-3w::1t,bo,0 ' +
  '2l0s.:0,h4,-14:0,dc,-3w::1t,bo,0 2l0t:-u,is,0::-3c,j6,0 2l0u:-u,j8,1q::-3c,j6,0 2l0v:-1o,j0,0::-3h,j6,0:14,bo,-4 2l0w:::-50,bo,-2i,j6,0 ' +
  '2l0x:-1o,j0,0::-3c,j6,0 2l0x.:-14,o8,14 2l0y:-14,h0,0::-b4,bo,-64,hw,0 2l0y.:::-69,gw,-1c 2l0z:::-50,bo,-2i,j6,0 2l10:-1o,j0,5::-2c,j6,0:1t,bo,-4 ' +
  '2l10.:0,j4,1o:0,fk,-28::1t,bo,4 2l11:-1j,j0,1t::-7s,ak,-64,ks,0 2l11.::0,og,2s:-8w,n0,0 2l12:-1t,p4,u::-ak,l0,0 2l12.:0,j4,1o::-9c,pg,0 ' +
  '2l13:1e,iw,0::-5w,bk,-1c,hs,0 2l13.::0,r8,-28:-30,bs,0 2l14:-1o,jo,1c::-2i,j6,0:2s,bo,0 2l14.:0,jc,u:0,fk,-1e::28,bo,-4 2l15:-1o,iw,14::-8s,bs,-38,ig,0 ' +
  '2l15.:0,io,u::-4g,ig,0 2l16:::-w,j6,0:1y,bo,-4 2l16.::0,dc,-1y::14,bo,0 2l17:-28,qk,14::-as,as,-58,n8,0:-14,bo,0 2l17.:::-5o,jw,0:-1e,bo,0 2l18:14 ' +
  '2l19:::-5k,2s,-3m,ng,0:1t,bo,0 2l19.::0,dc,-3w:-2o,lw,4:0,bo,-28,jg,-40 2l1a:0,ic,1t::-5g,bs,-1w,i0,0 2l1a.:::-4o,iw,4 2l1b:-k,iw,14::-1o,j6,0 ' +
  '2l1b.::0,nk,-2s 2l1c:k,j0,1e::-10,j6,0 2l1d:-1y,iw,0::-38,j6,0 2l1d.::0,os,-28:-28,p4,0 2l1e:-k,iw,0 2l1f:0,iw,14::-3c,bk,-20,j6,0 2l1f.:::-30,jk,4 ' +
  '2l1g:2e,h8,0 2l1h:14 2l1i:0,b8,-1t:::1t,bo,0 2l1i.:0,ik,-14:0,dw,-3c::1t,bo,0 2l1j:2e,h3,0:::1t,0,4 2l1j.::0,dc,-32::0,bo,-3k 2l1k:0,h3,14::-2c,bo,-14,mk,0 ' +
  '2l1k.:::-3k,bs,4 2l1l:-1o,iw,k::-1w,j6,0 2l1l.:::-2k,hg,-4 2l1m:0,ig,k::-28,as,-1t,j6,0 2l1m.:::-1o,h8,-4 2l1n:0,j8,1y 2l1o:0,ig,k::-28,ao,-1t,j6,0:1t,0,0 ' +
  '2l1o.::0,dc,-3c:-1o,h8,0:0,bo,-2s 2l1p:0,hc,1t 2l1q:0,j8,1y::-3w,jc,s 2l1q.:::-3k,kg,0 2l1r:0,j8,1y 2l1s:1e::-2c,bo,-14,n8,0 2l1t:0,iw,k::-28,bk,0 ' +
  '2l1u:0,ic,1t::-14,hw,1c:3c,0,-4 2l1u.:::-1o,iw,0:28,0,-3c 2l1v:1e::-28,bo,0 2l1v.:::-38,bk,0 2l1w:14,jo,0::-28,bo,0 2l1x:0,iw,14::-3c,bk,-20,j6,0 ' +
  '2l1x.::0,og,-28 2l1y:k,j0,1o 2l1z:0,iw,14::-3c,bk,-20,j6,0 2l1z.:::-3k,k0,0 2l20:0,ic,1t:::28,bs,0 2l20.::::1t,bo,0 2l21:0,j4,14::-28,bk,0 2l21.:::-1c,bs,0 ' +
  '2l22:0,i8,k 2l22.::0,fk,-32 2l23:0,j8,1y::-58,bo,-1s,i0,0 2l23.:::-2k,j4,4 2kyt:::-2s,hc,0:6o,0,0 2kyt.::0,dc,-6y:-28,i8,0:1t,0,-46';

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
