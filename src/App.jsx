import { useState, useEffect, useRef, useMemo, memo } from "react";
import { createPortal } from "react-dom";
import * as XLSX from "xlsx";
import perfilesProcesoCQData from "./data/perfilesProcesoCQ.json";
import catalogoNormativaCQData from "./data/catalogoNormativaCQ.json";

// Logotip Plaat en blanc (fons transparent) — mateix wordmark que a l'Acta VO, per a fons foscos de la UI
const LOGO_PLAAT_BLANC_B64 = 'iVBORw0KGgoAAAANSUhEUgAAAgMAAACYCAYAAAB55er+AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAADCbSURBVHhe7Z153DVJVd81ibIvAdQMEhBkc2Rnwo5GGEBFx4ksLggERGAiiAjIJo6DxAkgCKiIBhTUYREGP4AsCdsEBsMoDIzKKiCMbIId6AbCkvXzdc6POU893fd29XJvV9/zx7ef533ee09VnTpV9evq6qpvaOrqG4Ji+Ub7eYWmrt7b1NUnmrr6uP3sw4VNXX2yqatXJ/aCIAiCA+LYH4Ki0OD9L5u6apq6+n8DOT+xFwRBEBwQx/4QFIUXA1VTV/+3qav/Yz/78L/s53mJvSAIguCAOPaHoCi8GPgfdpfP4J7e+Xfxv+3nXyT2giAIggPi2B+CoggxEARBEIzm2B+CoggxEARBEIzm2B+CoggxEARBEIyGCwPA2jhW0JWisoYYCIIgCAZz7A8r4p81dfXPm7r6Fwa/87c1DXghBoIgCILRcLlMU1eXXQmXsoH/WEETEAUSCCUPgCEGgiAIgtFw+UDLznQlwk56H7PyvLupq7c2dfXypq6e2dTVI5u6OqWpqxOburp06gQTBSUKgxADQRAEwWi4fKVlkFgrDH4Ihtc0dfX4pq5ubzMj3il6nHDMWQskxEAQBEEwGi51y850pcLue4KBDthlDzTwpSAO/rCpq1PtUYOcgyBYuigIMRAEQRCMhsuYPe1LQ4JBIiEdOD/a1NVT7HGCnLRkURBiIAiCNUOfpMe4uUR/lgGXQxIDbSAOEAb81N++2tTVS5q6upVzFgsOlxZcIQaCIAiC0XA5dDHgkTDQvxlYz0pmClCcxxy5J0IMBEGwRtQXXdXWdt2mqavb9oTP8p0rJ7aCDXAJMXAcBlQGSg2sX2zq6vSmri5pjuvz+uIuCDEQBMEaUR/7iJZ+qy93MxtLuoFbLFxCDGzGLzx8V1NXtzbnLeGZVIiBIAjWiMTAw2zG9mstC8a70Hqwf2c2Qgz0gEuIge0owPidoHy4c+I+FxeGGAiCYI1IDPy89VH+8e021K+FGMiAS4iB/qBQNdi+oKmrS5gj9yUIQgwEQbBGQgzsGC4hBvJgsGV2gN/f3NTVlcyZ+wi4EANBEKyREAM7hkuIgWEoON/R1NUJ5tBdzxCEGAiCYI2EGNgxXMaKAW3gsyTIk5/SnwvS4uf5boZgl4IgxEAQBGskxMCO4TJWDCwdiRW/qdCU6JHBW2wNwS6PSQ4xEATBGgkxsGO4DBUDGnSe1tTVzzR19eCmrh64Y0j3tKauHtXU1WObunpqU1d/3NTVOU1dXdgiALQVcc6A2QcJAjYowqe72ocgxEAQBGskxMCO4TJUDGigPSk1uhAuZTsH3rupq+fbgUQ+/wqYqZAg4Lhk0t9FAIYYCIJgjYQY2DFcxoqBk63imCLn576h4tue21+uqatTmro6OxEC6ezBULQXAbZ1psHcQRhiIAiCNUJfzs8QAzuCy1gx8H1mbGkOZ2BDFEgg+P+7qR1brIFzqlkC2XmvzUyQ7pwDbIiBIAjWSIiBHcNlrWIghYEunTVga+FzrRwMojkDaRcK2idZGnP6JcRAEARrJMTAjuFyKGLAgyBQfvn5BDeIjn1sgB1sfKWpq+u5GYo0D1MQYiAIgjUSYmDHcDlEMSD8NP4PNHVVJcE0FH3/ZS6dNO0pCDEQBMEaCTGwY7gcshgABkAF3o2auvr7pHxD4ftwc7M9h39CDARBsEZCDOwYLocuBoSC7/pNXX0qKeMQFLxzzg6EGAiCYI2EGNgxXEIMXIwC8JZNXf1PC6qcwdWjBYlfberqumZ36rUDIQaCIFgjIQZ2DJcQA0f5Jvt53ySwhqAAfrLZVIBPRYiBIAjWSIiBHcMlxMBxJAhekARXLvIRux+y7wA2pxxwQwwEQbBGQgzsGC4hBo7DdD5cuamrT7vXBVMf9EGBydsK2J7STyEGgiBYIyEGdgyXEAPtKBg5EMkHWC4EMQP075m9Kf0UYiAIgjUSYmDHcAkx0A4DI7MDPDJ434jZAX3nw3Z+g2yn6Q0hxEAQBGskxMCO4RJioJupZgf0ZgFnImBvKl+FGAiCYI2EGNgxXEIMdMPgCFds6uqzVt6cwVYokB9idqd6qyDEQBAEa0R95MOTPrQPIQYGwCXEwGZUrt+18uYEpdB3zkpsjiXEwDzoERH1RKck+Ddogalo+xx/D38um031nNbxps9FPU8P/sWvT0z60D6EGBgAlxADm6FcBOVdknLnoO9c4GYbpuhAQgxMAx26Onh+T/9/DPhUA8eh+ncJaOBXPU9dF7Id9TwN+JKfr0n6qj6EGBgAlxADm1HDvkJTV5+xMucMuP7zdVNX35rYHUOIgWFQTt3lpf8Hl7Ntqb+/qasHNHV1RlNXz27q6kVNXb2iqas3NnX1ZuO1tuX082xzqYc2dXVKU1c3sMdLqW0NGlOLDqGyDWVNMbCtnmk31NNdm7o6ramr/9jU1XOaunpxU1evaurqTQb1zKD0Unsr6Mymrh7c1NUPWpxcpsX23P7UTMVQUntTMTZf8M1m67vt9FetuUr7ry7Ur93N2UvT2AVz1f0scAkxsB113ENUqlAwT3lwUYiBPDQQp3+/VlNXP97U1W80dXVOU1cfHzgD5KEe2KPivzV19etNXZ3a1NUJSbpFdhoFoAEp/RuDy/3skd/bnbgfA3HC4Wb/tamrX23q6s7WHn3aquc0n0E312jq6q+dj1O/b0L9mvZ2CXrAJcTAdjSAcIdImXOeX4k5pq5CDPQj7Yz5/TbWeZ9ndx+pb4AYp649+KyN9DOpLfi8zSSwkJTOLs3jGP/ru9ilbJyvcatMbt3U1WUTe6WgWQCfb3b9vGNTV8+wgaVrUEnrb2w9/0NTVy9v6urebibQ5zHN+xBOHFHPt3B331OC4LqZxVGa5jb4DmU52dolPsSXOf2ZUD0/2sp625b05qa4tsQlxMB2VLa7W5m7OoFNSEAwjYyttjvUXEIMbCYdHK7X1NXpTV39VYcv1MET2zl+bENTm96u/3/a3Uvs7sXncWg7Ujw9qyUvOdB5jsnHPkjzyoDEbAx7e6Tl8/WRO/3cBt8nXmQ3FRzMPvAIiQFJ+RsjCjRL+ZaWvPSFfF49sTcGxS/i65Mt6Q0l9WVpFNWWuIQY2I7KxhT/0A5EYgDVi60QA/NBB+c7Oe4Oed7LSZQqO35S553jszFIHKTCAP9zF6mYoB5yO2l9l0cdpPM1F6t9kB/+jdkpoT37POIvZt1en9SnZneWUM+sNfmRJP+5bU5xgS3SoWxpXXYhH3ypqat/ndgbgxcDnMOi8qfp90H1xe+pX3NJbe+KEttSiIGeqMHQgDSgUNmpTzYhMfDbZivEwPSkd1zcdbMALK2HJdxxUE+ahdDfzrfZJ+U/J0a8GMCW4q0vipsSOrC0nn/MYtiXZ2n17NslCxLv4PKf42v1RYrrVHBsQnmgD5tLDFxoaSzB9/uipLb0dbiEGNiOgv3yI94oUOfMSYjYmsJfIQYuxvvzJFsNrnISq2mHvCSUP/371U1d3djK0neW4FDEgM/XnZq6+nNXhtSPSyMVf3+UDMp92l+IgeVTSls6ApcQA9tJp8F8+fuiRnu22ZrCXyEGjt4l8irf022KnHItfXBI8fn9clNXj3Od9bZ4WbsY8KLoajaQKu/pILt0vDDl5uKnXTm3+T3EwPJZeltqhUuIge0o2Ckjhxb58vdFjZZVxrKVppPLoYsBfzfFI4G/bSlbifi80+lf28q46bHBmsWAz8t97JVN8kobzG2HS8LXEYtJOTKdMm6q5xADy2fJbakTLiEGtqNg5wRDDTi5wa5G+6dmawp/HbIYkP+ok6e6Mk21+GjfUAYNFtw9/rArd1s9rVUMqFzM+vyxy29u+ZaKr+cPOv93CYIQA8tnqW1pI1xCDGxHwX5p22DEl78varTcAWBrCn8dqhhQR8k79WzqQxlKv0vswnf2HNpCudsEwRrFgMrEWzzvcf7IifFSUH2x0p8Fkb78nhADy2eJbWkrXEIMbEfBfqWBgy6osT/XbE3hr0MUA+ogeW+bnQK9b9eKFzrMglD+dMHZ2sSAynOPpq6+OLBMpeEH0K79SEIMLJ+ltaVecAkxsB01GJ7danFazqAL6shY4IattJEP4dDEgHzGnuN6xTOnMxwDftWgTJrUZwp/Bz6TUw99wJ5iiO108YOfIViTGFBZHubyt7R61mfmqGf1rY9P/AEhBpbPktpSb7iEGNiOysb2n76yc1DnzApxbIUYyEP+Ym95lXHODoc0NBgMTUcDuGzk1E0XEqO/4/xCva1FDChddookP3M/FvCD/lT1nP5/Loo9fn+U+UP1G2Jg+SylLWXBJcTAdtQQ72tlzmmAQt9hNbS3OYZDEQPyFScIkl/dlaXlGYs69Tbb/P0TTV292w6lYUfDF9qgzGtunHTH/gAcgPORpq6+0GJDdsYOcBIEnLIn/6xBDKgMv+LKMMZPXVC/XfX8VVsX9A47R4I1PtQv9cwCRv7N3//SXjP2u1p6uuz3RbHI73r1EP8sXQyM3YEwJS1DDqmtXSHhv8+2lA2XEAPbGdvRzuWvQxAD8j2LqpTnnDL2QXeH/m+ftU7/CXZU7XU6jqptgzccvt0OK0HAcOztBS1xM2awk60HWpqXtJ9DY1T52FcHpnp+rMv/UN90QR2n9cy6E1735Q6cQ3I4wZJBLc1fG5ewRazfY8/4EQ0fSOxThqExq+8Sn2ywRJo6YGipYkCvfQZxNsEqUYN5q5U5pwGCGiF3dHpnfMpGuFYxoJjibAF8J8WdlmMo6QwDHRmHynC+vd75boO6I2+6Ixfpor4UTpr7eXsDwsfQkMFCAwWDJo+vlEaJYkBCgDtg5T3XH5tI/cvMDX4irthVNM2PaKtn/r2p7SIE2QGT5/3MHmzKRx8U8//Y1NU1XXwtSQwIbFF2FvcSk/wcAuKKk/+eOaCMoDaNsMTO7VvS2AVxauHKUEV+m/PVkAbNT6bQdAc3RYCsWQyok7puU1dV4sexaCDVv99pd9hXacmDHwD6+ofPpQNJ+hm2G2Yxqb+TGtrp/Z2JF9LRqYWliAGlw179lH/IgNlFKvY43IcZJnXSPg9T1HObzxgUEZj+sVFuPevzb3PxdM4AW3OLgak5zfKbG8vyCRuRpTaDDriEGNgMDY9G76epU19sQ9/hWTM2p2qAaxUD6mTptDmH3ud1LKkI4GAgXx/EMczhC4kLb5vz7nkU4c9vzxE96ihfZPaenPy9L/sQA/I7x+mysVJu2Tfh6/kNNgvg09bgPXU9K3ZTAcjjB8SfXpPMneVSff6y2aNMaTm3sQsxIHE0Bh6/8PMXkrL3RT7hrSPs8GglTWMXTB1bs8IlxMBmVC4WjPlAy0HB/CSzlXYUQ1mrGJB/zkr8NwY/G8DA85CkHnbdeNMB46pNXf2mq7+cOFNbZEGh7hhzB9VdiwF8rU6TO17SzilzF15QfLipq3u2pLnreva+vL4tQlR++5ZZ5WKBI4JgyE6ouxADU6B2wSM18pvb/uVTjrTGztyxvAq4hBjohk4DThjxiAAUnCxEw+5UvlqjGJBv7m95y+0I2vB3YRwUxZ1omt6+wOdeFPC8lDcWyCv107c++36ui12LAZX5TEt3qnrW7xwVTrsgjXRA3gep+GOg0mt4U5S9DyEGgk64hBjoRkH5GCtrblCCGuDn3DPpqQbdtYkBOibywEIp4jJ3KrUNlZEFiGxio7Smmp2ZCi8K2Pb62ZZvf6e7DeKz72dTdikGZPt2lu4UCwZVz7QDPxuwtHr2wuRf2Vklyn8fH4zxV4iBoBMuIQbaoXOmofA6GQo+p1P2qJG/xuxO2fjWJgYUQ69L8jcUfZ/n8T5Op6yDqfHtiEWN6giHxF4OuxIDalcspH2vpTm2bPLR39gbG6TDgLLveN6EFylPtPxTBzntN5cQA0EnXEIMtKOA/MUkwHJRILMy1tudgjWJAcXPTyZ5G4q+z7PV65ntKX0/J36W4PtdGx07aG5iV2JAdrWx0Nh6Vvs6t+cRwEvCzxKwH4VmwnLacA4hBoJOuIQYOI6mq1nUxSA7dLpa32EFMZvQYHvKAXctYkB3i7zzze5vQ2dh0nJxJOx3WBqlDBAe3lnnJ+9Jzy0IdiEG1K6+0wakoe1KaJDglUFtCDVHvufECz8ebxC7Y/3SRYiBoBMuIQaOo2B8WRJcuegRAc8FsTe1j9YiBuSXMyw/uY3fo7hkT4eShYCQIGBh4Zd3MFDMKQZkk62bSWtMPSt2z2vq6nJmd4kDW19Uz/dyvpm6nkMMBJ1wCTFwFDVK7YOfG4htPtLmF1P7aA1iQHeLzJzUIwc7zSgQ02zqg/2ShYBQTP6oq7ehPupibjEge9injsbMcOi7bLbEIjxvv2RUz0Pfr99GiIGgEy4hBi5GQcgWll8Z2elqUGPTHOzOMdCuQQwobtiQhbzkNnxBufXdU83mGoSA0EDh9+5PfTCGucWABp0/s3SGzraRT77LgHYzszl1XveJ6vm5Vt4p6znEQNAJlxADF6EAZPvbTyVlHIICkpMOvf0pKV0MkB6w1fPnLe85+W8rCzvwYXsOf+8T/2z5lUmZp2BOMSBbDN7keYp2xcwdNtdYz/iLXfi038QYf3lCDASdcAkxcHHwser8o0n5hqBZAU4wo1Fr0EvTHUvpYkB+/yXLR26jT8vBwTDYJBZ3XZZdoEcqiCdelxwjnlJ2IQY41Y80xtYzu4Fib21CQGiA5lEXOw6OmaH0hBgIOuFyyGLAv9rDgSKaERh7x6Xvc54BtufqtEoWAxJIbLCjM9CHCDBNG7Op0E3M9hI7uKlQLP1EUodjmUsMqC4YfL40QsAoPji9DzFE7BxCPbP1MOWfop5DDASdcDlEMeCnXIE9AFgj4Ms1FAXiW3bQYZUsBhQvHCbi85KLvvc0szeX8FoS8h0HX43xnWcuMaD6GLvWQWVkIyZvd634xwXvHyGWPSEGgk64HJIYIPB9J8JJYnp90JdpKP4uVavZ52xsJYsB+YWdGclzboMHPY5hRgcfaBo9TWttyHfMhOC3sXELc4kBCe/3mf0heVWcnm/5gkOoZ9UBg5r3w1BCDASdcFmzGNCdOcHlg56dyjg2lvMCFDw5g2gXCtrTLZ25fVKqGFBdXMM6ptx8p/mn08De2u8WPYqtF5oPcjvMlDnEgGywaRK2hwgB/727JnYPAQmfKU52DDEQdMJlrBjgnHACal9nRqcQSOngL77Ljnn9uCvHmMblkR0aLemTl7kH11LFgBr7z1n6uY0dNCvAjoWXtbzvKv9LQLMgNzT/5dR7G3OIAdUzRzNje0g9K0bfbrba2vWaUT38UOKPIYQYCDrhMlYM3Do1uiA4DIWpVILq9bYyV/mfajYANDCxuEm73u2ikZUqBuSbNyT5yEEdxOPN1iHNCgh1cnrVMLfT9EwtBhRL3CR8yGwPmRlQbNzD7B1iPWt2kz1LhvoRQgwEnXAZKwZYfHeSiYJb7JHvtcp/UFNXT23q6lVNXX2kJd9T3EV5sEXw4Y87m2N3FXwligGlwbkPnNmQm2f/eWL3hAOcFRCafbqL+WPoIOF9OpUY0PdvabZz6xhUng+bsD/Uetbg+BDzR+7gKEIMBJ1wGSoGSoJgmnImQGBPgbqPVc4ligE1TF679HnIQT7nebm3eWhocOTum9MZ8clQQTC1GFA7YOYGu7kduv8OJxx6m4eG2iVbL6u/zmnnIsRA0AmXsWJAqn8JEAQEjgb/oR1jH5Qevz/aHLrrzqpEMSAfPcfSzm3ooHrlzAfyfMiNXf48c4Q/QXEzlRjQIMOJgtjNFX1q05SHtT7e5iGi+mDDpSH+lE/5GWIgOAaXsWLgEKFRaUDalxCAEsUAadABXWBp5wo2lY9FoDq2dhf5XipTTMd7v04hBnxcVon9vig2tXDwkOsY6F/wwZjNpkIMBJ1wCTGQh2+EDzVH7kMIQGliQB3P1e043tz8gjqGPzBb0dAvYuxCvSnFgL475pVC1fPjzNa+2thSUNtkjcwXkjrrS4iBoBMuIQb6o6DEZ3c3J+6zkypNDKhR8r446Q4ZJJRn1hyQ3336fynIr79vvsntPGFKMaA6edjI/ACLg8fmZy1o4D7HfJQ7OxBiIOiES4iB7TBoaeBievum5sB9D0SliQH5i7s90s1t5L4zY3YBW0vszHaN/HqfpF5zmEMMPN9s5taz2tqFTV1dymzNHZslIL/+6kC/hhgIOuESYqAbGo8PRBa9Xc6ct4QAK00MyGcvsnRzG7kGiXdZXufObymoQz/R1WlOHPjPTyEGVC/nmc1ccaLPv3yCvKyJdGYt168hBoJOuIQYOE4qAjgo5BTnuKU0oNLEgOxz1LBPvy+qE6bDsbPvmZmlIL/yLj4nQOKj3EcwU4kB5YVdIXUKaE5MQqwXaEf9Dtt4D1lzE2Ig6IRLiIGLoQP1gff5pq7OSGYD5h4wcyhJDEw5SOx74eYSUac+dFfHqcSA8nFdV1+59exfHR2Tl7WhNkTcfzDxVR9CDASdcDl0MUADIXh8o6qbunpWU1fXdM5aYkCVJAbU6XBSpLaFzskrqI5ONltLrJN9oQ70t81HuR3oVGJA32NHUF9nfVE+yD+CAltLHLD2hXwx5PjqEANBJ1wOTQzQIDQDkDYktj19ojtfAJY2G+ApSQyoQfI+fG4+/eept+uYrSV2ZPtCHejDnZ9SH25iKjGgfNzL7KVtbBvKxydjH4lW5N9nm59y6jnEQNAJl7WJAQJeMOgTGAQTtN2lfLapqz9p6upHXecDBNASG4qnRDHA2gufdl9Urs80dXV5szVnfktD/uWV1zH+nUoMPMLsDe3I32l2oo6PIv8+ZoB/QwwEnXBZmxjYBgtv3m3KmmC5SuIUAnGJDaSNksSAGvj9k7T7IiH3Hlc/c+a3NNTh3S7xV1+mFgNDt0dWXLx2ZD7Wivx738RffQgxEHTCZY1igGfS3PFzeMu5TV29oKmrx9qZ4P4RgCBYlvw4oIsSxcDYO0bqEztL7MT2ifxxAycEcmJhajEw9OwJfT52mGxH/hjyemGIgaATLkPFgDqcBzR1dUPbiOfGC4BDTdiQ5souqNrg/0oUAJ4SxcDplubQBv5nZica+FHUqSN2x7x2NlYM6Htnmb3cetbnf8PsbGrDh4j8e1vzU84MUIiBoBMuY8XArVOjC4MBjuDS4E/wzzno7ZISxcBTLc2hDZwNi7ATDfwoqrtvtbdh8FVOLEwtBtgwyNdbXxQXvNKLnRADR5F/T0rqrQ8hBoJOuIwVA3e0gPom+7kU6BznHNyWQIli4BmWZm4D1+efZ3aigR9FdXfFgbEwtRh4hdkbKgZ+2eyEGDgKfRs/v9v5tm89hxgIOuEyVgx8nxkLh++eEsUA07+kmdvA9XntPhjxdpSxsTCVGNDg8mazN1QM8IokdkIMHEX+5XFoiIF2QgwMgEuIgXIZOwCEGFgPY2NhajHwOrM3VAzw6hx2QgwcJcTAdkIMDIBLiIFyGTsAlCgGOAkPOxFvR1HdsXD2c+arnFiYSgzoe2PXDLDQFDshBo4i/7JgmzobUschBoJjcAkxUC4lioGhx68qr2ebnYi3o6hTp5Ons8dXObEwtRh4aVJvfVFc/JrZCTFwFPn3Vkm99SHEQNAJlxAD5VKiGGC/B9Ic2sDZkx07S+zE9smY6WP/2anEAAs9sZdbz/o8ZyxgJ8TAUeTfu5if4tXC44QYGACXEAPlUqIYOM3SHNrAd5HXElH741Vf/JQTB/7zY8XA2MdBqucXj8zHWpF/7534qw8hBoJOuIQYKJeSxIDi455J2n1RvH3IXmPF1pz5LQ35lw5wiH+nFgO/ZPaGduS8jYCdJQ5W+0T+fdQA/4YYCDrhEmKgXEoUA8SLj5++qFxsqPMtZmvO/JbG2A50ajHwwIH5UFy81w1UUc8XI//GqYXdhBgYAJcQA+VSkhhQp8NmKYqdnLzyWXGjxGZwcQfKs3b8lduBTiUG9L0he+f7fBDPVzJbc8ZlaSjmWTuT698QA0EnXEIMlEtJYkC2OSXy8wPy6vN7qtmKmLsYdepvSnzVl6nFwE2ceEvT2oQXfZw1gq0lDlj7QG2Ix2QfNn/lzLCFGAg64RJioFxKFAPEyfuSGOqLOoXHm61YaX4R8u2lm7r6+EDfTiUGlJehZySA4pL1JWPysjY0cF/LTmbN9W2IgaATLiEGyqUkMQCKkdck6fdFn39ZYu/QUYfOnbS/s079t4mpxQDff4/ZzBUm6vzPNFsh+i5CfmBmDP/ktp8QA0EnXEIMlEtpYkCN/Nct3dxGHm8UtCO/PmigX2EqMeC/O/SwIn3+jWZniQPWPlA9P8X8k1vPIQaCTriEGCiXUsXATyXp90V3vHyPhYjYWmJntmvU9jjeGT/ldp7yLT+nEAOq5ycOzI/yUllsY2vu2CwB+eA888+Q9sPPEAPBMbiEGCiX0sSAOh7eBiB+cvIq1DGweRH5PfQpZL9e4BPmm9xpeZhSDOi7p4zIj75z8gT5WQNqO9ds6uorSZ31JcRA0AmXEAPlUpoYkP1LNnX1sSSO+qI8v9JsHXrcUX78yqA5xJ9iSjGgAebqTV19ObHfFw0ATzNbhy76KD/1PMWjoBADwTG4hBgol9LEAChOhp5qp/KxUp0V69jaRb6Xivz5HPNLbseZ+nUKMQDUCZxvdnNFij7PmycaCNM0DgkN2q83v+S2GwgxEHTCJcRAuZQoBtTQH2Jp5zZ0n+/7JjYPDdXX5Zq6+pT5JHfQFVOLAdXJs8z2kHpWWW5rZR2bp1LRgH1te0SAP3PauQgxEHTCJcRAuZQoBtT5nGjp5+Q3zfehrzZXp/mTiV+GMLUY0Pd/yOwOESkaBH43sXloqJ5/JfFLLiEGgk64hBgolxLFAJAOndAFSSzlQDnJ/w0O+K5RHfm5SX0OYWoxoFi6YlNX/5ik0Rd9nrcKruziJk1rzehxCwtEh66zSf0ZYiA4BpcQA+VSqhhQY2dTGdLPbez+Ozwrx9ahxZ/Ke3vzw9ABQkwtBrwNNoka+qhA33m42Tq0R0Iq7/3MD1MIvkMRA7FteQZcQgyUS6liQLFyc4ujnDwLvgNfaOrqagd41ygfvi6py6HMIQbUqQ89thoUHx9p6upSVse7itN9o5j+5qau3m9+GCP6Dk0M3N3sTBHLq4dLiIFyKVUMgKY/35HkJQd1Er9lNg8lBlXOO1j5xwwQYg4xoHi6fFNXn07SyUGx8VCzdyizAyqnjoMe0kY8pYkBZoPI71Ax8O8Te8EGuIQYKJeSxYAa6MMsD7kNHnSnxArr77L8rz0OVUYYI6RS5hADoHoeerQyaHaANyY41pgBbImD2JSojKy5YDOpsbMCUJoYGLqngj7PG0veXrABLiEGyqVkMaC02CuAI43Jd07e0zJw+BH21h6H6th+Nin/WOYSA7JzU+szhg5oKievKmJv7R28ykd5ffnHUJoY+HHLb27ZJQbYDtvbCzbAJcRAuZQsBkAx8zuWj9w7gLQc907srg113GxJy6ZLQ9dbtDGXGADl+w2WRm7nLvgeZb6d2Zsyj0tC5aKclHeov1JKEQMq/50sv7kCUv3I8xN7wQa4hBgol9LFgBaDMcX/tRGDm6ZQeQWNLXBlO02vZPCT7nDelNTfFMwpBmTrByyNoflWn8OuhJdZ6WJCPR5gI6kPJuUeS2ligNmkITOGii9eucXOEsu4OLiEGCiX0sUAKG5eaHkZOztwjjV+7O6jPHOhI5uHngS4jTnFAGiQI9ZIZ6gg0PdeYHbll7UgwXfWSD+1UYoYUJ6u2tTVF5O890GfZX8L1lxga019wSxwCTFQLmsRA6TLkcQMcENnB0AD5G+a7bU8K1Q5eFXKl3NK5hYDKoN2JBwzyKn8vHqGzbUIApXjF5NyTkUpYkD9EDEzdHbEj0/YmzqeVweXEAPlsgYxAIqd/2z5GdMJ6ruPNJulDxTKP/vz04mPEUubmFsMgAYeZm9Ia6ggIK/6rt4lX0s9a2tp4njqei5FDIDy9VrLc26sqB94utlZy43BbHAJMVAuGryHbvm6FDGgZ7/fbm8WEFu5dwLCDxQPMPt0BPsq2xjUgZ3k6neoX7axCzEgm6RBOainnHhN84uNrzZ1dVezW6ogUL4pBz6ZW/CVIAYU+0+yPOfeIKidXGhbOdP+S+wDctEjUvwn+PfWeuYSYqBcFNwE+98n9dIHfZYFWaq/fTUYpf8Llqfcxu/xgkAb1UhwpOkuFXWGt9qBEIBdiAGQXQ4fIr0x9Sx/IAh+xOyWJPzIp+r5blYOiZy0rFNQkhhQnIw56Ep9wIPN1ppnB/DXtrjX45LWz3EJMVAuqlS2K/1QUi99UOdADHxLYnPXKFBpsFNspuM7Ve4ulM7S41TKnt9/2LZbpgw59TqEXYkBLSRk86ApNtPRd/mpTl+xlKa9JHynfJrz/xwzAqIkMSDfsA8Jr9H6/PdFMyzE2Vo3q0rLcy07oOkRTV09zn4iNK+z5XshBlbEO5N66Ys+f+cFdKJKm1eKuEsaM40MfobgpXbyHfaXevfo71y0iAxy6nSov3YlBkC26bRIc8zsAJB35Z9NehDH2F9iPfvZAH4+w/KtgSstWxu+vDmUJAZAeeP8Dd+Wc/DtH1vE3pLLnINvoz9m+3h8ucUHQH/61qau7uPKf6SNcwkxUDbyOzvwUR+5DUYd8UvMzr6fu6qjfHSSvzHIBiuT2cjEp7WEwcJ3UKybONvymzNAjGWXYgBk//cs3bH17AeLtzd1dROX1pLqWb9z9PbbLL9jRW9fShMD6gvGns2g7z0tsb2EmBiKYun6bt8RX17ak0j9xv4LvL3l7YQYWAFqMLxOR30M6VSpSwLmjmaLO6t9PmNXmV49okwpvkGwT/63JentulPULIxPl4NV2H8/zW8f1B7/YeDAsmsxoPKzedBfW9q5ZW5DscId0hm2eY/S3McAoHIq3UvYrI/en8+Jbc0IUNfUc/r/2yhNDMhntFUeFQydEQHF1h+5vQeAmPD1UwJqm//WNlqjXBr0u/yjuFG8sVCb73/dHr+EGCgbDZxDD/UANTI6GF5h8/bpLKjblDQfU0LDBKb1P5zE2xj8nTaDLq8fXsGlq7LN2THgT/84AGiUXt3nDoqq8ydYR6c23dUxtLFrMQAaiNiBkjyrw0rzlou38YGmru5vg7DSnbuesdtWzzy7fZfL29B6Zs/+67m/963n0sQAKA5/P/HBEORv1lexdfklk7Qk3Ki3MczZdlRftNMhgtJ/nvVIN5NdLiEGykbBcfORylnf4wTApzR1dSP37HUfKJ5YP0DQTzVQgO+E/66pq8e7bYyFOnMNGkMGDg0K6mBS+2zPq9kP5Su3/lSWt5hd7oQ/Z3/LsbUPMQBK5xRXnpx8d4EN30n+jZ1ip4WyPn1fz2n++rCpnnnT5yeauvpzl5chZVRZtPMi08NqD31tlSwGbmx+G9sH+LaPUPy1pq6+xxYYpmkvDcUZR4LrJilXUKZ+wAf/tLU3CYQYKBt1YKjcjyV1k4vvVPj9b5u6erNt/OFhAFNnMrQD7YM6VlbVSwwMLVsK9nxDoh282DaxuUpLXiDnrqGrkz2xqavHNHX17g156Yt88WlXH+R9yAZU+xIDoHpmsCYPDHw5ed8EPvK+ZfbruU1d3cU61TQv0Lee+VxbPdMmEOcMNLQhn5ch8av8EzM6k4Fnvvp7X1+VKAZAsagty4e0FU9bPXzW1pq8vKmr5zR19eSmrv5TJmfa93R08tTID6RDnnNnBFL0fdZnxWOClSDf/0HLHVEufQcmLUCZuzPRQMHzdNIdcle1iXSwgM80dfVK2/Pg9vZ6U5qvPrAY8zvsrvepTV39ZZJWW9p9kTjigCfubJTm0N0o9ykGQPV8uuVjSkEAbb5mb44X2SuJtxhxd8gjiOs2dXUPW7vzV0k6Y+5o9T0Gq+90afJo5VDEAHlEYPHa3Jcm7APw7dRxBu+3fE95oyRbiH1m/sjz2HxTfmx8lBlFjIcYKB/5ngWAvm7GoMGGhie0SIXXVJimJM1ddCYaKNhRkLwpiNM8j0EiKB0wgMU2dPAIhN+yZ/NsZsRrOmwfC/dt6urnbDBjhTyvQ/H2Ah1vag8/jqkjL9h+ynyjt0BKFQN0dqpnHlORlzk6aux1+Z/Nndjj4k/tlb/HNnX1H+z5sur5fnYmAgdG8Rz7jU1dfcREWWqvK52+KM55dCfBp3o+JDEAisdHWRnG3PC04ds/todAPfHzv1tepxQDahv0M+S3rZ8agmLiVIyHGFgHBB4dBSuz/WAxJQocbNMZke6uOhM1BhaDKR9jOtpNyH807L4d7SZkawoR4+v2Yc436nhKFQPgBYFmCPDZXPUssbvEela5scN+DPgE36i9HZoYIDaISX4iwCgHvk7LuE9UH3Ns76528Tyrx6nKTp6x9wyMhxhYB/I/d6vUy1TB4tmnGAA1iFNtupC8zFHOFMrtBw6hOwmR/t8Ug4LHCwF2F/M+WYMYAHX6/M7si/Kncs/JUupZ9uCe5gvV86GKAdDjAo421vbru4iLvigvc4gB1RMLhX1aY9E4/hqMhxhYDwQM9TDFdr5t7FsMgDpF9uznTQDyswtBsG/8gONnBOSXtYgB4YUfj2nI2yHUs9osU868iuh9AYcsBkBxyStx2qZ46n5uKHOKAdli3ZFPaywax/8C4yEG1oPqgFPudNfSt6PowxLEAKhz5A7hv7i8zTWdvG/U8Fmrca/EB2JtYgBURnbr09sXuhNP878GJHZYwKp+Na3nQxcDoNhkHYVeo12CUNyFGGA9gk9rLGpLb8J4iIF1oXpgkRP1w8Kmvp3FNpYiBkDlpJHwfFmNg05hqvLuG8qhTo6jWLWILB0g5Ad+rkkMgPLBK3U66RDWWs9sSsSGQpS5rZ5DDFyEfMM+JHrnft8xMacYUDt4maUxlfjRDePzMR5iYH2ooTzT6miqRrIkMQB6hsjvtxu5u9vS8Pnn3AnOLKCcbQMErFUMgI8xps5Zvd/mpxLx+efV4MtaObv8H2LgYuQjtivmTR+Vc6r+Lpc5xYDa/dRvU2gcfzDGQwysD78Ii00wVGdjA2hpYkCoobDxEgvr9CxRed1HxzAULWDjdzpt9rFXOTe1sTWLAfAxzX4ACF3FM3kvTRRQz+pDeSzAPhoq66Y2FWLgKD5OeQ2U/RhUXuJjl4+U5hQDab33rfNNYAPQANfAeIiBdUIgKoB4HU+LsNRxDgmmpYoB8PF3bbvL8h3Bvu4W+uJFALAWgi1YKY+vyy7WLgaEzxdrY/wd4ZjY3hVpPbOr3jVc2bYNIOmggI2+5V2jGADfPq5me0T4GwJ8vgthMKcYAJXxFZbO2Js7ff8PsYvhEAPrRvXCDmkcU+zrkOAlINSBbutUliwGgMbnp9EZLNhhzm8IQ96XMmBo8PKDw3vcIkHoeiyQcihiAPwsAdAH6Qhvoc4/xwdzoXr2gxFnFbAlssrQ198hBrrxPrymbdurN448vt9TjPT14SbmFgMSize0Pm1MP6aY5HRPbp6+kQS4Y9SUVQ5qbEeOQQwWia+b29hds59OS0nrWqjxEIhLFAOCPPky03iYVmYPf19OL4RSH8wFaan9+L+/r6mrn7WDbVSGHN96McBOer6++qDPIqCwU0J7Tn3EiZvc5fi7QthXPWvQ8X9nNTgHF3WVYRteDNAOc+pZn+PgrzWKAUiFImsw2A6c3SL9ORFdqH0OQfXBGQfKS5q/sahs7HZKfocsEOfzukE6TXa5kPn0wzmcnGQyWCZpp8OiGzY0ebZ1UBzpi0pM67eLXZ1NMIa0zJxYx5bGb7DX9Hx5aAfp3UJa5iGoc8Gu7hwEf3+9HUnrj1Md0pbU8fA8PS1bDrcckYd9QV59PXMCJedKENdp/zZ3Pcu2/z/uxNni+K4t+U7Lsg2Vk/aX5iEHndK55PY7BsqV+pdTWG/S1NVPN3X1LOsHOEeAmbQxbSaFXWBJbw4xACoXB2Epzb6PQb0o5vtft8cv32t72udyB/vJnQh25ip4MC1tjQRQ0Byqw2YevMKW1revc37yqhffK6He28rMYxMWHL3KFnCljUb4gdzfBdCgPPq7/2xb4+Tv77TXITkm2ueJPI71J48VVH+qrz7oszrJb2w+9gH+S+uZPQpYhPmmlhkDkQq23HpO7QGDy7lNXT3SpmHTfKZ574vqhfbn22Nan23oc8zmSnyWWM85aKagy+f8HQHNIUi8pshmZn39maLv6VHbnKg83NlrN1b1Lz52fbzqM2xoxavn3s4/iYHgMFEjYfBYe4cgKGdbeekMeO7MUZ68x8tz+66BIxfW5Fxg09c/4x6v+DxNIQKCi0H8ta21OKGpqx9s6uoMW3jIQVJfaKmzIbD5DTt/shcCBxulAqBNkAa7hTam2IDSZ0UUT/Qp9C/b1v8xQ/UnbmHykXjUH8YQndg6UENJ67eL0utdnUJbh8DfmUblDopXvjih7rk2i/A22w3vAzbFCDzv527/HFuk+XR7/n8nm23pSqPt71OQ1lUOpddryqZ65u6YY4F51PkgW3DGeppX2yMGRFxazwz4HJRzlr22i8AjTrQPhEfisy3tsfg73iGk9g4V/Jjb9/UhTWcuvOhltpM7/rNdH6XTVpkd06NdOJbH/w8JNmd5wY6CGgAAAABJRU5ErkJggg==';

// ─── Config ───────────────────────────────────────────────────────────────────

const SK     = 'plaat_deo_v1';         // clave legada (migración)
const SK_IDX = 'plaat_v1_idx';         // índice de IDs de obras
const SK_OBR = id => 'plaat_v1_o_' + id; // datos completos por obra

const RESPONSABLES = [
  'Sergi Castellar','Alex Pla','Ferran Sancho','Adriana de la Barrera',
  'Alex Pallares','Nuria Armengol','Paula Loaiza','Tatiana Acaro',
  'Angela Martin','Agnes Ademà','Roberto Fernandez',
];

const ESTADOS_OBRA = {
  proyecto:   { label: 'Proyecto',   bg: '#EEEDE7', color: '#52524E' },
  derribo:    { label: 'Derribo',    bg: '#FBE8DC', color: '#7A3310' },
  estructura: { label: 'Estructura', bg: '#FEF3DB', color: '#7C4A00' },
  obra_civil: { label: 'Obra Civil', bg: '#E3EEFB', color: '#1D4E89' },
  repasos:    { label: 'Repasos',    bg: '#F4ECFA', color: '#6C3483' },
  acabada:    { label: 'Acabada',    bg: '#E8F5E0', color: '#2D5E10' },
  paralizada: { label: 'Paralizada', bg: '#FDECEC', color: '#8A1F1F' },
};
// Fases "actives" (en construcció) a efectes dels resums/estadístiques del tauler —
// Proyecto encara no ha començat a construir-se i Acabada/Paralizada ja no estan en curs.
const FASES_OBRA_EN_CURSO = ['derribo', 'estructura', 'obra_civil', 'repasos'];
// Migració d'estats antics (eliminats a favor de les noves fases d'obra) — es normalitzen
// en llegir perquè les obres ja guardades a Supabase amb el valor antic es vegin bé de
// seguida; a més es reescriu el valor nou a Supabase en segon pla (veure migrarEstatsObra).
const MIGRACIO_ESTADOS_OBRA = { en_curso: 'estructura', pendiente: 'proyecto' };
function normalitzarEstatObra(estado) {
  return MIGRACIO_ESTADOS_OBRA[estado] || estado;
}

const ESTADOS_INSP = {
  pendiente:    { label: 'Pendiente',    bg: '#EEEDE7', color: '#52524E' },
  inspeccionado:{ label: 'Inspeccionado',bg: '#E8F5E0', color: '#2D5E10' },
  incidencia:   { label: 'Con incidencia',bg:'#FDECEC', color: '#8A1F1F' },
};

const uid      = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
const today    = () => new Date().toISOString().slice(0, 10);
// Normalitza text per a cerca: minúscules i sense accents, perquè "instal·lació" trobi "instalacio"
const normTxt  = s => (s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
// Formata una Date (creada amb aritmètica LOCAL, p.ex. new Date(iso+'T00:00:00') + setDate) a
// 'YYYY-MM-DD' sense passar per UTC — a diferència de toISOString(), que en fusos horaris UTC+
// (com Espanya) desplaça la data un dia enrere perquè converteix la mitjanit local a UTC.
const fmtDataLocal = d => `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
const fmtDate  = iso => iso ? new Date(iso).toLocaleDateString('es-ES', { day: '2-digit', month: 'short', year: 'numeric' }) : '—';
const fmtShort = iso => iso ? new Date(iso).toLocaleDateString('es-ES', { day: '2-digit', month: 'short' }) : '—';
const now      = () => new Date().toISOString();

// ─── CSS ──────────────────────────────────────────────────────────────────────

const CSS = `
@import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;500;600&display=swap');
/* Satoshi — tipografia real de plaat.es, autoallotjada (no depenem del seu servidor) */
@font-face { font-family: 'Satoshi'; font-style: normal; font-weight: 400; font-display: swap; src: url('/fonts/Satoshi-Regular.woff2') format('woff2'); }
@font-face { font-family: 'Satoshi'; font-style: normal; font-weight: 500; font-display: swap; src: url('/fonts/Satoshi-Medium.woff2') format('woff2'); }
@font-face { font-family: 'Satoshi'; font-style: normal; font-weight: 700; font-display: swap; src: url('/fonts/Satoshi-Bold.woff2') format('woff2'); }
*, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; -webkit-tap-highlight-color: transparent; }
/* Evita que cap element que sobresurti per 1-2px arrossegui tota la pàgina lateralment en mòbil */
html, body { overflow-x: hidden; max-width: 100vw; }
html { -webkit-text-size-adjust: 100%; }
body { font-family: 'Satoshi', -apple-system, BlinkMacSystemFont, sans-serif; background: #F7F6F3; color: #16160F; font-size: 14px; -webkit-font-smoothing: antialiased; text-rendering: optimizeLegibility; }
#root { overflow-x: hidden; max-width: 100vw; }
button, input, select, textarea { font-family: inherit; }
input, select, textarea {
  display: block; width: 100%; padding: 10px 13px;
  border: 1px solid #E6E4DD; border-radius: 3px;
  font-size: 14px; color: #16160F; background: #fff;
  outline: none; transition: border-color .18s ease, box-shadow .18s ease;
}
input::placeholder, textarea::placeholder { color: #B5B4AE; }
input:focus, select:focus, textarea:focus {
  border-color: #16160F; box-shadow: 0 0 0 3.5px rgba(20,20,15,.06);
}
textarea { resize: vertical; min-height: 72px; line-height: 1.5; }
/* iOS Safari fa zoom automàtic en qualsevol input amb font-size < 16px — ho evitem a tota la app */
@media (max-width: 768px) {
  input, select, textarea { font-size: 16px !important; }
  /* El "resize: vertical" natiu no es pot arrossegar amb el dit en mòbil — amaguem la nansa
     nativa (no funcional) perquè el component TA (veure més avall) hi posa la seva pròpia,
     sense bloquejar el zoom ni el pan de la pàgina com feia "touch-action: pan-y". */
  textarea { resize: none; }
}
/* Editor de text ric (negrita/cursiva/subrayado) de Notas y tareas — contentEditable amb
   mida automàtica segons el contingut, sense nansa de resize: evita el conflicte que feia
   que el quadre es "comprimís" en aplicar un format (el resize manual de <textarea> es
   perdia en re-renderitzar després de canviar l'estat des dels botons B/I/S). */
.rich-apunte {
  width: 100%; min-height: 70px; border: 1px solid #E6E4DD; border-radius: 3px;
  padding: 10px 13px; margin-bottom: 6px; font-size: 14px; line-height: 1.5; color: #16160F;
  background: #fff; outline: none; transition: border-color .18s ease, box-shadow .18s ease;
  white-space: pre-wrap; word-break: break-word;
}
.rich-apunte:focus { border-color: #16160F; box-shadow: 0 0 0 3.5px rgba(20,20,15,.06); }
.rich-apunte:empty:before { content: attr(data-placeholder); color: #B5B4AE; }
@media (max-width: 768px) {
  .rich-apunte { font-size: 16px !important; }
}
::-webkit-scrollbar { width: 4px; height: 4px; }
::-webkit-scrollbar-track { background: transparent; }
::-webkit-scrollbar-thumb { background: #D8D6CF; border-radius: 3px; }
/* ── Animaciones sutiles ─────────────────────────────── */
@keyframes fi    { from { opacity: 0; transform: translateY(5px); } to { opacity: 1; transform: none; } }
@keyframes pop   { from { opacity: 0; transform: scale(.97);     } to { opacity: 1; transform: none; } }
@keyframes sheet { from { transform: translateY(100%);          } to { transform: none; } }
@keyframes overlay { from { opacity: 0; } to { opacity: 1; } }
@keyframes spin  { to { transform: rotate(360deg); } }
@keyframes pulse { 0%,100% { opacity: 1; } 50% { opacity: .3; } }

.fade { animation: fi .22s ease both; }

/* Entrada escalonada de listas */
.list-in > * { animation: fi .28s ease both; }
.list-in > *:nth-child(1) { animation-delay: .03s; }
.list-in > *:nth-child(2) { animation-delay: .07s; }
.list-in > *:nth-child(3) { animation-delay: .11s; }
.list-in > *:nth-child(4) { animation-delay: .15s; }
.list-in > *:nth-child(5) { animation-delay: .19s; }
.list-in > *:nth-child(6) { animation-delay: .23s; }
.list-in > *:nth-child(7) { animation-delay: .27s; }
.list-in > *:nth-child(n+8) { animation-delay: .30s; }

.obra-card { transition: box-shadow .2s, transform .14s ease; cursor: pointer; }
.obra-card:hover  { box-shadow: 0 4px 20px rgba(0,0,0,0.1) !important; transform: translateY(-1px); }
.obra-card:active { transform: scale(.985); }

/* Realimentación al tocar */
.tap { transition: transform .14s ease, box-shadow .15s, border-color .15s; }
.tap:active { transform: scale(.98); }

/* Barras de progreso que se rellenan suave */
.bar-fill { transition: width .55s cubic-bezier(.3,.8,.3,1); }

/* Entrada de modales */
.modal-overlay { animation: overlay .2s ease both; }
.modal-in { animation: pop .22s cubic-bezier(.2,.8,.2,1) both; }
.sheet-in { animation: sheet .3s cubic-bezier(.2,.85,.25,1) both; }

@media (prefers-reduced-motion: reduce) {
  .fade, .list-in > *, .modal-in, .sheet-in, .modal-overlay { animation: none !important; }
  .obra-card:active, .tap:active { transform: none !important; }
  .auro, .login-card, .login-logo, .login-row, .stat-card, .shimmer-btn::after,
  .arch-grid, .arch-shape, .arch-dash, .scan, .spl-logo-wrap, .spl-logo-shine, .splash-sub, .splash-bar,
  .spl-particle,
  .dash-banner .arch-grid, .dash-banner-ring, .dash-beam, .dash-title { animation: none !important; }
}

/* ── Movimiento "notable pero profesional" ───────────────── */
@keyframes auroraMove {
  0%   { transform: translate(-8%, -6%) scale(1); }
  50%  { transform: translate(8%, 6%) scale(1.15); }
  100% { transform: translate(-8%, -6%) scale(1); }
}
@keyframes riseIn {
  from { opacity: 0; transform: translateY(18px); }
  to   { opacity: 1; transform: none; }
}
@keyframes logoIn {
  from { opacity: 0; transform: translateY(10px); letter-spacing: 0.32em; }
  to   { opacity: 1; transform: none; letter-spacing: 0.1em; }
}
@keyframes underlineGrow {
  from { width: 0; }
  to   { width: 38px; }
}
@keyframes shimmer {
  0%   { transform: translateX(-120%); }
  60%  { transform: translateX(120%); }
  100% { transform: translateX(120%); }
}
@keyframes countUp {
  from { opacity: 0; transform: translateY(8px) scale(.96); }
  to   { opacity: 1; transform: none; }
}

/* Aurora de fondo en login */
.login-bg { position: relative; overflow: hidden; }
.auro {
  position: absolute; border-radius: 50%; filter: blur(70px);
  pointer-events: none; will-change: transform;
}
.auro-1 { width: 460px; height: 460px; background: rgba(82,161,36,0.16);  top: -120px; left: -100px; animation: auroraMove 16s ease-in-out infinite; }
.auro-2 { width: 380px; height: 380px; background: rgba(120,120,255,0.10); bottom: -140px; right: -80px; animation: auroraMove 20s ease-in-out infinite reverse; }
.auro-3 { width: 300px; height: 300px; background: rgba(255,255,255,0.05); top: 40%; left: 55%; animation: auroraMove 24s ease-in-out infinite; }

.login-card  { animation: riseIn .5s cubic-bezier(.2,.8,.2,1) both; }
.login-logo  { animation: logoIn .7s cubic-bezier(.2,.8,.2,1) both; }
.login-underline { animation: underlineGrow .6s cubic-bezier(.2,.8,.2,1) .35s both; }
.login-row   { animation: riseIn .5s ease both; }
.login-row.r1 { animation-delay: .12s; }
.login-row.r2 { animation-delay: .20s; }
.login-row.r3 { animation-delay: .28s; }
.login-row.r4 { animation-delay: .36s; }

/* Botón con barrido de brillo al hover */
.shimmer-btn { position: relative; overflow: hidden; }
.shimmer-btn::after {
  content: ''; position: absolute; top: 0; left: 0; width: 100%; height: 100%;
  background: linear-gradient(110deg, transparent 30%, rgba(255,255,255,0.18) 50%, transparent 70%);
  transform: translateX(-120%);
}
.shimmer-btn:hover::after { animation: shimmer 1.1s ease; }

/* Tarjetas de estadística (tablero) con entrada y elevación */
.stat-card { animation: countUp .5s cubic-bezier(.2,.8,.2,1) both; transition: transform .18s ease, box-shadow .2s; }
.stat-card:hover { transform: translateY(-2px); box-shadow: 0 6px 22px rgba(0,0,0,0.08); }
.stat-card.s1 { animation-delay: .04s; }
.stat-card.s2 { animation-delay: .10s; }
.stat-card.s3 { animation-delay: .16s; }
.stat-card.s4 { animation-delay: .22s; }

/* ── Movimiento arquitectónico (login + splash) ──────────── */
@keyframes drift1 { 0%{transform:translate(0,0) rotate(0deg);} 50%{transform:translate(40px,-30px) rotate(8deg);} 100%{transform:translate(0,0) rotate(0deg);} }
@keyframes drift2 { 0%{transform:translate(0,0) rotate(0deg);} 50%{transform:translate(-50px,40px) rotate(-10deg);} 100%{transform:translate(0,0) rotate(0deg);} }
@keyframes drift3 { 0%{transform:translate(0,0) scale(1);} 50%{transform:translate(30px,30px) scale(1.1);} 100%{transform:translate(0,0) scale(1);} }
@keyframes dashFlow { to { stroke-dashoffset: -1000; } }
@keyframes rotateSlow { to { transform: rotate(360deg); } }
@keyframes rotateSlowRev { to { transform: rotate(-360deg); } }
@keyframes floatY { 0%{transform:translateY(0);} 50%{transform:translateY(-22px);} 100%{transform:translateY(0);} }
@keyframes gridPan { 0%{transform:translate(0,0);} 100%{transform:translate(56px,56px);} }
@keyframes pulseGlow { 0%,100%{opacity:.4;} 50%{opacity:.9;} }
@keyframes scanLine { 0%{transform:translateY(-100%);} 100%{transform:translateY(2000%);} }
@keyframes splLogoIn  { 0%{opacity:0;transform:scale(.82) translateY(14px);} 100%{opacity:1;transform:scale(1) translateY(0);} }
@keyframes splLogoShine { 0%{background-position:-150% 0;} 100%{background-position:150% 0;} }
@keyframes splashSub  { 0%{opacity:0;transform:translateY(14px);} 100%{opacity:.85;transform:none;} }
@keyframes splashOut  { 0%{opacity:1;} 100%{opacity:0;visibility:hidden;} }
@keyframes barGrow { from{width:0;} to{width:120px;} }
@keyframes blueprintIn { from{opacity:0;stroke-dashoffset:1200;} to{opacity:1;stroke-dashoffset:0;} }

/* Malla técnica de fondo que se desplaza */
.arch-grid {
  position: absolute; inset: -60px; pointer-events: none;
  background-image: linear-gradient(rgba(255,255,255,0.04) 1px, transparent 1px),
                    linear-gradient(90deg, rgba(255,255,255,0.04) 1px, transparent 1px);
  background-size: 56px 56px;
  animation: gridPan 9s linear infinite;
}
/* Formas geométricas (planos/contornos) flotando */
.arch-shape { position: absolute; pointer-events: none; will-change: transform; transform: translateZ(0); }
.arch-line  { stroke: rgba(255,255,255,0.10); fill: none; }
.arch-line-accent { stroke: rgba(138,168,138,0.32); fill: none; }
.arch-dash {
  stroke-dasharray: 8 10; animation: dashFlow 24s linear infinite;
}
/* Línea de escaneo tipo plano */
.scan { position:absolute; left:0; right:0; height:1px; background:linear-gradient(90deg, transparent, rgba(138,168,138,0.5), transparent); animation: scanLine 7s linear infinite; }

/* Splash de bienvenida */
.splash-wrap { position: fixed; inset: 0; z-index: 99998; display: flex; flex-direction: column; align-items: center; justify-content: center; background: #0E0E0C; overflow: hidden; }
.splash-wrap.out { animation: splashOut .5s cubic-bezier(.4,0,.2,1) forwards; }
/* Logo central: entra amb un fade+scale i després un brillo el recorre un cop, retallat a la seva pròpia forma via mask-image */
.spl-logo-wrap { position: relative; display: inline-block; animation: splLogoIn .7s cubic-bezier(.2,.8,.2,1) both; filter: drop-shadow(0 4px 40px rgba(138,168,138,0.35)); }
.spl-logo-img { height: 58px; width: auto; display: block; }
.spl-logo-shine {
  position: absolute; inset: 0;
  background: linear-gradient(100deg, transparent 35%, rgba(255,255,255,.95) 50%, transparent 65%);
  background-repeat: no-repeat; background-size: 250% 100%; background-position: -150% 0;
  -webkit-mask-repeat: no-repeat; mask-repeat: no-repeat;
  -webkit-mask-size: contain; mask-size: contain;
  -webkit-mask-position: center; mask-position: center;
  mix-blend-mode: screen;
  animation: splLogoShine 1.1s ease-in-out .55s 1 both;
}
.splash-sub  { font-size: 12px; letter-spacing: .26em; color: rgba(255,255,255,0.6); margin-top: 18px; animation: splashSub .7s ease .85s both; }
.splash-bar  { height: 3px; background: linear-gradient(90deg, transparent, #C9C9C4, #F2F1ED, #C9C9C4, transparent); border-radius: 2px; margin-top: 22px; animation: barGrow 1s cubic-bezier(.2,.8,.2,1) .5s both, barPulse 1.6s ease-in-out 1.5s infinite; }

@keyframes barPulse { 0%,100%{box-shadow:0 0 8px rgba(255,255,255,0.35);} 50%{box-shadow:0 0 22px rgba(255,255,255,0.8);} }
@keyframes particleRise { 0%{transform:translateY(0) scale(1);opacity:0;} 10%{opacity:1;} 90%{opacity:1;} 100%{transform:translateY(-110vh) scale(.4);opacity:0;} }
@keyframes sweepBeam { 0%{transform:translateX(-60vw) rotate(12deg);opacity:0;} 20%{opacity:.5;} 80%{opacity:.5;} 100%{transform:translateX(60vw) rotate(12deg);opacity:0;} }
@keyframes textGlitch { 0%,100%{opacity:1;} 50%{opacity:.85;} }

/* Partícules ascendents — reaprofitades a la pantalla del mapa 3D d'obres */
.spl-particle { position:absolute; width:3px; height:3px; border-radius:50%; background:rgba(138,168,138,0.7); bottom:-10px; will-change:transform; }

/* ── Banner del tablero (sutil) ───────────────────────────── */
.dash-banner { position: relative; overflow: hidden; background: linear-gradient(120deg, #1A1A17 0%, #232320 100%); }
.dash-banner .arch-grid { inset: -40px; background-size: 44px 44px; opacity: .55; will-change: transform; transform: translateZ(0); }
.dash-banner-ring { position:absolute; border:1px solid rgba(138,168,138,0.22); border-radius:50%; pointer-events:none; will-change: transform; transform: translateZ(0); }
.db-r1 { width:160px; height:160px; right:-40px; top:-70px; animation: floatY 9s ease-in-out infinite; }
.db-r2 { width:90px;  height:90px;  right:40px;  bottom:-50px; animation: floatY 7s ease-in-out infinite reverse; }
.dash-beam { position:absolute; top:0; bottom:0; width:80px; background:linear-gradient(90deg, transparent, rgba(138,168,138,0.10), transparent); animation: sweepBeam 6s ease-in-out infinite; will-change: transform; }
.dash-title { animation: riseIn .5s cubic-bezier(.2,.8,.2,1) both; }

/* En móvil: banner estático (sin animación permanente) para evitar lag */
@media (max-width: 760px) {
  .dash-banner .arch-grid, .dash-banner-ring, .dash-beam { animation: none !important; }
}



.hov-nav:hover { background: #ECEAE4 !important; }
.hov-row:hover   { background: #F9F8F5 !important; }
.hov-chip:hover  { background: #ECEAE4 !important; }
/* Chips accionables del tauler — deixen clar que es pot clicar/editar */
.chip-link { transition: transform .12s, box-shadow .12s, filter .12s; }
.chip-link:hover { transform: translateY(-1px); filter: brightness(0.95); box-shadow: 0 2px 6px rgba(0,0,0,0.08); }
.dia-toggle { transition: transform .12s, box-shadow .12s; }
.dia-toggle:hover { transform: scale(1.15); box-shadow: 0 2px 5px rgba(0,0,0,0.18); }
.no-scrollbar::-webkit-scrollbar { display: none; height: 0; }
.no-scrollbar { -ms-overflow-style: none; scrollbar-width: none; }

/* ── Mapa 3D d'obres: recoloració nocturna del mapa real + pins amb feix i pulsació ── */
.plaat-mapa3d canvas.maplibregl-canvas { filter: brightness(.6) contrast(1.28) saturate(1.35) hue-rotate(-6deg); }
@keyframes pinPulse { 0%,100% { transform: scale(1); opacity: .55; } 50% { transform: scale(1.9); opacity: 0; } }
@keyframes beamFlicker { 0%,100% { opacity: .55; } 50% { opacity: .85; } }
.plaat-pin { position: relative; width: 16px; height: 16px; }
.plaat-pin .core { position: absolute; inset: 0; border-radius: 50%; border: 2.5px solid #fff; box-shadow: 0 2px 6px rgba(0,0,0,.4); }
.plaat-pin .ring { position: absolute; inset: 0; border-radius: 50%; animation: pinPulse 1.8s ease-out infinite; }
.plaat-pin .beam { position: absolute; left: 50%; bottom: 100%; width: 2px; height: 46px; transform: translateX(-50%); background: linear-gradient(to top, currentColor, transparent); animation: beamFlicker 2.4s ease-in-out infinite; pointer-events: none; }
@media (prefers-reduced-motion: reduce) {
  .plaat-pin .ring, .plaat-pin .beam { animation: none !important; }
}

/* ── Motiu "plànol tècnic": cantonades retallades en lloc de simple border-radius,
   per a les targetes principals del Control de formigó ── */
.plano-frame { clip-path: polygon(10px 0, 100% 0, 100% calc(100% - 10px), calc(100% - 10px) 100%, 0 100%, 0 10px); }

/* ── Segell discret quan un lot arriba al 100% de series amb acta ── */
@keyframes stampIn { 0% { opacity: 0; transform: scale(.4) rotate(-14deg); } 60% { opacity: 1; transform: scale(1.12) rotate(-14deg); } 100% { opacity: 1; transform: scale(1) rotate(-14deg); } }
.lote-stamp { display: inline-flex; animation: stampIn .32s cubic-bezier(.2,.8,.2,1) both; }
@media (prefers-reduced-motion: reduce) { .lote-stamp { animation: none !important; } }
`;

// Detecta móvil: pantalla estrecha Y en vertical. En horizontal usa la interfaz de ordenador.
function useIsMobile() {
  const calc = () => typeof window !== 'undefined' && window.innerWidth < 760;
  const [m, setM] = useState(calc);
  useEffect(() => {
    // resize: respuesta inmediata
    const onResize = () => setM(calc());
    // orientationchange en iOS dispara antes de que cambien las dimensiones
    // esperamos 300ms para leer el ancho real
    const onOrient = () => setTimeout(() => setM(calc()), 300);
    window.addEventListener('resize', onResize);
    window.addEventListener('orientationchange', onOrient);
    return () => {
      window.removeEventListener('resize', onResize);
      window.removeEventListener('orientationchange', onOrient);
    };
  }, []);
  return m;
}

// Esborranys de text a localStorage: si el mòbil apaga la pantalla, canvia de pestanya o passa
// molta estona en segon pla, el sistema operatiu pot matar la pàgina i, en tornar-hi, es
// recarrega des de zero — es perd tot l'estat de React que encara no s'hagués desat. Els
// formularis curts (afegir un comentari, editar un text...) només viuen en estat local fins que
// es prem "Desar", així que sense això el text s'esborraria sense remei.
function llegirEsborrany(key) {
  try { return window.localStorage.getItem(`esborrany:${key}`); } catch { return null; }
}
function desarEsborrany(key, valor) {
  try {
    if (valor) window.localStorage.setItem(`esborrany:${key}`, valor);
    else window.localStorage.removeItem(`esborrany:${key}`);
  } catch {}
}
function esborrarEsborrany(key) {
  try { window.localStorage.removeItem(`esborrany:${key}`); } catch {}
}

// Com useState, però desa l'esborrany a localStorage mentre s'escriu (vegeu més amunt) i el
// recupera automàticament en muntar-se o en canviar `key` (p.ex. comences a editar una altra
// entrada dins del mateix component). `key` identifica de forma única aquest esborrany (p.ex.
// incloent l'id de l'obra i de l'entitat que s'edita); si `key` és null/buit no es desa res.
function useDraftState(key, initial) {
  const [value, setValue] = useState(() => {
    if (!key) return initial;
    const desat = llegirEsborrany(key);
    return desat !== null ? desat : initial;
  });
  const keyRef = useRef(key);
  useEffect(() => {
    if (keyRef.current === key) return;
    keyRef.current = key;
    const desat = key ? llegirEsborrany(key) : null;
    setValue(desat !== null ? desat : initial);
    // Només quan canvia la key — `initial` es llegeix del tancament d'aquest mateix render,
    // no cal que sigui una dependència.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [key]);
  function set(v) {
    setValue(v);
    if (key) desarEsborrany(key, v);
  }
  function clear() {
    if (key) esborrarEsborrany(key);
  }
  return [value, set, clear];
}

// ─── Átomos ───────────────────────────────────────────────────────────────────

// Color de acento propio de PLAAT — el mismo verd musgo que ya usaba el anell del
// "dash-banner" (rgba(138,168,138)), ara tambe disponible com a accent d'interacció
// (pestanyes actives, focus, detalls) perquè la resta de la UI no sigui nomes gris/negre
// amb semàfor d'estat.
// Paleta de marca real de plaat.es (extreta del kit global d'Elementor del seu web):
// negre pur com a accent interactiu, gris fred com a secundari, i un préssec/albercoc
// (#FFBC7D) com a toc de color propi — a la seva web només l'usen amb compta-gotes
// (la transició de pàgina), així que aquí també el reservem per a detalls puntuals.
const ACCENT = '#16160F';
const ACCENT_SOFT = '#FFF1E0';
const ACCENT_WARM = '#FFBC7D';

// Set d'icones de línia pròpies (paths reals de Lucide, llicència ISC) — substitueixen els
// emojis solts que feien que la interfície semblés genèrica. Un sol component reutilitzable,
// mateix gruix de traç a tota l'app.
const ICON_PATHS = {
  doc: '<path d="M6 22a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h8a2.4 2.4 0 0 1 1.704.706l3.588 3.588A2.4 2.4 0 0 1 20 8v12a2 2 0 0 1-2 2z"/><path d="M14 2v5a1 1 0 0 0 1 1h5"/><path d="M10 9H8"/><path d="M16 13H8"/><path d="M16 17H8"/>',
  edit: '<path d="M21.174 6.812a1 1 0 0 0-3.986-3.987L3.842 16.174a2 2 0 0 0-.5.83l-1.321 4.352a.5.5 0 0 0 .623.622l4.353-1.32a2 2 0 0 0 .83-.497z"/><path d="m15 5 4 4"/>',
  warning: '<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3"/><path d="M12 9v4"/><path d="M12 17h.01"/>',
  attach: '<path d="m16 6-8.414 8.586a2 2 0 0 0 2.829 2.829l8.414-8.586a4 4 0 1 0-5.657-5.657l-8.379 8.551a6 6 0 1 0 8.485 8.485l8.379-8.551"/>',
  clipboard: '<rect width="8" height="4" x="8" y="2" rx="1" ry="1"/><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/><path d="M12 11h4"/><path d="M12 16h4"/><path d="M8 11h.01"/><path d="M8 16h.01"/>',
  chevronRight: '<path d="m9 18 6-6-6-6"/>',
  chevronDown: '<path d="m6 9 6 6 6-6"/>',
  done: '<circle cx="12" cy="12" r="10"/><path d="m16 9-5.5 5.5L8 12"/>',
  note: '<path d="M13.4 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-7.4"/><path d="M2 6h4"/><path d="M2 10h4"/><path d="M2 14h4"/><path d="M2 18h4"/><path d="M21.378 5.626a1 1 0 1 0-3.004-3.004l-5.01 5.012a2 2 0 0 0-.506.854l-.837 2.87a.5.5 0 0 0 .62.62l2.87-.837a2 2 0 0 0 .854-.506z"/>',
  clock: '<circle cx="12" cy="13" r="8"/><path d="M12 9v4l2 2"/><path d="M5 3 2 6"/><path d="m22 6-3-3"/><path d="M6.38 18.7 4 21"/><path d="M17.64 18.67 20 21"/>',
  calendar: '<path d="M8 2v3"/><path d="M16 2v3"/><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18"/>',
  folder: '<path d="m6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.54 6a2 2 0 0 1-1.95 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2"/>',
  cloud: '<path d="M17.5 19H9a7 7 0 1 1 6.71-9h1.79a4.5 4.5 0 1 1 0 9Z"/>',
  crown: '<path d="M11.562 3.266a.5.5 0 0 1 .876 0L15.39 8.87a1 1 0 0 0 1.516.294L21.183 5.5a.5.5 0 0 1 .798.519l-2.834 10.246a1 1 0 0 1-.956.734H5.81a1 1 0 0 1-.957-.734L2.02 6.02a.5.5 0 0 1 .798-.519l4.276 3.664a1 1 0 0 0 1.516-.294z"/><path d="M5 21h14"/>',
  save: '<path d="M15.2 3a2 2 0 0 1 1.4.6l3.8 3.8a2 2 0 0 1 .6 1.4V19a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/><path d="M17 21v-7a1 1 0 0 0-1-1H8a1 1 0 0 0-1 1v7"/><path d="M7 3v4a1 1 0 0 0 1 1h7"/>',
  checkSquare: '<rect width="18" height="18" x="3" y="3" rx="2"/><path d="m16 9-5.5 5.5L8 12"/>',
  comment: '<path d="M2.992 16.342a2 2 0 0 1 .094 1.167l-1.065 3.29a1 1 0 0 0 1.236 1.168l3.413-.998a2 2 0 0 1 1.099.092 10 10 0 1 0-4.777-4.719"/>',
  flask: '<path d="M14 2v6a2 2 0 0 0 .245.96l5.51 10.08A2 2 0 0 1 18 22H6a2 2 0 0 1-1.755-2.96l5.51-10.08A2 2 0 0 0 10 8V2"/><path d="M6.453 15h11.094"/><path d="M8.5 2h7"/>',
  ruler: '<path d="M21.3 15.3a2.4 2.4 0 0 1 0 3.4l-2.6 2.6a2.4 2.4 0 0 1-3.4 0L2.7 8.7a2.41 2.41 0 0 1 0-3.4l2.6-2.6a2.41 2.41 0 0 1 3.4 0Z"/><path d="m14.5 12.5 2-2"/><path d="m11.5 9.5 2-2"/><path d="m8.5 6.5 2-2"/><path d="m17.5 15.5 2-2"/>',
  brick: '<rect width="18" height="18" x="3" y="3" rx="2"/><path d="M12 9v6"/><path d="M16 15v6"/><path d="M16 3v6"/><path d="M3 15h18"/><path d="M3 9h18"/><path d="M8 15v6"/><path d="M8 3v6"/>',
  hourglass: '<path d="M5 22h14"/><path d="M5 2h14"/><path d="M17 22v-4.172a2 2 0 0 0-.586-1.414L12 12l-4.414 4.414A2 2 0 0 0 7 17.828V22"/><path d="M7 2v4.172a2 2 0 0 0 .586 1.414L12 12l4.414-4.414A2 2 0 0 0 17 6.172V2"/>',
  download: '<path d="M12 15V3"/><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="m7 10 5 5 5-5"/>',
  pin: '<path d="M20 10c0 4.993-5.539 10.193-7.399 11.799a1 1 0 0 1-1.202 0C9.539 20.193 4 14.993 4 10a8 8 0 0 1 16 0"/><circle cx="12" cy="10" r="3"/>',
  sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2"/><path d="M12 20v2"/><path d="m4.93 4.93 1.41 1.41"/><path d="m17.66 17.66 1.41 1.41"/><path d="M2 12h2"/><path d="M20 12h2"/><path d="m6.34 17.66-1.41 1.41"/><path d="m19.07 4.93-1.41 1.41"/>',
  rain: '<path d="M4 14.899A7 7 0 1 1 15.71 8h1.79a4.5 4.5 0 0 1 2.5 8.242"/><path d="M16 14v6"/><path d="M8 14v6"/><path d="M12 16v6"/>',
  search: '<path d="m21 21-4.34-4.34"/><circle cx="11" cy="11" r="8"/>',
  people: '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><path d="M16 3.128a4 4 0 0 1 0 7.744"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><circle cx="9" cy="7" r="4"/>',
  refresh: '<path d="M3 12a9 9 0 0 1 9-9 9.75 9.75 0 0 1 6.74 2.74L21 8"/><path d="M21 3v5h-5"/><path d="M21 12a9 9 0 0 1-9 9 9.75 9.75 0 0 1-6.74-2.74L3 16"/><path d="M8 16H3v5"/>',
  map: '<path d="M14.106 5.553a2 2 0 0 0 1.788 0l3.659-1.83A1 1 0 0 1 21 4.619v12.764a1 1 0 0 1-.553.894l-4.553 2.277a2 2 0 0 1-1.788 0l-4.212-2.106a2 2 0 0 0-1.788 0l-3.659 1.83A1 1 0 0 1 3 19.381V6.618a1 1 0 0 1 .553-.894l4.553-2.277a2 2 0 0 1 1.788 0z"/><path d="M15 5.764v15"/><path d="M9 3.236v15"/>',
  link: '<path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/>',
  camera: '<path d="M13.997 4a2 2 0 0 1 1.76 1.05l.486.9A2 2 0 0 0 18.003 7H20a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V9a2 2 0 0 1 2-2h1.997a2 2 0 0 0 1.759-1.048l.489-.904A2 2 0 0 1 10.004 4z"/><circle cx="12" cy="13" r="3"/>',
  check: '<path d="M20 6 9 17l-5-5"/>',
  close: '<path d="M18 6 6 18"/><path d="m6 6 12 12"/>',
  eye: '<path d="M2.062 12.348a1 1 0 0 1 0-.696 10.75 10.75 0 0 1 19.876 0 1 1 0 0 1 0 .696 10.75 10.75 0 0 1-19.876 0"/><circle cx="12" cy="12" r="3"/>',
  eyeOff: '<path d="M10.733 5.076a10.744 10.744 0 0 1 11.205 6.575 1 1 0 0 1 0 .696 10.747 10.747 0 0 1-1.444 2.49"/><path d="M14.084 14.158a3 3 0 0 1-4.242-4.242"/><path d="M17.479 17.499a10.75 10.75 0 0 1-15.417-5.151 1 1 0 0 1 0-.696 10.75 10.75 0 0 1 4.446-5.143"/><path d="m2 2 20 20"/>',
  sort: '<path d="m21 16-4 4-4-4"/><path d="M17 20V4"/><path d="m3 8 4-4 4 4"/><path d="M7 4v16"/>',
};

function Icon({ name, size = 15, strokeWidth = 1.75, style, className, ...rest }) {
  const d = ICON_PATHS[name];
  if (!d) return null;
  return (
    <svg className={className} width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor"
      strokeWidth={strokeWidth} strokeLinecap="round" strokeLinejoin="round"
      style={{ display: 'inline-block', verticalAlign: '-3px', flexShrink: 0, ...style }}
      dangerouslySetInnerHTML={{ __html: d }} {...rest} />
  );
}

function Pill({ label, bg, color }) {
  return <span style={{ fontSize: 11, padding: '2px 9px', borderRadius: 20, fontWeight: 500, background: bg, color, whiteSpace: 'nowrap' }}>{label}</span>;
}

function Btn({ children, onClick, primary, sm, danger, ghost, disabled, full }) {
  const base = {
    display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 5,
    padding: sm ? '6px 13px' : '9px 17px', borderRadius: 3, border: '1.5px solid',
    cursor: disabled ? 'not-allowed' : 'pointer', fontSize: 13, fontWeight: 600,
    transition: 'opacity .15s, transform .12s ease', opacity: disabled ? 0.45 : 1, width: full ? '100%' : 'auto',
    letterSpacing: '0.01em',
  };
  const style = primary ? { ...base, background: '#16160F', color: '#fff', borderColor: '#16160F' }
    : danger  ? { ...base, background: '#FDECEC', color: '#8A1F1F', borderColor: '#F9CACA' }
    : ghost   ? { ...base, background: 'transparent', color: '#6B6B66', borderColor: 'transparent' }
    : { ...base, background: 'transparent', color: '#16160F', borderColor: '#E6E4DD' };
  return <button className="tap" style={style} onClick={disabled ? undefined : onClick}>{children}</button>;
}

function ConfirmMini({ titulo, texto, onSi, onNo }) {
  return createPortal(
    <div style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.25)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 99999, backdropFilter: 'blur(3px)' }}
      onClick={e => { if (e.target === e.currentTarget) onNo(); }}>
      <div className="modal-in fade" style={{ background: '#fff', borderRadius: 14, width: 340, maxWidth: '92vw', padding: 20, border: '1px solid #E0DFD9', boxShadow: '0 16px 48px rgba(0,0,0,.15)' }}>
        <div style={{ fontSize: 14, fontWeight: 600, color: '#141412', marginBottom: 8 }}>{titulo || '¿Eliminar?'}</div>
        <div style={{ fontSize: 13, color: '#52524E', lineHeight: 1.55, marginBottom: 18 }}>{texto || 'Esta acción no se puede deshacer.'}</div>
        <div style={{ display: 'flex', gap: 8 }}>
          <Btn full onClick={onNo}>Cancelar</Btn>
          <Btn full danger onClick={onSi}>Eliminar</Btn>
        </div>
      </div>
    </div>,
    document.body
  );
}

// ── Selector d'ubicació al mapa (Leaflet, carregat dinàmicament) ─────────────
function MapaClimaModal({ latInicial, lonInicial, onConfirmar, onCancelar }) {
  const mapRef = useRef(null);
  const mapInstance = useRef(null);
  const markerRef = useRef(null);
  const [carregant, setCarregant] = useState(true);
  const [seleccio, setSeleccio] = useState(
    latInicial !== undefined && lonInicial !== undefined
      ? { lat: latInicial, lon: lonInicial }
      : { lat: 41.3874, lon: 2.1686 } // Barcelona per defecte
  );

  useEffect(() => {
    let cancelat = false;
    async function carregarLeaflet() {
      if (!window.L) {
        await new Promise((res, rej) => {
          const link = document.createElement('link');
          link.rel = 'stylesheet';
          link.href = 'https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css';
          document.head.appendChild(link);
          const s = document.createElement('script');
          s.src = 'https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js';
          s.onload = res; s.onerror = () => rej(new Error('No es pot carregar el mapa'));
          document.head.appendChild(s);
        });
      }
      if (cancelat || !mapRef.current) return;
      const L = window.L;
      const map = L.map(mapRef.current).setView([seleccio.lat, seleccio.lon], 15);
      L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', {
        attribution: '© OpenStreetMap',
        maxZoom: 19,
      }).addTo(map);
      // Icona pròpia (SVG) — evita el problema clàssic de rutes d'imatge trencades del marcador per defecte de Leaflet via CDN
      const iconaPin = L.divIcon({
        className: 'plaat-map-pin',
        html: `<svg width="30" height="42" viewBox="0 0 30 42" xmlns="http://www.w3.org/2000/svg">
          <path d="M15 0C6.7 0 0 6.7 0 15c0 10.5 15 27 15 27s15-16.5 15-27C30 6.7 23.3 0 15 0z" fill="#18180F"/>
          <circle cx="15" cy="15" r="6" fill="#fff"/>
        </svg>`,
        iconSize: [30, 42],
        iconAnchor: [15, 42],
      });
      const marker = L.marker([seleccio.lat, seleccio.lon], { draggable: true, icon: iconaPin }).addTo(map);
      marker.on('dragend', () => {
        const p = marker.getLatLng();
        setSeleccio({ lat: p.lat, lon: p.lng });
      });
      map.on('click', (e) => {
        marker.setLatLng(e.latlng);
        setSeleccio({ lat: e.latlng.lat, lon: e.latlng.lng });
      });
      mapInstance.current = map;
      markerRef.current = marker;
      setCarregant(false);
      setTimeout(() => map.invalidateSize(), 100);
    }
    carregarLeaflet();
    return () => {
      cancelat = true;
      if (mapInstance.current) { mapInstance.current.remove(); mapInstance.current = null; }
    };
    // eslint-disable-next-line
  }, []);

  return (
    <Modal title="Marca la ubicación de la obra" onClose={onCancelar} footer={
      <>
        <Btn onClick={onCancelar}>Cancelar</Btn>
        <Btn primary onClick={() => onConfirmar(seleccio.lat, seleccio.lon)}>Confirmar ubicación</Btn>
      </>
    }>
      <p style={{ fontSize: 12.5, color: '#6B6B66', marginBottom: 10 }}>
        Haz clic en el mapa o arrastra el marcador hasta la posición exacta de la obra. Esta ubicación se usará para obtener el clima real.
      </p>
      <div style={{ position: 'relative', width: '100%', height: 340, borderRadius: 10, overflow: 'hidden', background: '#F0EFEA' }}>
        {carregant && (
          <div style={{ position: 'absolute', inset: 0, display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 12.5, color: '#9B9B97' }}>
            Cargando mapa…
          </div>
        )}
        <div ref={mapRef} style={{ width: '100%', height: '100%' }} />
      </div>
      <div style={{ ...{ fontVariantNumeric: 'tabular-nums' }, fontSize: 11.5, color: '#9B9B97', marginTop: 8, textAlign: 'center' }}>
        {seleccio.lat.toFixed(5)}, {seleccio.lon.toFixed(5)}
      </div>
    </Modal>
  );
}

// ── Mapa 3D de totes les obres (MapLibre GL JS + OpenFreeMap, sense clau ni compte) ──
function MapaObrasModal({ obras, onClose, onSelectObra, onUpdateObra }) {
  const mapRef = useRef(null);
  const mapInstance = useRef(null);
  const markersRef = useRef({});
  const interactuat = useRef(false); // true en el moment que l'usuari toca el mapa — a partir d'aquí mai se li torna a moure la càmera sol
  const [cargando, setCargando] = useState(true);
  const [errorMapa, setErrorMapa] = useState('');
  const [obraSel, setObraSel] = useState(null);
  const [progreso, setProgreso] = useState({ hecho: 0, total: 0 });
  const [recalculando, setRecalculando] = useState(false);

  async function geocodificar(direccion) {
    // countrycodes=es: sense això, una adreça ambigua o amb un carrer que es repeteix en
    // altres països pot acabar retornant (amb limit=1, el primer resultat "que sigui") un punt
    // fora d'Espanya o en zona marítima — es van veure obres apareixent literalment dins del mar.
    const url = `https://nominatim.openstreetmap.org/search?format=json&limit=1&countrycodes=es&q=${encodeURIComponent(direccion)}`;
    const res = await fetch(url);
    const data = await res.json();
    if (!data?.[0]) return null;
    return { lat: parseFloat(data[0].lat), lon: parseFloat(data[0].lon) };
  }

  function crearPinEl(color, obra, fallback) {
    const el = document.createElement('div');
    el.className = 'plaat-pin';
    el.title = obra.nombre;
    el.style.cursor = 'pointer';
    el.innerHTML = fallback
      ? `<span class="ring" style="background:${color}"></span>
         <span class="core" style="background:#6B6B66;border-style:dashed;display:flex;align-items:center;justify-content:center;font-size:9px;color:#fff;font-weight:700;">?</span>`
      : `<span class="ring" style="background:${color}"></span>
         <span class="core" style="background:${color}"></span>
         <span class="beam" style="background:linear-gradient(to top, ${color}, transparent)"></span>`;
    el.addEventListener('click', () => setObraSel(obra));
    return el;
  }

  // Punt base per repartir les obres sense direcció localitzable — Barcelona amb una mica de dispersió
  function puntFallback(i) {
    const ang = i * 2.399963; // angle auri: reparteix els punts sense que quedin en línia
    const r = 0.012 + (i % 4) * 0.006;
    return { lat: 41.3874 + Math.sin(ang) * r, lon: 2.1686 + Math.cos(ang) * r };
  }

  // Abans es cridava map.easeTo() un cop PER OBRA mentre es col·locaven (per anar ensenyant
  // zoom progressivament). El problema: geocodificar respecta 1 petició/segon, així que amb
  // obres sense coordenades ja desades el bucle trigava segons sencers — i cada iteració
  // tornava a robar la càmera a l'usuari si mentrestant havia fet zoom o arrossegat, donant
  // la sensació de "s'obre en un lloc random" / "els pins es mouen soles" / "tot es desordena".
  // Ara: NOMÉS es mou la càmera un cop, al final (fitBounds), i només si l'usuari encara no
  // ha tocat el mapa — mai se li roba el control un cop ha començat a interactuar.
  async function colocarMarcadores(map, listaObras = obras) {
    const maplibregl = window.maplibregl;
    const bounds = new maplibregl.LngLatBounds();
    let huboFallback = 0;
    // TOTES les obres, tinguin o no direcció — cap es queda fora del mapa
    setProgreso({ hecho: 0, total: listaObras.length });

    for (let i = 0; i < listaObras.length; i++) {
      const obra = listaObras[i];
      let coords = (obra.geoLat !== undefined && obra.geoLat !== null && obra.geoLon !== undefined)
        ? { lat: obra.geoLat, lon: obra.geoLon } : null;
      let fallback = obra.geoLat === null; // ja es va intentar abans i va fallar — no tornar a picar l'API
      if (!coords && !fallback && obra.direccion) {
        try {
          coords = await geocodificar(obra.direccion + ', España');
          if (coords) onUpdateObra?.({ ...obra, geoLat: coords.lat, geoLon: coords.lon });
          else { fallback = true; onUpdateObra?.({ ...obra, geoLat: null, geoLon: null }); }
          // Respecta el límit d'1 petició/segon de Nominatim (servei gratuït sense clau)
          await new Promise(r => setTimeout(r, 1000));
        } catch (e) { console.warn('No se pudo geocodificar', obra.nombre, e); fallback = true; }
      }
      if (!coords) { coords = puntFallback(huboFallback); huboFallback++; fallback = true; }

      bounds.extend([coords.lon, coords.lat]);
      const accent = STATUS_ACCENT[obra.estado] || STATUS_ACCENT.proyecto;
      const marker = new maplibregl.Marker({ element: crearPinEl(accent, obra, fallback) })
        .setLngLat([coords.lon, coords.lat]).addTo(map);
      markersRef.current[obra.id] = marker;
      setProgreso(p => ({ ...p, hecho: p.hecho + 1 }));
    }

    // Un sol ajust final de càmera, amb TOTES les obres ja col·locades — mai un per obra.
    // Si les obres estan molt disperses el zoom pot quedar per sota de 14 (sense edificis 3D
    // extruïts), però és preferible a forçar un zoom que deixi obres fora de quadre o que
    // "robi" la càmera repetidament mentre encara s'estan col·locant els pins.
    if (!interactuat.current && !bounds.isEmpty()) {
      map.fitBounds(bounds, { padding: 90, maxZoom: 16, pitch: 58, bearing: -14, duration: 1200 });
    }
  }

  // Força tornar a geocodificar TOTES les obres, ignorant qualsevol geoLat/geoLon ja desat
  // (encara que s'hagués desat com a "null" = fallback). Útil si les coordenades es van
  // desar malament en algun moment anterior i han quedat congelades en cache per sempre.
  async function recalcularUbicaciones() {
    if (!mapInstance.current || recalculando) return;
    setRecalculando(true);
    Object.values(markersRef.current).forEach(m => m.remove());
    markersRef.current = {};
    interactuat.current = false; // acció explícita de l'usuari: sí que pot tornar a ajustar la càmera
    const obrasNetes = obras.map(o => ({ ...o, geoLat: undefined, geoLon: undefined }));
    obrasNetes.forEach(o => onUpdateObra?.(o));
    await colocarMarcadores(mapInstance.current, obrasNetes);
    setRecalculando(false);
  }

  useEffect(() => {
    let cancelat = false;
    async function cargarMapa() {
      if (!window.maplibregl) {
        try {
          await new Promise((res, rej) => {
            const link = document.createElement('link');
            link.rel = 'stylesheet';
            link.href = 'https://cdn.jsdelivr.net/npm/maplibre-gl@3.6.2/dist/maplibre-gl.css';
            document.head.appendChild(link);
            const s = document.createElement('script');
            s.src = 'https://cdn.jsdelivr.net/npm/maplibre-gl@3.6.2/dist/maplibre-gl.js';
            s.onload = res; s.onerror = () => rej(new Error('No se pudo cargar el motor del mapa'));
            document.head.appendChild(s);
          });
        } catch (e) { if (!cancelat) setErrorMapa(e.message); return; }
      }
      if (cancelat || !mapRef.current) return;
      const maplibregl = window.maplibregl;
      const map = new maplibregl.Map({
        container: mapRef.current,
        style: 'https://tiles.openfreemap.org/styles/liberty',
        center: [2.1686, 41.3874], // Barcelona, per defecte
        zoom: 12.3, pitch: 0, bearing: 0,
        antialias: false, // més fluid en rotar/inclinar, sobretot amb els edificis 3D
      });
      map.addControl(new maplibregl.NavigationControl({ visualizePitch: true }), 'top-right');
      mapInstance.current = map;

      // Marca que l'usuari ha pres el control de la càmera — `originalEvent` només hi és
      // quan el moviment ve d'un gest real (ratolí/dit), no de les nostres pròpies
      // crides flyTo/easeTo/fitBounds — així no ens confonem amb el nostre propi moviment.
      ['dragstart', 'zoomstart', 'rotatestart', 'pitchstart'].forEach(ev => {
        map.on(ev, e => { if (e?.originalEvent) interactuat.current = true; });
      });

      map.on('load', () => {
        if (cancelat) return;
        // L'estil "liberty" ja porta una capa "building-3d" (fill-extrusion) pròpia — no cal afegir-ne una altra
        setCargando(false);
        // Revelat dramàtic (només un cop, a l'entrar): comença pla i puja a vista inclinada.
        // NO hi ha rotació ambiental contínua després d'això — feia semblar que "els pins es
        // movien sols" quan en realitat era tot el mapa girant de fons.
        // IMPORTANT: cal esperar que aquest flyTo acabi (moveend) abans de col·locar els
        // marcadors — colocarMarcadores() també mou la càmera (easeTo per cada obra) i, si
        // es crida alhora, la interromp quan encara és gairebé plana (pitch~0): el flyTo mai
        // arriba a inclinar-se i el mapa es queda pla (2D) en lloc de 3D.
        map.flyTo({ pitch: 58, bearing: -14, zoom: 13.2, duration: 2400, curve: 1.25 });
        map.once('moveend', () => { if (!cancelat) colocarMarcadores(map); });
      });
      map.on('error', e => console.error('Error de mapa:', e?.error || e));
    }
    cargarMapa();
    return () => {
      cancelat = true;
      Object.values(markersRef.current).forEach(m => m.remove());
      if (mapInstance.current) { mapInstance.current.remove(); mapInstance.current = null; }
    };
    // eslint-disable-next-line
  }, []);

  const isMobile = useIsMobile();
  const est = obraSel ? (ESTADOS_OBRA[obraSel.estado] || ESTADOS_OBRA.proyecto) : null;
  const accentSel = obraSel ? (STATUS_ACCENT[obraSel.estado] || STATUS_ACCENT.proyecto) : null;

  function recentrar() {
    if (!mapInstance.current) return;
    mapInstance.current.flyTo({ center: [2.1686, 41.3874], zoom: 13.2, pitch: 58, bearing: -14, duration: 1500 });
  }

  const porEstado = {};
  obras.forEach(o => { porEstado[o.estado] = (porEstado[o.estado] || 0) + 1; });
  const enCursoCount = FASES_OBRA_EN_CURSO.reduce((acc, k) => acc + (porEstado[k] || 0), 0);
  const statsObras = [
    { l: 'TOTAL', n: obras.length, c: '#F2F1ED' },
    { l: 'CURSO', n: enCursoCount, c: STATUS_ACCENT.estructura },
    { l: 'ACAB.', n: porEstado.acabada || 0, c: STATUS_ACCENT.acabada },
    { l: 'ALERTA', n: porEstado.paralizada || 0, c: STATUS_ACCENT.paralizada },
  ];
  // Partícules ambientals — mateix patró que la pantalla de benvinguda, per coherència de marca
  const particulas = Array.from({ length: 10 }, (_, i) => ({
    left: (i * 9 + (i % 3) * 5) % 100, delay: (i % 5) * 0.6, dur: 5 + (i % 4), size: 2 + (i % 3),
  }));

  const MONO = { fontFamily: "'JetBrains Mono', ui-monospace, monospace" };

  return createPortal(
    <div className="plaat-mapa3d" style={{ position: 'fixed', inset: 0, zIndex: 10000, background: '#08090A', overflow: 'hidden' }}>
      <div ref={mapRef} style={{ position: 'absolute', inset: 0 }} />

      {/* Atmosfera decorativa — reaprofita els motius de marca (graella, escaneig, partícules) */}
      {!cargando && !errorMapa && (
        <div style={{ position: 'absolute', inset: 0, zIndex: 1, pointerEvents: 'none' }}>
          <div className="arch-grid" style={{ opacity: .1 }} />
          <div className="scan" style={{ top: 0 }} />
          {particulas.map((p, i) => (
            <div key={i} className="spl-particle" style={{ left: p.left + '%', width: p.size, height: p.size, animation: `particleRise ${p.dur}s linear ${p.delay}s infinite` }} />
          ))}
          <div style={{ position: 'absolute', inset: 0, boxShadow: 'inset 0 0 160px 50px rgba(0,0,0,.6)' }} />
        </div>
      )}

      {cargando && !errorMapa && (
        <div style={{ position: 'absolute', inset: 0, display: 'flex', alignItems: 'center', justifyContent: 'center', background: '#08090A', color: 'rgba(255,255,255,.5)', fontSize: 13 }}>
          Cargando mapa…
        </div>
      )}
      {errorMapa && (
        <div style={{ position: 'absolute', inset: 0, display: 'flex', alignItems: 'center', justifyContent: 'center', background: '#141412', color: 'rgba(255,255,255,.6)', fontSize: 13, padding: 30, textAlign: 'center' }}>
          {errorMapa}
        </div>
      )}

      {!cargando && !errorMapa && (
        <>
          {/* Títol — dalt a l'esquerra. En mòbil el recompte per estat NO va centrat dalt (hi
              competia per amplada amb el títol i es solapaven): es posa just a sota, en una
              segona filera, tots dos ancorats a l'esquerra. */}
          <div style={{ position: 'absolute', top: isMobile ? 'calc(16px + env(safe-area-inset-top))' : 16, left: 16, zIndex: 3, display: 'flex', flexDirection: 'column', gap: isMobile ? 8 : 0, maxWidth: isMobile ? 'calc(100vw - 32px)' : 'none' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
              <button onClick={onClose} title="Cerrar"
                style={{ width: 36, height: 36, flexShrink: 0, borderRadius: '50%', border: '1px solid rgba(255,255,255,.2)', background: 'rgba(20,20,18,.75)', color: '#fff', fontSize: 18, lineHeight: 1, cursor: 'pointer', backdropFilter: 'blur(8px)' }}>×</button>
              <div>
                {!isMobile && <div style={{ ...MONO, fontSize: 9.5, letterSpacing: '.16em', textTransform: 'uppercase', color: '#8AA88A' }}>Tablero · PLAAT</div>}
                <div style={{ fontSize: isMobile ? 14.5 : 16.5, fontWeight: 700, color: '#F2F1ED', letterSpacing: '-.01em' }}>Ciudad de Obras</div>
              </div>
            </div>
            {isMobile && (
              <div style={{ display: 'flex', gap: 1, background: 'rgba(255,255,255,.1)', borderRadius: 10, overflow: 'hidden', border: '1px solid rgba(255,255,255,.12)', backdropFilter: 'blur(10px)', alignSelf: 'flex-start' }}>
                {statsObras.map(s => (
                  <div key={s.l} style={{ background: 'rgba(20,20,18,.7)', padding: '4px 7px', textAlign: 'center', minWidth: 32 }}>
                    <div style={{ ...MONO, fontSize: 12, fontWeight: 600, color: s.c }}>{s.n}</div>
                    <div style={{ ...MONO, fontSize: 6.5, color: 'rgba(255,255,255,.4)', letterSpacing: '.04em' }}>{s.l}</div>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Recompte per estat — dalt al centre (només escriptori/tauleta ampla) */}
          {!isMobile && (
            <div style={{ position: 'absolute', top: 16, left: '50%', transform: 'translateX(-50%)', zIndex: 3, display: 'flex', gap: 1, background: 'rgba(255,255,255,.1)', borderRadius: 12, overflow: 'hidden', border: '1px solid rgba(255,255,255,.12)', backdropFilter: 'blur(10px)' }}>
              {statsObras.map(s => (
                <div key={s.l} style={{ background: 'rgba(20,20,18,.7)', padding: '7px 14px', textAlign: 'center', minWidth: 58 }}>
                  <div style={{ ...MONO, fontSize: 15, fontWeight: 600, color: s.c }}>{s.n}</div>
                  <div style={{ ...MONO, fontSize: 8.5, color: 'rgba(255,255,255,.4)', letterSpacing: '.06em', marginTop: 1 }}>{s.l}</div>
                </div>
              ))}
            </div>
          )}

          {/* Llegenda d'estats — abaix a l'esquerra. Abans anava dalt a la dreta "per sota" del
              NavigationControl de MapLibre, però aquest té 3 botons apilats (zoom+/-/brúixola)
              que ocupen més alçada que el marge que se li havia deixat, i quedaven solapats.
              S'amaga mentre hi ha una obra seleccionada perquè en mòbil la targeta de l'obra
              (abaix, centrada, fins al 90% de l'amplada) hi quedaria a sobre. */}
          {!obraSel && (
            <div style={{ position: 'absolute', bottom: 20, left: 16, zIndex: 3, background: 'rgba(20,20,18,.75)', border: '1px solid rgba(255,255,255,.12)', borderRadius: 10, padding: isMobile ? '7px 10px' : '10px 13px', backdropFilter: 'blur(8px)' }}>
              {Object.entries(ESTADOS_OBRA).map(([k, e]) => (
                <div key={k} style={{ display: 'flex', alignItems: 'center', gap: 7, fontSize: isMobile ? 10 : 11, color: 'rgba(255,255,255,.75)', padding: '2px 0', whiteSpace: 'nowrap' }}>
                  <span style={{ width: 7, height: 7, borderRadius: '50%', background: STATUS_ACCENT[k], flexShrink: 0, boxShadow: `0 0 6px ${STATUS_ACCENT[k]}` }} />
                  {e.label}
                </div>
              ))}
            </div>
          )}

          {progreso.total > 0 && progreso.hecho < progreso.total && (
            <div style={{ position: 'absolute', top: 68, left: '50%', transform: 'translateX(-50%)', zIndex: 3, background: 'rgba(20,20,18,.8)', border: '1px solid rgba(255,255,255,.12)', borderRadius: 20, padding: '6px 14px', color: 'rgba(255,255,255,.7)', fontSize: 11, backdropFilter: 'blur(8px)', ...MONO, ...{ fontVariantNumeric: 'tabular-nums' } }}>
              Ubicando obras… {progreso.hecho}/{progreso.total}
            </div>
          )}

          {!obraSel && (
            <div style={{ position: 'absolute', bottom: 20, left: '50%', transform: 'translateX(-50%)', zIndex: 3, ...MONO, fontSize: isMobile ? 9.5 : 10.5, color: 'rgba(255,255,255,.4)', letterSpacing: '.03em', display: 'flex', gap: isMobile ? 10 : 16, whiteSpace: 'nowrap' }}>
              <span><b style={{ color: 'rgba(255,255,255,.65)' }}>Arrastra</b> orbitar</span>
              {/* "Rueda" (ratolí) no té sentit en pantalla tàctil — en mòbil el zoom es fa amb pinça */}
              {isMobile
                ? <span><b style={{ color: 'rgba(255,255,255,.65)' }}>Pellizca</b> zoom</span>
                : <span><b style={{ color: 'rgba(255,255,255,.65)' }}>Rueda</b> zoom</span>}
              <span><b style={{ color: 'rgba(255,255,255,.65)' }}>Toca un pin</b> ver obra</span>
            </div>
          )}
          <div style={{ position: 'absolute', bottom: 20, right: 16, zIndex: 3, display: 'flex', gap: 8 }}>
            {/* Fuerza regeocodificar todas las obras ignorando la caché — útil si alguna
                quedó con coordenadas mal guardadas de antes (p.ej. pines que aparecían en el mar) */}
            <div onClick={recalcularUbicaciones} title="Volver a calcular todas las ubicaciones desde cero"
              style={{ background: 'rgba(20,20,18,.75)', border: '1px solid rgba(255,255,255,.12)', borderRadius: 20, padding: '7px 14px', color: recalculando ? 'rgba(255,255,255,.35)' : 'rgba(255,255,255,.7)', fontSize: 11, cursor: recalculando ? 'default' : 'pointer', backdropFilter: 'blur(8px)', ...MONO }}>
              {recalculando ? 'Recalculando…' : (isMobile ? '⟳ Recalcular' : '⟳ Recalcular ubicaciones')}
            </div>
            <div onClick={recentrar} title="Centrar vista"
              style={{ background: 'rgba(20,20,18,.75)', border: '1px solid rgba(255,255,255,.12)', borderRadius: 20, padding: '7px 14px', color: 'rgba(255,255,255,.7)', fontSize: 11, cursor: 'pointer', backdropFilter: 'blur(8px)', ...MONO }}>
              ⟲ Centrar
            </div>
          </div>
        </>
      )}

      {obraSel && (
        <div onClick={ev => ev.stopPropagation()}
          style={{ position: 'absolute', bottom: 20, left: '50%', transform: 'translateX(-50%)', zIndex: 3, background: '#fff', borderRadius: 14, padding: '14px 18px', minWidth: 240, maxWidth: '90vw', boxShadow: '0 20px 50px rgba(0,0,0,.35)' }}>
          <button onClick={() => setObraSel(null)} style={{ position: 'absolute', top: 8, right: 10, background: 'none', border: 'none', fontSize: 15, color: '#A5A5A0', cursor: 'pointer', lineHeight: 1 }}>×</button>
          <div style={{ fontSize: 9.5, fontWeight: 600, letterSpacing: '.1em', textTransform: 'uppercase', color: accentSel, marginBottom: 5 }}>{est.label}</div>
          <div style={{ fontSize: 14.5, fontWeight: 600, color: '#141412' }}>{obraSel.nombre}</div>
          <div style={{ fontSize: 12, color: '#6B6B66', marginTop: 2 }}>{obraSel.cliente}</div>
          <div style={{ fontSize: 11.5, color: '#A5A5A0', marginTop: 2 }}>{obraSel.direccion || 'Sin dirección'}</div>
          {(!obraSel.direccion || obraSel.geoLat === null) && (
            <div style={{ fontSize: 10.5, color: '#C47610', marginTop: 4, display: 'flex', alignItems: 'center', gap: 4 }}><Icon name="warning" size={11} /> Ubicación aproximada — no se ha podido localizar la dirección exacta</div>
          )}
          <div style={{ marginTop: 10 }}><Btn primary sm full onClick={() => onSelectObra(obraSel)}>Abrir obra</Btn></div>
        </div>
      )}
    </div>,
    document.body
  );
}

function Field({ label, children, hint }) {
  return (
    <div style={{ marginBottom: 13 }}>
      <label style={{ display: 'block', fontSize: 12, fontWeight: 500, color: '#52524E', marginBottom: 5 }}>{label}</label>
      {children}
      {hint && <p style={{ fontSize: 11, color: '#A5A5A0', marginTop: 4 }}>{hint}</p>}
    </div>
  );
}

// Textarea amb nansa de resize real per a mòbil: el "resize: vertical" natiu del CSS
// no es pot arrossegar amb el dit (Safari/Chrome tàctil no ho suporten), així que en
// mòbil pintem una nansa pròpia a la cantonada inferior dreta amb "touch-action: none"
// fixat des del principi — evita la cursa amb el scroll de la pàgina que donava
// "touch-action: pan-y" sobre tot el textarea (bloquejava el pinch-zoom i desplaçava
// la pàgina en lloc d'ampliar el quadre).
function TA({ style, ...props }) {
  const isMobile = useIsMobile();
  const taRef = useRef(null);
  const dragRef = useRef(null);

  const onGripDown = e => {
    if (!taRef.current) return;
    dragRef.current = { startY: e.clientY, startH: taRef.current.getBoundingClientRect().height };
    try { e.currentTarget.setPointerCapture(e.pointerId); } catch {}
    e.preventDefault();
  };
  const onGripMove = e => {
    if (!dragRef.current || !taRef.current) return;
    taRef.current.style.height = Math.max(72, dragRef.current.startH + (e.clientY - dragRef.current.startY)) + 'px';
    e.preventDefault();
  };
  const onGripUp = () => { dragRef.current = null; };

  return (
    <div style={{ position: 'relative' }}>
      <textarea ref={taRef} style={style} {...props} />
      {isMobile && (
        <div onPointerDown={onGripDown} onPointerMove={onGripMove} onPointerUp={onGripUp} onPointerCancel={onGripUp}
          style={{ position: 'absolute', right: 2, bottom: 2, width: 26, height: 26, touchAction: 'none', cursor: 'ns-resize', display: 'flex', alignItems: 'flex-end', justifyContent: 'flex-end', padding: 3 }}>
          <svg width="12" height="12" viewBox="0 0 12 12"><path d="M11 1 1 11M11 6 6 11" stroke="#BFBEB9" strokeWidth="1.6" strokeLinecap="round" /></svg>
        </div>
      )}
    </div>
  );
}

function DashedBtn({ children, onClick }) {
  return (
    <button onClick={onClick} style={{ width: '100%', padding: '8px', borderRadius: 8, border: '1.5px dashed #E0DFD9', background: 'transparent', cursor: 'pointer', fontSize: 12, color: '#6B6B66', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 5, marginTop: 8, transition: 'border-color .15s' }}>
      {children}
    </button>
  );
}

// ─── Modal base ───────────────────────────────────────────────────────────────

// ── Modal Compartir obra ─────────────────────────────────────────────────────
function ModalCompartir({ obra, user, onClose }) {
  const [email,    setEmail]    = useState('');
  const [enviando, setEnviando] = useState(false);
  const [msg,      setMsg]      = useState('');
  const [usuarios, setUsuarios] = useState([]);
  const [perfiles, setPerfiles] = useState({});
  const [confirm,  setConfirm]  = useState(null);
  const userId = user?.id || user?.sub;
  const esOwner = obra._rol === 'owner';

  useEffect(() => {
    // Cargar accesos y perfiles en paralelo
    Promise.all([
      window.db?.getUsuariosObra(obra.id).catch(() => []),
      window.db?.getPerfiles().catch(() => []),
    ]).then(([accesos, profs]) => {
      setUsuarios(accesos);
      const map = {};
      profs.forEach(p => { map[p.user_id] = p.nombre; });
      setPerfiles(map);
    });
  }, [obra.id]);

  async function invitar() {
    if (!email.trim()) return;
    setEnviando(true); setMsg('');
    try {
      await window.db.invitarUsuario(obra.id, email.trim(), userId);
      setMsg('✓ Usuario añadido correctamente.');
      setEmail('');
      const [accesos, profs] = await Promise.all([
        window.db.getUsuariosObra(obra.id),
        window.db.getPerfiles(),
      ]);
      setUsuarios(accesos);
      const map = {};
      profs.forEach(p => { map[p.user_id] = p.nombre; });
      setPerfiles(map);
    } catch(e) { setMsg('Error: ' + e.message); }
    setEnviando(false);
  }

  async function quitarAcceso(uid) {
    try {
      await window.db.quitarAcceso(obra.id, uid);
      setUsuarios(prev => prev.filter(u => u.user_id !== uid));
      setMsg('✓ Acceso eliminado.');
    } catch(e) { setMsg('Error: ' + e.message); }
    setConfirm(null);
  }

  const nombreUsuario = (uid) => perfiles[uid] || (uid === userId ? 'Tú' : uid.slice(0,8) + '…');

  return (
    <Modal title={`Compartir — ${obra.nombre}`} onClose={onClose}>
      <p style={{ fontSize: 13, color: '#6B6B66', marginBottom: 16, lineHeight: 1.5 }}>
        Añade compañeros por su email. Podrán ver y editar esta obra. Solo el creador puede eliminarla.
      </p>

      {esOwner && (
        <Field label="Email del compañero">
          <div style={{ display: 'flex', gap: 8 }}>
            <input type="email" value={email} onChange={e => setEmail(e.target.value)}
              onKeyDown={e => e.key === 'Enter' && invitar()}
              placeholder="correo@plaat.es" style={{ flex: 1 }} />
            <Btn primary disabled={enviando || !email.trim()} onClick={invitar}>
              {enviando ? '...' : 'Añadir'}
            </Btn>
          </div>
        </Field>
      )}

      {msg && (
        <div style={{ fontSize: 13, padding: '8px 12px', borderRadius: 9, marginBottom: 12,
          background: msg.startsWith('✓') ? '#E8F5E0' : '#FDECEC',
          color:      msg.startsWith('✓') ? '#2D5E10'  : '#8A1F1F' }}>
          {msg}
        </div>
      )}

      {usuarios.length > 0 && (
        <div>
          <div style={{ fontSize: 11, textTransform: 'uppercase', letterSpacing: '0.1em', color: '#A5A5A0', fontWeight: 600, marginBottom: 8 }}>
            Con acceso ({usuarios.length})
          </div>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
            {usuarios.map(u => {
              const esYo     = u.user_id === userId;
              const esCreador = u.rol === 'owner';
              const nombre   = esYo ? `${nombreUsuario(u.user_id)} (tú)` : nombreUsuario(u.user_id);
              return (
                <div key={u.user_id} style={{ display: 'flex', alignItems: 'center', gap: 10, padding: '10px 12px', borderRadius: 11, border: '1px solid #ECEAE4', background: '#FAFAF8' }}>
                  {/* Avatar con iniciales */}
                  <div style={{ width: 34, height: 34, borderRadius: '50%', background: esCreador ? '#1A1A17' : '#ECEAE4', color: esCreador ? '#F2F1ED' : '#52524E', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 12, fontWeight: 700, flexShrink: 0 }}>
                    {(perfiles[u.user_id] || '?').slice(0,2).toUpperCase()}
                  </div>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontSize: 13, fontWeight: 600, color: '#16160F', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{nombre}</div>
                    <div style={{ fontSize: 11, color: '#A5A5A0', display: 'flex', alignItems: 'center', gap: 4 }}>{esCreador ? <><Icon name="crown" size={11} /> Creador</> : 'Editor'}</div>
                  </div>
                  {/* Quitar acceso — solo owner puede, no puede echarse a sí mismo ni al creador */}
                  {esOwner && !esYo && !esCreador && (
                    <button onClick={() => setConfirm(u.user_id)}
                      style={{ background: '#FDECEC', border: '1px solid #F9CACA', borderRadius: 8, padding: '4px 10px', cursor: 'pointer', fontSize: 12, color: '#8A1F1F', fontWeight: 500, flexShrink: 0, whiteSpace: 'nowrap' }}>
                      Quitar acceso
                    </button>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      )}

      {confirm && (
        <ConfirmMini
          titulo="Quitar acceso"
          texto={`Vas a quitar el acceso de ${nombreUsuario(confirm)} a esta obra. Podrás volver a invitarle en cualquier momento.`}
          onSi={() => quitarAcceso(confirm)}
          onNo={() => setConfirm(null)}
        />
      )}
    </Modal>
  );
}

function Modal({ title, onClose, children, footer, wide }) {
  const [confirmando, setConfirmando] = useState(false);
  const isMobile = useIsMobile();
  const panelStyle = isMobile
    ? { background: '#fff', borderRadius: '16px 16px 0 0', width: '100%', maxWidth: '100%', maxHeight: '92dvh', borderTop: '1px solid #E0DFD9', boxShadow: '0 -8px 40px rgba(0,0,0,.18)', display: 'flex', flexDirection: 'column' }
    : { background: '#fff', borderRadius: 3, width: wide ? 540 : 460, maxWidth: '95vw', maxHeight: '90vh', border: '1px solid #E0DFD9', boxShadow: '0 24px 64px rgba(0,0,0,.14)', display: 'flex', flexDirection: 'column' };
  return createPortal(
    <div className="modal-overlay"
      style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.2)', display: 'flex', alignItems: isMobile ? 'flex-end' : 'center', justifyContent: 'center', zIndex: 1000, backdropFilter: 'blur(3px)' }}
      onClick={e => { if (e.target === e.currentTarget) setConfirmando(true); }}
    >
      <div className={isMobile ? 'sheet-in' : 'modal-in'} style={panelStyle}>
        <div style={{ padding: '15px 18px', borderBottom: '1px solid #ECEAE4', display: 'flex', alignItems: 'center', flexShrink: 0 }}>
          <div style={{ fontSize: 15, fontWeight: 600, flex: 1 }}>{title}</div>
          <button onClick={() => setConfirmando(true)} style={{ background: 'none', border: 'none', cursor: 'pointer', fontSize: 22, color: '#A5A5A0', lineHeight: 1, padding: '0 4px' }}>×</button>
        </div>
        <div style={{ padding: '16px 18px', overflowY: 'auto', flex: 1, WebkitOverflowScrolling: 'touch' }}>{children}</div>
        {footer && (
          <div style={{ padding: '12px 18px', borderTop: '1px solid #ECEAE4', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexShrink: 0, gap: 10, paddingBottom: isMobile ? 'calc(12px + env(safe-area-inset-bottom))' : 12 }}>
            {footer}
          </div>
        )}
      </div>
      {confirmando && (
        <div style={{ position: 'fixed', inset: 0, display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1100 }}>
          <div className="fade" style={{ background: '#fff', borderRadius: 12, width: 340, maxWidth: '92vw', padding: '20px 22px', border: '1px solid #E0DFD9', boxShadow: '0 12px 40px rgba(0,0,0,.16)' }}>
            <div style={{ fontSize: 15, fontWeight: 600, marginBottom: 8 }}>¿Cerrar el formulario?</div>
            <p style={{ fontSize: 13, color: '#6B6B66', lineHeight: 1.5, marginBottom: 18 }}>Perderás los datos introducidos. Esta acción no se puede deshacer.</p>
            <div style={{ display: 'flex', gap: 8, justifyContent: 'flex-end' }}>
              <Btn onClick={() => setConfirmando(false)}>Continuar editando</Btn>
              <Btn danger onClick={onClose}>Sí, cerrar</Btn>
            </div>
          </div>
        </div>
      )}
    </div>,
    document.body
  );
}

// ─── Sidebar ──────────────────────────────────────────────────────────────────

// ─── Menú de perfil (⋯ junto al usuario) ────────────────────────────────────
function MenuPerfil({ onBackup, onSalir }) {
  const [open, setOpen] = useState(false);
  const ref = useRef(null);

  useEffect(() => {
    function handleClick(e) { if (ref.current && !ref.current.contains(e.target)) setOpen(false); }
    if (open) document.addEventListener('mousedown', handleClick);
    return () => document.removeEventListener('mousedown', handleClick);
  }, [open]);

  return (
    <div ref={ref} style={{ position: 'relative', flexShrink: 0 }}>
      <button onClick={() => setOpen(v => !v)} style={{ background: 'none', border: 'none', cursor: 'pointer', color: 'rgba(255,255,255,0.35)', fontSize: 16, padding: '4px 2px', lineHeight: 1, letterSpacing: '0.1em', display: 'flex', alignItems: 'center' }}
        title="Opciones">
        ···
      </button>
      {open && (
        <div className="fade" style={{ position: 'absolute', bottom: 'calc(100% + 6px)', right: 0, background: '#2A2A27', border: '1px solid rgba(255,255,255,0.1)', borderRadius: 10, boxShadow: '0 8px 24px rgba(0,0,0,0.4)', minWidth: 180, zIndex: 200, overflow: 'hidden' }}>
          <button onClick={() => { setOpen(false); onBackup(); }}
            style={{ width: '100%', padding: '10px 14px', background: 'none', border: 'none', cursor: 'pointer', fontSize: 13, color: 'rgba(255,255,255,0.75)', textAlign: 'left', display: 'flex', alignItems: 'center', gap: 9 }}>
            <Icon name="save" size={13} /> Copia de seguridad
          </button>
          <div style={{ height: 1, background: 'rgba(255,255,255,0.07)', margin: '0 10px' }} />
          <button onClick={() => { setOpen(false); onSalir(); }}
            style={{ width: '100%', padding: '10px 14px', background: 'none', border: 'none', cursor: 'pointer', fontSize: 13, color: 'rgba(255,100,100,0.8)', textAlign: 'left', display: 'flex', alignItems: 'center', gap: 9 }}>
            <span>→</span> Cerrar sesión
          </button>
        </div>
      )}
    </div>
  );
}

function Sidebar({ nav, setNav, stats, user, onBackup }) {
  const navItems = [
    { id: 'alertas',      label: 'Alertas',      badge: stats.alertas, alert: stats.alertas > 0 },
    { id: 'tablero',      label: 'Tablero',       badge: stats.total, alert: false },
  ];
  const email = user?.email || '';
  const iniciales = email ? email.slice(0, 2).toUpperCase() : 'PL';

  function salir() {
    if (window.auth) window.auth.signOut();
  }

  return (
    <div style={{ width: 210, background: '#1C1C1A', display: 'flex', flexDirection: 'column', flexShrink: 0, height: '100%' }}>

      {/* Logo */}
      <div style={{ padding: '24px 20px 20px', borderBottom: '1px solid rgba(255,255,255,0.06)' }}>
        <div style={{ display: 'flex', alignItems: 'baseline', gap: 7 }}>
          <img src={`data:image/png;base64,${LOGO_PLAAT_BLANC_B64}`} alt="Plaat" style={{ height: 19, width: 'auto' }} />
          <span style={{ fontSize: 12, fontWeight: 400, letterSpacing: '0.18em', color: 'rgba(255,255,255,0.4)' }}>/ DEO</span>
        </div>
      </div>

      {/* Nav */}
      <nav style={{ padding: '16px 10px', flex: 1 }}>
        <div style={{ fontSize: 9.5, color: 'rgba(255,255,255,0.25)', letterSpacing: '0.18em', textTransform: 'uppercase', padding: '4px 10px 10px' }}>Vistas</div>
        {navItems.map(item => (
          <div key={item.id} onClick={() => setNav(item.id)}
            style={{ display: 'flex', alignItems: 'center', gap: 8, padding: '9px 10px', borderRadius: 6, marginBottom: 2, cursor: 'pointer', background: nav === item.id ? 'rgba(255,255,255,0.08)' : 'transparent', fontSize: 13, color: nav === item.id ? '#F2F1ED' : 'rgba(255,255,255,0.45)', fontWeight: nav === item.id ? 500 : 400, letterSpacing: '0.01em', transition: 'all .15s' }}>
            {nav === item.id && <span style={{ color: 'rgba(255,255,255,0.5)' }}>/</span>}
            {item.label}
            {item.badge > 0 && (
              <span style={{ marginLeft: 'auto', fontSize: 11, padding: '1px 7px', borderRadius: 20, background: item.alert ? 'rgba(228,75,74,0.22)' : 'rgba(255,255,255,0.1)', color: item.alert ? '#FF9090' : 'rgba(255,255,255,0.5)', fontWeight: 500 }}>
                {item.badge}
              </span>
            )}
          </div>
        ))}

        {/* Fin nav items */}
      </nav>

      {/* Usuario */}
      <div style={{ padding: '12px 14px', borderTop: '1px solid rgba(255,255,255,0.06)' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10, marginBottom: email ? 8 : 0 }}>
          <div style={{ width: 32, height: 32, borderRadius: '50%', background: 'rgba(255,255,255,0.1)', color: '#F2F1ED', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 12, fontWeight: 500, flexShrink: 0, letterSpacing: '0.02em' }}>{iniciales}</div>
          <div style={{ minWidth: 0, flex: 1 }}>
            <div style={{ fontSize: 12, fontWeight: 500, color: '#F2F1ED', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{email || 'PLAAT'}</div>
            <div style={{ fontSize: 11, color: 'rgba(255,255,255,0.35)' }}>Arquitectura Técnica</div>
          </div>
          <MenuPerfil onBackup={onBackup} onSalir={salir} />
        </div>
      </div>
    </div>
  );
}

// ─── Barra inferior (móvil) ───────────────────────────────────────────────────

function BottomNav({ nav, setNav, stats }) {
  const ICONS = {
    alertas:     'M10 4a3 3 0 0 0-3 3c0 4-1.5 5-2 6h10c-.5-1-2-2-2-6a3 3 0 0 0-3-3Z M8.5 16a1.5 1.5 0 0 0 3 0',
    tablero:     'M3 17V8l5-3 5 3v9 M7 17v-4h2v4',
    salir:       'M7 4H4v12h3 M10 10h7 M14 7l3 3-3 3',
  };
  const items = [
    { id: 'alertas',     label: 'Alertas',     badge: stats.alertas, alert: true },
    { id: 'tablero',     label: 'Obras',        badge: stats.total,   alert: false },
  ];
  function salir() { if (window.auth) window.auth.signOut(); }
  const Icono = ({ d, activo }) => (
    <svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" style={{ opacity: activo ? 1 : 0.65 }}>
      {(d || '').split(' M').map((seg, i) => <path key={i} d={(i === 0 ? seg : 'M' + seg)} />)}
    </svg>
  );
  return (
    <div style={{ display: 'flex', background: '#1C1C1A', borderTop: '1px solid rgba(255,255,255,0.08)', flexShrink: 0, paddingBottom: 'env(safe-area-inset-bottom)' }}>
      {items.map(it => {
        const activo = nav === it.id;
        return (
          <button key={it.id} onClick={() => setNav(it.id)} style={{ flex: 1, background: 'none', border: 'none', cursor: 'pointer', padding: '10px 0 12px', display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 4, color: activo ? '#F2F1ED' : 'rgba(255,255,255,0.4)', position: 'relative' }}>
            <Icono d={ICONS[it.id]} activo={activo} />
            <span style={{ fontSize: 10.5, fontWeight: activo ? 500 : 400, letterSpacing: '0.02em' }}>{it.label}</span>
            {it.badge > 0 && (
              <span style={{ position: 'absolute', top: 6, left: '50%', marginLeft: 7, background: it.alert ? '#E24B4A' : 'rgba(255,255,255,0.2)', color: '#fff', fontSize: 9, minWidth: 16, height: 16, borderRadius: 8, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: '0 4px', fontWeight: 600 }}>{it.badge}</span>
            )}
          </button>
        );
      })}
      <button onClick={salir} style={{ flex: 1, background: 'none', border: 'none', cursor: 'pointer', padding: '10px 0 12px', display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 4, color: 'rgba(255,255,255,0.4)' }}>
        <Icono d={ICONS.salir} activo={false} />
        <span style={{ fontSize: 10.5, letterSpacing: '0.02em' }}>Salir</span>
      </button>
    </div>
  );
}

const STATUS_ACCENT = {
  proyecto:   '#9B9B97',
  derribo:    '#C2571C',
  estructura: '#D48A0C',
  obra_civil: '#3B82C4',
  repasos:    '#A569BD',
  acabada:    '#52A124',
  paralizada: '#E24B4A',
};

function ObraCard({ obra, onClick, onEditar, onEliminar, onOpenTab, onToggleDia }) {
  const [menu, setMenu] = useState(false);
  const accentColor = STATUS_ACCENT[obra.estado] || STATUS_ACCENT.proyecto;
  const e           = ESTADOS_OBRA[obra.estado]  || ESTADOS_OBRA.proyecto;
  const incPend     = obra.incidencias.filter(i => i.estado !== 'resuelta').length;
  const tareasPend  = (obra.apuntes || []).filter(a => a.tipo === 'tarea' && !a.hecha).length;
  const totalPuntos = obra.disciplinas.reduce((s, d) => s + d.puntos.length, 0);
  const inspDone    = obra.disciplinas.reduce((s, d) => s + d.puntos.filter(p => p.estado === 'inspeccionado').length, 0);
  const inspPct     = totalPuntos > 0 ? Math.round(inspDone / totalPuntos * 100) : 0;
  const tareasVenc  = (obra.apuntes || []).some(a => a.tipo === 'tarea' && !a.hecha && a.fechaLimite && new Date(a.fechaLimite) < new Date(today()));
  const diasV       = obra.diasVisita || [];
  const letras      = ['D', 'L', 'M', 'X', 'J', 'V', 'S'];
  const iniciales   = (obra.nombre || '?').trim().slice(0, 2).toUpperCase();

  return (
    <div className="obra-card" onClick={onClick}
      style={{ background: '#fff', borderRadius: 16, boxShadow: '0 1px 2px rgba(0,0,0,0.04), 0 4px 16px rgba(0,0,0,0.045)', overflow: 'hidden', borderLeft: `3px solid ${accentColor}`, position: 'relative' }}>

      {/* Parte superior */}
      <div style={{ display: 'flex', gap: 13, padding: '15px 16px 13px' }}>
        {/* Iniciales ancla — degradat amb el color de l'estat, per identificar-lo d'un cop d'ull */}
        <div style={{ width: 44, height: 44, borderRadius: 10, flexShrink: 0, background: `linear-gradient(135deg, ${accentColor}, ${accentColor}CC)`, boxShadow: `0 3px 10px ${accentColor}40`, color: '#fff', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 14, fontWeight: 600, letterSpacing: '0.04em' }}>{iniciales}</div>

        {/* Texto */}
        <div style={{ flex: 1, minWidth: 0 }}>
          <div style={{ display: 'flex', alignItems: 'flex-start', gap: 8 }}>
            <div style={{ flex: 1, minWidth: 0 }}>
              <div style={{ fontSize: 15, fontWeight: 600, color: '#141412', lineHeight: 1.25, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{obra.nombre}</div>
              <div style={{ fontSize: 12.5, color: '#6B6B66', marginTop: 2, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{obra.cliente}</div>
              {obra.direccion && <div style={{ fontSize: 11.5, color: '#A5A5A0', marginTop: 2, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{obra.direccion}</div>}
            </div>
            {/* Estado + menú */}
            <div style={{ display: 'flex', alignItems: 'center', gap: 5, flexShrink: 0 }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4, fontSize: 9.5, color: accentColor, fontWeight: 600, whiteSpace: 'nowrap', letterSpacing: '0.1em', textTransform: 'uppercase' }}>
                <span style={{ width: 6, height: 6, borderRadius: '50%', background: accentColor, flexShrink: 0 }} />
                {e.label}
              </span>
              <div style={{ position: 'relative' }}>
                <button onClick={ev => { ev.stopPropagation(); setMenu(m => !m); }}
                  style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#A5A5A0', fontSize: 18, lineHeight: 1, padding: '0 2px' }}>⋮</button>
                {menu && (
                  <>
                    <div onClick={ev => { ev.stopPropagation(); setMenu(false); }} style={{ position: 'fixed', inset: 0, zIndex: 20 }} />
                    <div style={{ position: 'absolute', right: 0, top: '100%', background: '#fff', border: '1px solid #E0DFD9', borderRadius: 9, boxShadow: '0 8px 24px rgba(0,0,0,.12)', padding: 5, zIndex: 21, minWidth: 130 }}>
                      <div onClick={ev => { ev.stopPropagation(); setMenu(false); onEditar(obra); }} style={{ padding: '7px 11px', borderRadius: 6, cursor: 'pointer', fontSize: 13, color: '#141412' }} className="hov-row">Editar</div>
                      {obra._rol === 'owner' && <div onClick={ev => { ev.stopPropagation(); setMenu(false); onEliminar(obra); }} style={{ padding: '7px 11px', borderRadius: 6, cursor: 'pointer', fontSize: 13, color: '#8A1F1F' }} className="hov-row">Eliminar</div>}
                    </div>
                  </>
                )}
              </div>
            </div>
          </div>

          {/* Barra de inspección */}
          {totalPuntos > 0 && (
            <div style={{ marginTop: 11, display: 'flex', alignItems: 'center', gap: 8 }}>
              <div style={{ flex: 1, height: 4, background: '#F0EFEA', borderRadius: 2, overflow: 'hidden' }}>
                <div className="bar-fill" style={{ width: inspPct + '%', height: '100%', background: inspPct === 100 ? '#52A124' : '#1C1C1A', borderRadius: 2 }} />
              </div>
              <span style={{ fontSize: 11, color: '#6B6B66', fontWeight: 500, whiteSpace: 'nowrap' }}>{inspDone}/{totalPuntos} insp.</span>
            </div>
          )}
        </div>
      </div>

      {/* Footer: chips de estado + días de visita — ara interactius */}
      <div style={{ display: 'flex', alignItems: 'center', gap: 7, padding: '9px 16px', borderTop: '1px solid #F2F1ED', background: '#FBFAF8', flexWrap: 'wrap' }}>
        <span className="chip-link" onClick={ev => { ev.stopPropagation(); onOpenTab?.('incidencias'); }} title="Ver incidencias"
          style={{ cursor: 'pointer', display: 'inline-flex', alignItems: 'center', gap: 5, fontSize: 11.5, fontWeight: 500, padding: '3px 9px', borderRadius: 4, background: incPend > 0 ? '#FDECEC' : '#F0EFEA', color: incPend > 0 ? '#8A1F1F' : '#9B9B97' }}>
          <span style={{ width: 6, height: 6, borderRadius: '50%', background: incPend > 0 ? '#E24B4A' : '#C5C4BE' }} />
          {incPend > 0 ? `${incPend} incidencia${incPend > 1 ? 's' : ''}` : 'Sin incidencias'}
        </span>
        <span className="chip-link" onClick={ev => { ev.stopPropagation(); onOpenTab?.('anotaciones'); }} title="Ver tareas"
          style={{ cursor: 'pointer', display: 'inline-flex', alignItems: 'center', gap: 4, fontSize: 11.5, fontWeight: 500, padding: '3px 9px', borderRadius: 4, background: tareasPend > 0 ? (tareasVenc ? '#FEF3DB' : '#F0EFEA') : 'transparent', color: tareasPend > 0 ? (tareasVenc ? '#7C4A00' : '#6B6B66') : '#C5C4BE', border: tareasPend > 0 ? 'none' : '1px dashed #E0DFD9' }}>
          {tareasPend > 0 ? `${tareasPend} tarea${tareasPend > 1 ? 's' : ''}${tareasVenc ? ' · vencida' : ''}` : 'Sin tareas'}
        </span>
        {/* Días de visita — clic directe per activar/desactivar cada dia, sense obrir l'obra */}
        <span style={{ marginLeft: 'auto', display: 'flex', alignItems: 'center', gap: 3 }} onClick={ev => ev.stopPropagation()}>
          {[1, 2, 3, 4, 5, 6, 0].map(d => (
            <span key={d} className="dia-toggle" onClick={() => onToggleDia?.(d)} title={diasV.includes(d) ? 'Quitar día de visita' : 'Marcar como día de visita'}
              style={{ width: 17, height: 17, borderRadius: 3, fontSize: 9.5, fontWeight: 600, display: 'flex', alignItems: 'center', justifyContent: 'center', cursor: 'pointer', background: diasV.includes(d) ? '#1C1C1A' : '#F0EFEA', color: diasV.includes(d) ? '#fff' : '#C5C4BE' }}>{letras[d]}</span>
          ))}
        </span>
      </div>
      {/* Fecha CFO — sota el footer */}
      {obra.fechaCFO && (
        <div style={{ display: 'flex', alignItems: 'center', gap: 6, padding: '6px 16px', borderTop: '1px solid #F2F1ED', background: '#F9F8F5' }}>
          <span style={{ fontSize: 10.5, color: '#A5A5A0', fontWeight: 500, letterSpacing: '0.06em', textTransform: 'uppercase' }}>CFO</span>
          <span style={{ fontSize: 11.5, fontWeight: 500, color: '#52524E' }}>{fmtDate(obra.fechaCFO)}</span>
        </div>
      )}
    </div>
  );
}

// ─── Selector días de visita ──────────────────────────────────────────────────

const DIAS = [
  { num: 1, corto: 'L', largo: 'Lunes' },
  { num: 2, corto: 'M', largo: 'Martes' },
  { num: 3, corto: 'X', largo: 'Miércoles' },
  { num: 4, corto: 'J', largo: 'Jueves' },
  { num: 5, corto: 'V', largo: 'Viernes' },
  { num: 6, corto: 'S', largo: 'Sábado' },
];

function DiasPicker({ value, onChange }) {
  function toggle(num) {
    onChange(value.includes(num) ? value.filter(d => d !== num) : [...value, num].sort());
  }
  return (
    <div>
      <div style={{ display: 'flex', gap: 6 }}>
        {DIAS.map(d => {
          const on = value.includes(d.num);
          return (
            <button key={d.num} onClick={() => toggle(d.num)} title={d.largo}
              style={{ width: 36, height: 36, borderRadius: 8, border: `1.5px solid ${on ? '#18180F' : '#E0DFD9'}`, background: on ? '#18180F' : 'transparent', color: on ? '#fff' : '#6B6B66', fontSize: 13, fontWeight: on ? 600 : 400, cursor: 'pointer', transition: 'all .15s', flexShrink: 0 }}>
              {d.corto}
            </button>
          );
        })}
      </div>
      {value.length > 0 && (
        <div style={{ fontSize: 11, color: '#A5A5A0', marginTop: 6 }}>
          Visitas: {value.map(n => DIAS.find(d => d.num === n)?.largo).join(', ')}
        </div>
      )}
    </div>
  );
}

// ─── Modal Nueva Obra ─────────────────────────────────────────────────────────

function ModalNuevaObra({ onClose, onCreate, obra }) {
  const editando = !!obra;
  const [form, setForm] = useState(obra
    ? { nombre: obra.nombre || '', cliente: obra.cliente || '', direccion: obra.direccion || '', responsable: obra.responsable || RESPONSABLES[0], diasVisita: obra.diasVisita || [], emplazamiento: obra.emplazamiento || '', propiedad: obra.propiedad || '', proyectista: obra.proyectista || '', direccionObra: obra.direccionObra || '', constructora: obra.constructora || '', deoFirmante: obra.deoFirmante || '', fechaCFO: obra.fechaCFO || '', logoClienteB64: obra.logoClienteB64 || '' }
    : { nombre: '', cliente: '', direccion: '', responsable: RESPONSABLES[0], diasVisita: [], emplazamiento: '', propiedad: '', proyectista: '', direccionObra: '', constructora: '', deoFirmante: '', fechaCFO: '', logoClienteB64: '' });
  const upd = (k, v) => setForm(f => ({ ...f, [k]: v }));
  const footer = (
    <>
      <Btn onClick={onClose}>Cancelar</Btn>
      <Btn primary disabled={!form.nombre.trim() || !form.cliente.trim()} onClick={() => onCreate(form)}>{editando ? 'Guardar cambios' : 'Crear obra'}</Btn>
    </>
  );
  return (
    <Modal title={editando ? 'Editar obra' : 'Nueva obra'} onClose={onClose} footer={footer}>
      <Field label="Nombre de la obra *"><input autoFocus placeholder="Rehabilitación fachada C/ Urgell 88" value={form.nombre} onChange={e => upd('nombre', e.target.value)} /></Field>
      <Field label="Cliente / Promotora *"><input placeholder="Nombre del cliente" value={form.cliente} onChange={e => upd('cliente', e.target.value)} /></Field>
      <Field label="Dirección"><input placeholder="C/ Ejemplo 10, Barcelona" value={form.direccion} onChange={e => upd('direccion', e.target.value)} /></Field>
      <Field label="Responsable DEO">
        <select value={form.responsable} onChange={e => upd('responsable', e.target.value)}>
          {RESPONSABLES.map(r => <option key={r}>{r}</option>)}
        </select>
      </Field>
      <Field label="Días de visita a obra" hint="Selecciona los días que sueles ir a esta obra">
        <DiasPicker value={form.diasVisita} onChange={v => upd('diasVisita', v)} />
      </Field>

      <div style={{ margin: '6px 0 14px', padding: '12px 14px', background: '#F9F8F5', borderRadius: 10, border: '1px solid #ECEAE4' }}>
        <div style={{ fontSize: 11, textTransform: 'uppercase', letterSpacing: '0.1em', color: '#A5A5A0', fontWeight: 600, marginBottom: 12 }}>Datos para el acta de inspección</div>
        <Field label="Emplazamiento"><input placeholder="Carrer Pamplona, 93-99. 08018 Barcelona" value={form.emplazamiento} onChange={e => upd('emplazamiento', e.target.value)} /></Field>
        <Field label="Propiedad"><input placeholder="Conren Tramway Catorce, S.L.U" value={form.propiedad} onChange={e => upd('propiedad', e.target.value)} /></Field>
        <Field label="Proyectista"><input placeholder="BCRA Arquitectes Associats SLP" value={form.proyectista} onChange={e => upd('proyectista', e.target.value)} /></Field>
        <Field label="Dirección de Obra (DO)"><input placeholder="BCRA Arquitectes Associats SLP" value={form.direccionObra} onChange={e => upd('direccionObra', e.target.value)} /></Field>
        <Field label="Constructora"><input placeholder="Certis" value={form.constructora} onChange={e => upd('constructora', e.target.value)} /></Field>
        <Field label="DEO firmante"><input placeholder="Nombre del director de ejecución" value={form.deoFirmante} onChange={e => upd('deoFirmante', e.target.value)} /></Field>
        <Field label="Fecha CFO (Certificat Final d'Obra)"><input type="date" value={form.fechaCFO} onChange={e => upd('fechaCFO', e.target.value)} /></Field>
        <Field label="Logo adicional en la cabecera del Acta VO" hint="Sale a la izquierda del logo de PLAAT. Déjalo vacío para no mostrar ninguno.">
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            {form.logoClienteB64 && (
              <img src={form.logoClienteB64} alt="" style={{ height: 32, maxWidth: 120, objectFit: 'contain', border: '1px solid #E0DFD9', borderRadius: 6, padding: 4, background: '#fff' }} />
            )}
            <Btn onClick={() => pickLogoCliente(b64 => upd('logoClienteB64', b64))}>{form.logoClienteB64 ? 'Cambiar' : 'Subir logo'}</Btn>
            {form.logoClienteB64 && <Btn onClick={() => upd('logoClienteB64', '')}>Quitar</Btn>}
          </div>
        </Field>
      </div>
    </Modal>
  );
}

// ─── MÓDULO: Inspecciones ─────────────────────────────────────────────────────

// ─── PLANOS DE INSPECCIÓN ─────────────────────────────────────────────────────

async function loadPdfJs() {
  if (window.pdfjsLib) return window.pdfjsLib;
  await new Promise((res, rej) => {
    const s = document.createElement('script');
    s.src = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.16.105/pdf.min.js';
    s.onload = res; s.onerror = () => rej(new Error('No se pudo cargar PDF.js'));
    document.head.appendChild(s);
  });
  window.pdfjsLib.GlobalWorkerOptions.workerSrc =
    'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.16.105/pdf.worker.min.js';
  return window.pdfjsLib;
}

async function pdfFileToImgData(file) {
  const lib = await loadPdfJs();
  const ab  = await file.arrayBuffer();
  const pdf  = await lib.getDocument({ data: new Uint8Array(ab) }).promise;
  const page = await pdf.getPage(1);
  const vp   = page.getViewport({ scale: 1.5 });
  const canvas = document.createElement('canvas');
  canvas.width = vp.width; canvas.height = vp.height;
  await page.render({ canvasContext: canvas.getContext('2d'), viewport: vp }).promise;
  return { imgData: canvas.toDataURL('image/jpeg', 0.65), w: canvas.width, h: canvas.height };
}

function comprimirImagen(file) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = ev => {
      const img = new Image();
      img.onload = () => {
        const MAX = 1200;  // reducido para ahorrar espacio
        const sc  = Math.min(1, MAX / Math.max(img.width, img.height));
        const c   = document.createElement('canvas');
        c.width = Math.round(img.width * sc);
        c.height = Math.round(img.height * sc);
        c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
        res({ imgData: c.toDataURL('image/jpeg', 0.60), w: c.width, h: c.height });
      };
      img.onerror = rej;
      img.src = ev.target.result;
    };
    r.onerror = rej;
    r.readAsDataURL(file);
  });
}

// ─── Actas de inspección genéricas (historial por obra) ─────────────────────
const ESTADOS_INSP_ACTA = {
  ok:         { label: 'Correcto',    bg: '#E8F5E0', color: '#2D5E10' },
  incidencia: { label: 'Incidencia',  bg: '#FDECEC', color: '#8A1F1F' },
  info:       { label: 'Informativo', bg: '#EEEDE7', color: '#52524E' },
};

function FormActaInspeccion({ obra, acta, onGuardar, onCerrar, onExportar }) {
  const isMobile = useIsMobile();
  const nextNum = acta ? acta.num : ((obra.actasInsp || []).length + 1);
  const [a, setA] = useState(() => acta || {
    id: uid(), num: nextNum, fecha: today(), temas: [], creadaEn: now(),
  });
  const [confirmacion, setConfirmacion] = useState(null);

  function upd(k, v) { setA(prev => ({ ...prev, [k]: v })); }

  function addTema() {
    setA(prev => ({ ...prev, temas: [...prev.temas, {
      id: uid(), num: `N${prev.temas.length + 1}`, titulo: '', descripcion: '', estado: 'incidencia', fotos: [],
    }]}));
  }
  function updTema(id, k, v) {
    setA(prev => ({ ...prev, temas: prev.temas.map(t => t.id === id ? { ...t, [k]: v } : t) }));
  }
  function delTema(id) { setA(prev => ({ ...prev, temas: prev.temas.filter(t => t.id !== id) })); setConfirmacion(null); }
  function addFoto(temaId) {
    pickFiles('image/*', f => setA(prev => ({ ...prev, temas: prev.temas.map(t => t.id === temaId ? { ...t, fotos: [...(t.fotos||[]), f] } : t) })), obra?.id);
  }
  function delFoto(temaId, fotoId) {
    setA(prev => ({ ...prev, temas: prev.temas.map(t => t.id === temaId ? { ...t, fotos: (t.fotos||[]).filter(f => f.id !== fotoId) } : t) }));
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', height: '100%', background: '#FFFFFF', borderRadius: 16, overflow: 'hidden', boxShadow: '0 1px 3px rgba(0,0,0,0.06)' }}>
      {/* Cabecera */}
      <div style={{ background: '#1A1A17', padding: '16px 20px', display: 'flex', alignItems: 'center', gap: 12, flexShrink: 0 }}>
        <button onClick={onCerrar} style={{ background: 'none', border: 'none', color: 'rgba(255,255,255,0.6)', fontSize: 15, cursor: 'pointer', padding: 0, flexShrink: 0 }}>←</button>
        <div style={{ flex: 1 }}>
          <div style={{ fontSize: 15, fontWeight: 700, color: '#F2F1ED', display: 'flex', alignItems: 'baseline', gap: 6 }}>
            Acta de inspección <span style={{ color: '#8AA88A' }}>Nº {String(a.num).padStart(2,'0')}</span>
          </div>
          <div style={{ fontSize: 11, color: 'rgba(255,255,255,0.4)', marginTop: 2 }}>{obra.nombre}</div>
        </div>
        <button onClick={() => onGuardar(a)} style={{ padding: '8px 18px', borderRadius: 11, border: 'none', background: '#5A7D5A', color: '#fff', fontSize: 13, fontWeight: 600, cursor: 'pointer' }}>Guardar</button>
      </div>

      {/* Cuerpo */}
      <div style={{ flex: 1, overflowY: 'auto', padding: '18px 20px', display: 'flex', flexDirection: 'column', gap: 16 }}>

        {/* Nº y fecha */}
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
          <Field label="Nº de acta">
            <input type="number" min="1" value={a.num} onChange={e => upd('num', Math.max(1, parseInt(e.target.value||'1',10)))} />
          </Field>
          <Field label="Fecha de inspección">
            <input type="date" value={a.fecha} onChange={e => upd('fecha', e.target.value)} />
          </Field>
        </div>

        {/* Tabla resumen de temas tratados */}
        <div style={{ background: '#F7F6F3', borderRadius: 12, border: '1px solid #E6E4DD', overflow: 'hidden' }}>
          <div style={{ background: '#1A1A17', padding: '10px 14px', display: 'flex', alignItems: 'center', gap: 8 }}>
            <span style={{ fontSize: 12, fontWeight: 700, color: '#F2F1ED', letterSpacing: '0.05em' }}>TEMAS TRATADOS</span>
            <span style={{ fontSize: 11, color: 'rgba(255,255,255,0.4)', marginLeft: 'auto' }}>{a.temas.length} tema{a.temas.length !== 1 ? 's' : ''}</span>
          </div>
          {a.temas.length === 0 && <div style={{ padding: '14px', fontSize: 13, color: '#A5A5A0', textAlign: 'center' }}>Sin temas todavía — añade uno abajo</div>}
          {a.temas.map((t, i) => (
            <div key={t.id} style={{ display: 'flex', alignItems: 'center', gap: 10, padding: '10px 14px', borderTop: i > 0 ? '1px solid #E6E4DD' : 'none', background: '#fff' }}>
              <span style={{ width: 32, height: 32, borderRadius: 8, background: '#1A1A17', color: '#F2F1ED', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 12, fontWeight: 700, flexShrink: 0 }}>{t.num}</span>
              <input value={t.titulo} onChange={e => updTema(t.id,'titulo',e.target.value)} placeholder="Título del tema..." style={{ flex: 1, fontWeight: 600, fontSize: 13 }} />
              <select value={t.estado} onChange={e => updTema(t.id,'estado',e.target.value)} style={{ fontSize: 11, padding: '4px 8px', borderRadius: 20, border: `1px solid ${ESTADOS_INSP_ACTA[t.estado]?.color}30`, background: ESTADOS_INSP_ACTA[t.estado]?.bg, color: ESTADOS_INSP_ACTA[t.estado]?.color, fontWeight: 600, width: 'auto' }}>
                {Object.entries(ESTADOS_INSP_ACTA).map(([k,v]) => <option key={k} value={k}>{v.label}</option>)}
              </select>
              <button onClick={() => setConfirmacion({ titulo: 'Eliminar tema', texto: `Vas a eliminar "${t.titulo||'este tema'}".`, onSi: () => delTema(t.id) })} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#C4C3BE', fontSize: 18, lineHeight: 1, flexShrink: 0 }}>×</button>
            </div>
          ))}
          <div style={{ padding: '10px 14px', borderTop: a.temas.length > 0 ? '1px solid #E6E4DD' : 'none' }}>
            <button onClick={addTema} style={{ width: '100%', padding: '9px', borderRadius: 9, border: '1.5px dashed #E0DFD9', background: 'transparent', cursor: 'pointer', fontSize: 13, color: '#6B6B66', fontWeight: 500 }}>+ Añadir tema</button>
          </div>
        </div>

        {/* Desarrollo de cada tema */}
        {a.temas.map((t, i) => (
          <div key={t.id} style={{ background: '#fff', borderRadius: 14, border: '1px solid #E6E4DD', overflow: 'hidden' }}>
            <div style={{ background: '#F0EFE9', padding: '10px 14px', display: 'flex', alignItems: 'center', gap: 8 }}>
              <span style={{ width: 28, height: 28, borderRadius: 7, background: '#1A1A17', color: '#F2F1ED', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 12, fontWeight: 700, flexShrink: 0 }}>{t.num}</span>
              <span style={{ fontSize: 13, fontWeight: 700, color: '#16160F', flex: 1 }}>{t.titulo || 'Sin título'}</span>
              <span style={{ fontSize: 11, padding: '3px 10px', borderRadius: 20, background: ESTADOS_INSP_ACTA[t.estado]?.bg, color: ESTADOS_INSP_ACTA[t.estado]?.color, fontWeight: 600 }}>{ESTADOS_INSP_ACTA[t.estado]?.label}</span>
            </div>
            <div style={{ padding: '14px' }}>
              <Field label="Descripción detallada">
                <TA value={t.descripcion} onChange={e => updTema(t.id,'descripcion',e.target.value)} placeholder="Describe la incidencia, qué se observa, qué se solicita a la EC..." style={{ minHeight: 90 }} />
              </Field>
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8, marginTop: 4 }}>
                {(t.fotos||[]).map(ft => (
                  <div key={ft.id} style={{ position: 'relative', width: 80, height: 60 }}>
                    <img src={fotoSrc(ft)} alt="" style={{ width: '100%', height: '100%', objectFit: 'cover', borderRadius: 9, display: 'block' }} />
                    <button onClick={() => setConfirmacion({ titulo: 'Eliminar foto', texto: 'Vas a eliminar esta foto del tema.', onSi: () => { delFoto(t.id, ft.id); setConfirmacion(null); } })} style={{ position: 'absolute', top: 3, right: 3, background: 'rgba(0,0,0,0.55)', color: '#fff', border: 'none', borderRadius: '50%', width: 18, height: 18, cursor: 'pointer', fontSize: 11, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>×</button>
                  </div>
                ))}
                <button onClick={() => addFoto(t.id)} style={{ width: 80, height: 60, borderRadius: 9, border: '1.5px dashed #E0DFD9', background: '#FAFAF8', cursor: 'pointer', fontSize: 11, color: '#9B9B97' }}>+ foto</button>
              </div>
            </div>
          </div>
        ))}
      </div>

      {/* Pie */}
      <div style={{ borderTop: '1px solid #ECEAE4', padding: '14px 20px', display: 'flex', gap: 10, flexShrink: 0, background: '#fff' }}>
        <Btn onClick={onCerrar} full>Cerrar</Btn>
        <Btn primary full onClick={() => { onGuardar(a); onExportar(a); }}>↓ Exportar PDF</Btn>
      </div>
      {confirmacion && <ConfirmMini titulo={confirmacion.titulo} texto={confirmacion.texto} onSi={confirmacion.onSi} onNo={() => setConfirmacion(null)} />}
    </div>
  );
}

// ─── Generador PDF Acta Inspección ────────────────────────────────────────────
async function generarActaInspeccion(obra, acta) {
  if (!window.jspdf) {
    await new Promise((res, rej) => {
      const s = document.createElement('script');
      s.src = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
      s.onload = res; s.onerror = () => rej(new Error('No se pudo cargar jsPDF'));
      document.head.appendChild(s);
    });
  }
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
  const PW = 210, PH = 297, M = 14, CW = PW - M * 2;
  const LW = 0.25;
  const GRIS_CAB = [230, 230, 225];
  const GRIS_TEMA = [217, 217, 212];
  const num = String(acta.num).padStart(2, '0');
  const fechaStr = acta.fecha ? new Date(acta.fecha).toLocaleDateString('es-ES', { day: '2-digit', month: '2-digit', year: 'numeric' }) : '';
  const temas = acta.temas || [];

  // ── Utilidades ────────────────────────────────────────────────────────────
  function sl() { doc.setLineWidth(LW); doc.setDrawColor(0, 0, 0); }

  function cabecera() {
    // Textos cabecera izquierda
    doc.setFont('helvetica', 'bold'); doc.setFontSize(7.5); doc.setTextColor(0, 0, 0);
    doc.text(`PARTE DE INSPECCIÓN Nº: ${num}`, M, 8);
    doc.setFont('helvetica', 'normal');
    doc.text(`FECHA PARTE INSPECCIÓN: ${fechaStr}`, M, 12);
    // Logo derecha — solo texto, sin caja ni fondo
    doc.setFont('helvetica', 'bold'); doc.setFontSize(22); doc.setTextColor(0, 0, 0);
    doc.text('Plaat.', PW - M, 12, { align: 'right' });
    // Línea separadora
    sl(); doc.line(M, 15, PW - M, 15);
  }

  function pie() {
    sl(); doc.line(M, PH - 10, PW - M, PH - 10);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(7); doc.setTextColor(80, 80, 80);
    doc.text('Plaat Arquitectura Técnica', M, PH - 6);
    doc.text('Barcelona \u2013 Madrid', PW / 2, PH - 6, { align: 'center' });
    doc.text('www.plaat.es', PW - M, PH - 6, { align: 'right' });
  }

  function calcH(txt, w, sz, minH) {
    doc.setFontSize(sz || 8.5);
    const lines = doc.splitTextToSize(String(txt || ''), w - 4);
    return Math.max(minH || 7, lines.length * ((sz || 8.5) * 0.3528 + 0.8) + 4);
  }

  function celda(x, y, w, h, txt, opts = {}) {
    const sz = opts.sz || 8.5;
    const bold = opts.bold || false;
    const fill = opts.fill;
    sl();
    if (fill) { doc.setFillColor(...fill); doc.rect(x, y, w, h, 'FD'); }
    else doc.rect(x, y, w, h);
    if (!txt && txt !== 0) return;
    doc.setFont('helvetica', bold ? 'bold' : 'normal');
    doc.setFontSize(sz); doc.setTextColor(0, 0, 0);
    const lines = doc.splitTextToSize(String(txt), w - 4);
    const lineH = sz * 0.3528 + 0.8;
    const totalH = lines.length * lineH;
    let ty = y + (h - totalH) / 2 + sz * 0.3528;
    lines.forEach(l => { doc.text(l, x + 2, ty); ty += lineH; });
  }

  // ══════════════════════════════════════════════════════════════════════════
  // PÁGINA 1 — Portada + datos de obra
  // ══════════════════════════════════════════════════════════════════════════
  cabecera(); pie();
  let y = 20;

  // Banda título
  doc.setFillColor(...GRIS_TEMA); sl();
  doc.rect(M, y, CW - 32, 9, 'FD');
  doc.rect(M + CW - 32, y, 32, 9, 'FD');
  doc.setFont('helvetica', 'bold'); doc.setFontSize(10); doc.setTextColor(0, 0, 0);
  doc.text('ACTA DE INSPECCIÓN DE OBRA', M + 3, y + 6.2);
  doc.text(`NÚM.: ${num}`, M + CW - 30, y + 6.2);
  y += 9;

  // OBRA + EMPLAZAMIENTO
  [['OBRA', obra.nombre || ''], ['EMPLAZAMIENTO', obra.emplazamiento || obra.direccion || '']].forEach(([k, v]) => {
    const h = calcH(v, CW - 36, 8.5, 8);
    celda(M, y, 36, h, k, { bold: true, fill: GRIS_CAB });
    celda(M + 36, y, CW - 36, h, v);
    y += h;
  });
  y += 6;

  // Datos de la obra
  doc.setFont('helvetica', 'bold'); doc.setFontSize(9); doc.setTextColor(0, 0, 0);
  doc.text('DATOS DE LA OBRA:', M, y); y += 5;
  [
    ['PROPIEDAD',    obra.propiedad || ''],
    ['PROYECTISTA',  obra.proyectista || ''],
    ['DO',           obra.direccionObra || ''],
    ['DEO',          'PLAAT ARQUITECTURA TÉCNICA S.L.'],
    ['CONSTRUCTORA', obra.constructora || ''],
  ].forEach(([k, v]) => {
    const h = calcH(v, CW - 36, 8.5, 8);
    celda(M, y, 36, h, k, { bold: true, fill: GRIS_CAB });
    celda(M + 36, y, CW - 36, h, v);
    y += h;
  });

  // Fecha firma
  y += 8;
  doc.setFont('helvetica', 'bold'); doc.setFontSize(9); doc.setTextColor(0, 0, 0);
  doc.text('FECHA FIRMA:', M, y); y += 5;
  const soloFecha = acta.fecha ? new Date(acta.fecha).toLocaleDateString('es-ES', { day: 'numeric', month: 'long', year: 'numeric' }) : '';
  doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5);
  doc.text(soloFecha, M, y); y += 14;

  // Firma portada
  doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5); doc.setTextColor(0, 0, 0);
  doc.text('DIRECTOR DE EJECUCIÓN DE OBRA', M, y); y += 5;
  if (obra.deoFirmante) { doc.setFont('helvetica', 'normal'); doc.text(obra.deoFirmante, M, y); }

  // ══════════════════════════════════════════════════════════════════════════
  // PÁGINA 2 — Aspecto revisado + tabla temas + intro incidencias
  // ══════════════════════════════════════════════════════════════════════════
  doc.addPage(); cabecera(); pie();
  y = 20;

  // Aspecto revisado
  doc.setFont('helvetica', 'bold'); doc.setFontSize(9); doc.setTextColor(0, 0, 0);
  doc.text('Aspecto revisado:', M, y); y += 5;
  doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5);
  const introAsp = 'Durante la visita realizada, se han revisado los siguientes aspectos:';
  doc.text(doc.splitTextToSize(introAsp, CW), M, y); y += 7;

  // Tabla temas tratados — cabecera
  const COL_N = 18, COL_T = CW - COL_N;
  // Cabecera tabla Pg2 — N.º centrado
  doc.setFillColor(...GRIS_CAB); doc.setDrawColor(0,0,0); doc.setLineWidth(LW);
  doc.rect(M, y, COL_N, 7, 'FD');
  doc.setFont('helvetica','bold'); doc.setFontSize(8.5); doc.setTextColor(0,0,0);
  const nwCab = doc.getTextWidth('N.º');
  doc.text('N.º', M + (COL_N - nwCab) / 2, y + 5);
  celda(M + COL_N, y, COL_T, 7, 'TEMAS TRATADOS', { bold: true, fill: GRIS_CAB });
  y += 7;

  temas.forEach(t => {
    const h = calcH(t.titulo, COL_T, 8.5, 9);
    // Nº centrado horizontal y vertical
    doc.setFillColor(255,255,255); doc.setDrawColor(0,0,0); doc.setLineWidth(LW);
    doc.rect(M, y, COL_N, h);
    doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5); doc.setTextColor(0, 0, 0);
    const nw = doc.getTextWidth(t.num || '');
    doc.text(t.num || '', M + (COL_N - nw) / 2, y + h / 2 + 1.5);
    celda(M + COL_N, y, COL_T, h, t.titulo, { bold: true });
    y += h;
  });
  y += 8;

  // Intro incidencias
  doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5); doc.setTextColor(0, 0, 0);
  doc.text('Incidencias detectadas:', M, y); y += 5;
  doc.setFont('helvetica', 'normal');
  [
    'Las incidencias detectadas, deberán subsanarse y dar respuesta a la DEO.',
    'Para ello deberán rellenar los datos solicitados en cada una de las incidencias detectadas y enviar fotografías a la DEO con las rectificaciones.',
    'Se adjuntan tablas con las incidencias detectadas.',
  ].forEach(txt => {
    const ll = doc.splitTextToSize(txt, CW);
    doc.text(ll, M, y); y += ll.length * 4.6 + 2;
  });
  y += 4;
  const txtBase = 'Este Acta de Inspección de obra se ha llevado a cabo en base a las inspecciones y muestreos realizados por el DEO en la fecha indicada y en base a Partes de Inspección procedimentados.';
  const llBase = doc.splitTextToSize(txtBase, CW);
  doc.text(llBase, M, y);

  // ══════════════════════════════════════════════════════════════════════════
  // PÁGINA 3+ — Zonas revisadas (desarrollo por tema)
  // ══════════════════════════════════════════════════════════════════════════
  if (temas.length > 0) {
    doc.addPage(); cabecera(); pie();
    y = 20;

    doc.setFont('helvetica', 'bold'); doc.setFontSize(10); doc.setTextColor(0, 0, 0);
    doc.text('1. ZONAS REVISADAS', M, y); y += 8;

    // Dimensiones estándar fijas
    const FOTO_W = (CW - 10) / 2;
    const FOTO_H = 58;
    const FOTO_GAP = 6;
    const PAD = 4;
    const lineHTit = 9 * 0.3528 + 0.8;
    const lineHDesc = 8.5 * 0.3528 + 0.8;

    temas.forEach((t, tIdx) => {
      // 2 temas por página — salto cada 2
      if (tIdx > 0 && tIdx % 2 === 0) {
        doc.addPage(); cabecera(); pie(); y = 20;
      }

      const fotos = t.fotos || [];
      const filasFoto = Math.ceil(fotos.length / 2);

      doc.setFont('helvetica', 'bold'); doc.setFontSize(9);
      const titLines = doc.splitTextToSize(t.titulo || '', COL_T - 6);
      const hTit = Math.max(9, titLines.length * lineHTit + 4);

      doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5);
      const descLines = t.descripcion ? doc.splitTextToSize(t.descripcion, CW - PAD * 2) : [];
      const hDesc = descLines.length > 0 ? descLines.length * lineHDesc + PAD * 2 : PAD * 2;
      const hFotos = filasFoto > 0 ? filasFoto * (FOTO_H + PAD) + PAD : 0;
      const hCuerpo = hDesc + hFotos;

      // ── Cabecera gris ────────────────────────────────────────────────────
      doc.setFillColor(230, 230, 225); doc.setDrawColor(0, 0, 0); doc.setLineWidth(LW);
      doc.rect(M, y, COL_N, hTit, 'FD');
      doc.setFont('helvetica', 'bold'); doc.setFontSize(9); doc.setTextColor(0, 0, 0);
      const nw = doc.getTextWidth(t.num || '');
      doc.text(t.num || '', M + (COL_N - nw) / 2, y + hTit / 2 + 1.8);

      doc.setFillColor(230, 230, 225); doc.setDrawColor(0, 0, 0); doc.setLineWidth(LW);
      doc.rect(M + COL_N, y, COL_T, hTit, 'FD');
      doc.setFont('helvetica', 'bold'); doc.setFontSize(9); doc.setTextColor(0, 0, 0);
      let tyTit = y + (hTit - titLines.length * lineHTit) / 2 + 9 * 0.3528;
      titLines.forEach(l => { doc.text(l, M + COL_N + 3, tyTit); tyTit += lineHTit; });
      y += hTit;

      // ── Cuerpo: UN solo rectángulo con texto + fotos ──────────────────────
      doc.setFillColor(255, 255, 255); doc.setDrawColor(0, 0, 0); doc.setLineWidth(LW);
      doc.rect(M, y, CW, hCuerpo);
      let cy = y + PAD;

      // Texto justificado
      if (descLines.length > 0) {
        doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5); doc.setTextColor(0, 0, 0);
        descLines.forEach((line, idx) => {
          const isLast = idx === descLines.length - 1;
          const words = line.split(' ');
          if (!isLast && words.length > 1) {
            const wordsW = words.reduce((s, w) => s + doc.getTextWidth(w), 0);
            const spaceW = (CW - PAD * 2 - wordsW) / (words.length - 1);
            let wx = M + PAD;
            words.forEach(w => { doc.text(w, wx, cy + 8.5 * 0.3528); wx += doc.getTextWidth(w) + spaceW; });
          } else {
            doc.text(line, M + PAD, cy + 8.5 * 0.3528);
          }
          cy += lineHDesc;
        });
        cy += PAD;
      }

      // Fotos centradas sin marcos propios
      for (let fi = 0; fi < fotos.length; fi += 2) {
        const pair = [fotos[fi], fotos[fi + 1]].filter(Boolean);
        const totalW = pair.length === 2 ? FOTO_W * 2 + FOTO_GAP : FOTO_W;
        const startX = M + (CW - totalW) / 2;
        pair.forEach((f, pi) => {
          try {
            const pr = doc.getImageProperties(f.url||f.data);
            const ratio = pr.width / pr.height;
            let iw = FOTO_W, ih = FOTO_H;
            if (ratio > FOTO_W / FOTO_H) ih = FOTO_W / ratio;
            else iw = FOTO_H * ratio;
            const fx = startX + pi * (FOTO_W + FOTO_GAP);
            doc.addImage(f.data, 'JPEG', fx + (FOTO_W - iw) / 2, cy + (FOTO_H - ih) / 2, iw, ih);
          } catch (e) {}
        });
        cy += FOTO_H + PAD;
      }

      y += hCuerpo + 6;
    });

    // ── Tabla firma — SIEMPRE al final de todo ─────────────────────────────
    // Forzar nueva página si no cabe
    if (y + 50 > PH - 16) { doc.addPage(); cabecera(); pie(); y = 20; }
    y += 4;

    // Nota contratista
    doc.setFont('helvetica', 'italic'); doc.setFontSize(8); doc.setTextColor(0, 0, 0);
    const notaTxt = 'NOTA: El contratista ha sido informado por la DF y se compromete a la ejecución de las medidas correctoras necesarias.';
    const notaLL = doc.splitTextToSize(notaTxt, CW);
    doc.text(notaLL, M, y); y += notaLL.length * 4.2 + 6;

    // Tabla rectificación
    const colsRect = [['Rectificado Día', 40], ['Responsable \u2013 Nombre', 80], ['Firma', CW - 120]];
    let cx = M;
    colsRect.forEach(([label, w]) => {
      celda(cx, y, w, 7, label, { bold: true, fill: GRIS_CAB });
      cx += w;
    });
    y += 7;
    cx = M;
    colsRect.forEach(([, w]) => { sl(); doc.rect(cx, y, w, 18); cx += w; });
    y += 24;

    // Firma DEO
    y += 6;
    doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5); doc.setTextColor(0, 0, 0);
    doc.text('DIRECTOR DE EJECUCIÓN DE OBRA', M, y); y += 5;
    if (obra.deoFirmante) { doc.setFont('helvetica', 'normal'); doc.text(obra.deoFirmante, M, y); }
  }

  // Pie en todas las páginas
  const total = doc.getNumberOfPages();
  for (let p = 1; p <= total; p++) { doc.setPage(p); pie(); }

  // iOS Safari no permite descargas programáticas — abrir en nueva pestaña
  const pdfBlob = doc.output('blob');
  const url = URL.createObjectURL(pdfBlob);
  window.open(url, '_blank');
  // 10 minutos en vez de 10 segundos: si se revoca demasiado pronto, el botón "Guardar" del
  // visor de PDF del navegador falla con un error de red porque la URL ya no existe.
  setTimeout(() => URL.revokeObjectURL(url), 600000);
}


function ModuloInspecciones({ obra, onSave }) {
  const isMobile = useIsMobile();
  const [disciplinaActiva,    setDisciplinaActiva]    = useState(null);
  const [showNuevaDisciplina, setShowNuevaDisciplina] = useState(false);
  const [showNuevoPunto,      setShowNuevoPunto]      = useState(false);
  const [nombreDisciplina,    setNombreDisciplina]    = useState('');
  const [nombrePunto,         setNombrePunto]         = useState('');
  const [confirmacion,        setConfirmacion]         = useState(null); // {titulo,texto,onSi}
  const [menuDisciplina,      setMenuDisciplina]       = useState(false);
  const [actaActiva,          setActaActiva]           = useState(null); // acta abierta en el formulario (objeto o 'nueva')
  const [generandoActa,       setGenerandoActa]        = useState(false);

  const actas = obra.actasInsp || [];

  async function guardarActa(acta) {
    const existe = actas.some(x => x.id === acta.id);
    const nuevas = existe ? actas.map(x => x.id === acta.id ? acta : x) : [acta, ...actas];
    // Guardar en Supabase directamente
    try {
      await window.db.upsertModulo('actas_insp', { id: acta.id, obra_id: obra.id, data: acta, updated_at: now() });
    } catch(e) { console.error('Error guardando acta:', e); }
    onSave({ ...obra, actasInsp: nuevas });
    setActaActiva(acta);
  }

  async function eliminarActa(id) {
    // Eliminar de Supabase directamente
    try {
      await window.db.deleteModulo('actas_insp', id);
    } catch(e) { console.error('Error eliminando acta:', e); }
    onSave({ ...obra, actasInsp: actas.filter(x => x.id !== id) });
    setConfirmacion(null);
  }
  async function exportarActa(acta) {
    setGenerandoActa(true);
    try { await generarActaInspeccion(obra, acta); }
    catch (e) { alert('Error al exportar: ' + e.message); }
    setGenerandoActa(false);
  }

  const disciplina = obra.disciplinas.find(d => d.id === disciplinaActiva);

  function addDisciplina() {
    if (!nombreDisciplina.trim()) return;
    const nueva = { id: uid(), nombre: nombreDisciplina.trim(), puntos: [] };
    onSave({ ...obra, disciplinas: [...obra.disciplinas, nueva] });
    setNombreDisciplina('');
    setShowNuevaDisciplina(false);
    setDisciplinaActiva(nueva.id);
  }

  function deleteDisciplina(id) {
    onSave({ ...obra, disciplinas: obra.disciplinas.filter(d => d.id !== id) });
    if (disciplinaActiva === id) setDisciplinaActiva(null);
  }

  function addPunto() {
    if (!nombrePunto.trim() || !disciplinaActiva) return;
    const punto = { id: uid(), nombre: nombrePunto.trim(), estado: 'pendiente', notas: '', fecha: '' };
    const disciplinas = obra.disciplinas.map(d => d.id === disciplinaActiva ? { ...d, puntos: [...d.puntos, punto] } : d);
    onSave({ ...obra, disciplinas });
    setNombrePunto('');
    setShowNuevoPunto(false);
  }

  function updatePuntoEstado(puntoId, estado) {
    const disciplinas = obra.disciplinas.map(d => d.id === disciplinaActiva
      ? { ...d, puntos: d.puntos.map(p => p.id === puntoId ? { ...p, estado, fecha: estado !== 'pendiente' ? today() : '' } : p) }
      : d
    );
    onSave({ ...obra, disciplinas });
  }

  function deletePunto(puntoId) {
    const disciplinas = obra.disciplinas.map(d => d.id === disciplinaActiva
      ? { ...d, puntos: d.puntos.filter(p => p.id !== puntoId) }
      : d
    );
    onSave({ ...obra, disciplinas });
  }

  const totalPuntos     = obra.disciplinas.reduce((s, d) => s + d.puntos.length, 0);
  const inspeccionados  = obra.disciplinas.reduce((s, d) => s + d.puntos.filter(p => p.estado === 'inspeccionado').length, 0);
  const conIncidencia   = obra.disciplinas.reduce((s, d) => s + d.puntos.filter(p => p.estado === 'incidencia').length, 0);

  // Si hay un acta abierta, el formulario reemplaza toda la vista (como Acta VO)
  if (actaActiva) {
    return (
      <>
        <FormActaInspeccion
          obra={obra}
          acta={actaActiva === 'nueva' ? null : actaActiva}
          onGuardar={guardarActa}
          onCerrar={() => setActaActiva(null)}
          onExportar={exportarActa}
        />
        {confirmacion && <ConfirmMini titulo={confirmacion.titulo} texto={confirmacion.texto} onSi={confirmacion.onSi} onNo={() => setConfirmacion(null)} />}
      </>
    );
  }

  return (
    <>
      {/* ── Actas de inspección ── */}
      <div style={{ background: '#fff', borderRadius: 16, boxShadow: '0 1px 2px rgba(0,0,0,0.04), 0 3px 12px rgba(0,0,0,0.04)', padding: isMobile ? '14px 15px' : '16px 18px', marginBottom: 12 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10, marginBottom: actas.length ? 12 : 0 }}>
          <div style={{ flex: 1 }}>
            <div style={{ fontSize: 13, fontWeight: 600, color: '#16160F' }}>Actas de inspección</div>
            <div style={{ fontSize: 11.5, color: '#9B9B97', marginTop: 1 }}>{actas.length ? `${actas.length} acta${actas.length !== 1 ? 's' : ''} registrada${actas.length !== 1 ? 's' : ''}` : 'Aún no hay actas'}</div>
          </div>
          <button onClick={() => setActaActiva('nueva')} className="tap" style={{ display: 'inline-flex', alignItems: 'center', gap: 5, padding: '8px 15px', borderRadius: 11, border: '1.5px solid #5A7D5A', background: '#5A7D5A', color: '#fff', fontSize: 13, fontWeight: 600, cursor: 'pointer', whiteSpace: 'nowrap' }}>
            + Crear acta de inspección
          </button>
        </div>
        {actas.length > 0 && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
            {actas.map(act => {
              const nInc = (act.temas || []).filter(t => t.estado === 'incidencia').length;
              return (
                <div key={act.id} className="hov-row" style={{ display: 'flex', alignItems: 'center', gap: 10, padding: '10px 12px', borderRadius: 11, border: '1px solid #ECEAE4', cursor: 'pointer' }}
                  onClick={() => setActaActiva(act)}>
                  <span style={{ width: 30, height: 30, borderRadius: 9, background: '#1A1A17', color: '#F2F1ED', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 12, fontWeight: 600, flexShrink: 0 }}>{String(act.num).padStart(2, '0')}</span>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontSize: 13, fontWeight: 500, color: '#16160F' }}>Acta Nº {String(act.num).padStart(2, '0')}</div>
                    <div style={{ fontSize: 11.5, color: '#9B9B97' }}>{fmtDate(act.fecha)} · {(act.temas || []).length} incidencia{(act.temas || []).length !== 1 ? 's' : ''}{nInc > 0 ? ` · ${nInc} abierta${nInc !== 1 ? 's' : ''}` : ''}</div>
                  </div>
                  <button onClick={e => { e.stopPropagation(); exportarActa(act); }} disabled={generandoActa} title="Exportar PDF" style={{ background: 'none', border: '1px solid #E6E4DD', borderRadius: 9, padding: '5px 10px', cursor: 'pointer', fontSize: 12, color: '#6B6B66', flexShrink: 0 }}>↓ PDF</button>
                  <button onClick={e => { e.stopPropagation(); setConfirmacion({ titulo: 'Eliminar acta', texto: `Vas a eliminar el Acta Nº ${String(act.num).padStart(2, '0')}. Esta acción no se puede deshacer.`, onSi: () => eliminarActa(act.id) }); }} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#C4C3BE', fontSize: 18, padding: '0 2px', lineHeight: 1, flexShrink: 0 }}>×</button>
                </div>
              );
            })}
          </div>
        )}
      </div>

    <div style={{ display: isMobile ? 'flex' : 'grid', flexDirection: isMobile ? 'column' : undefined, gridTemplateColumns: isMobile ? undefined : '220px 1fr', gap: 12, height: isMobile ? 'auto' : '100%' }}>
      {/* Panel izquierdo: disciplinas (en móvil, solo si no hay disciplina abierta) */}
      {(!isMobile || !disciplina) && (
      <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '12px', display: 'flex', flexDirection: 'column', gap: 4 }}>
        <div style={{ fontSize: 11, textTransform: 'uppercase', letterSpacing: '0.1em', color: '#A5A5A0', fontWeight: 500, padding: '2px 6px 8px' }}>
          Disciplinas
        </div>

        {obra.disciplinas.length === 0 && (
          <div style={{ fontSize: 12, color: '#A5A5A0', padding: '8px 6px' }}>Sin disciplinas todavía</div>
        )}

        {obra.disciplinas.map(d => {
          const pts   = d.puntos.length;
          const insp  = d.puntos.filter(p => p.estado === 'inspeccionado').length;
          const inc   = d.puntos.filter(p => p.estado === 'incidencia').length;
          const activa = disciplinaActiva === d.id;
          return (
            <div key={d.id} onClick={() => setDisciplinaActiva(d.id)} style={{ padding: '8px 10px', borderRadius: 8, cursor: 'pointer', background: activa ? '#F0EFEA' : 'transparent', border: `1px solid ${activa ? '#C5C4BE' : 'transparent'}` }} className={activa ? '' : 'hov-row'}>
              <div style={{ fontSize: 13, fontWeight: activa ? 500 : 400, color: '#18180F', marginBottom: 3 }}>{d.nombre}</div>
              <div style={{ display: 'flex', gap: 6, fontSize: 11, color: '#A5A5A0' }}>
                <span>{insp}/{pts} insp.</span>
                {inc > 0 && <span style={{ color: '#8A1F1F', display: 'inline-flex', alignItems: 'center', gap: 3 }}><Icon name="warning" size={10} /> {inc}</span>}
              </div>
            </div>
          );
        })}

        {showNuevaDisciplina ? (
          <div style={{ padding: '6px 4px', display: 'flex', flexDirection: 'column', gap: 6, marginTop: 4 }}>
            <input autoFocus placeholder="Nombre disciplina" value={nombreDisciplina} onChange={e => setNombreDisciplina(e.target.value)} onKeyDown={e => e.key === 'Enter' && addDisciplina()} style={{ fontSize: 12 }} />
            <div style={{ display: 'flex', gap: 5 }}>
              <Btn sm full primary disabled={!nombreDisciplina.trim()} onClick={addDisciplina}>Añadir</Btn>
              <Btn sm onClick={() => { setShowNuevaDisciplina(false); setNombreDisciplina(''); }}>✕</Btn>
            </div>
          </div>
        ) : (
          <DashedBtn onClick={() => setShowNuevaDisciplina(true)}>+ Disciplina</DashedBtn>
        )}

        {/* Resumen global */}
        {totalPuntos > 0 && (
          <div style={{ marginTop: 'auto', padding: '10px 8px 0', borderTop: '1px solid #E8E7E1' }}>
            <div style={{ fontSize: 11, color: '#A5A5A0', marginBottom: 6 }}>Global</div>
            <div style={{ height: 4, background: '#ECEAE4', borderRadius: 2, marginBottom: 5 }}>
              <div style={{ width: (inspeccionados / totalPuntos * 100) + '%', height: 4, borderRadius: 2, background: '#52A124', transition: 'width .3s' }} />
            </div>
            <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 11 }}>
              <span style={{ color: '#6B6B66' }}>{inspeccionados}/{totalPuntos}</span>
              {conIncidencia > 0 && <span style={{ color: '#8A1F1F', display: 'inline-flex', alignItems: 'center', gap: 3 }}><Icon name="warning" size={10} /> {conIncidencia}</span>}
            </div>
          </div>
        )}
      </div>
      )}

      {/* Panel derecho: puntos de inspección (en móvil, solo si hay disciplina abierta) */}
      {(!isMobile || disciplina) && (
      <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '14px 16px', overflow: isMobile ? 'visible' : 'auto' }}>
        {isMobile && disciplina && (
          <button onClick={() => setDisciplinaActiva(null)} style={{ background: 'none', border: 'none', cursor: 'pointer', fontSize: 13, color: '#6B6B66', padding: '0 0 12px', display: 'flex', alignItems: 'center', gap: 5 }}>← Disciplinas</button>
        )}
        {!disciplina ? (
          <div style={{ height: '100%', display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', gap: 10, color: '#A5A5A0' }}>
            <Icon name="clipboard" size={32} style={{ color: '#C5C4BE' }} />
            <div style={{ fontSize: 13 }}>Selecciona una disciplina para ver sus puntos de control</div>
          </div>
        ) : (
          <>
            <div style={{ display: 'flex', alignItems: 'center', marginBottom: 14 }}>
              <div style={{ flex: 1 }}>
                <div style={{ fontSize: 14, fontWeight: 600 }}>{disciplina.nombre}</div>
                <div style={{ fontSize: 12, color: '#A5A5A0', marginTop: 1 }}>{disciplina.puntos.length} puntos de control</div>
              </div>
              <div style={{ position: 'relative' }}>
                <button onClick={() => setMenuDisciplina(v => !v)} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#A5A5A0', fontSize: 20, lineHeight: 1, padding: '0 4px' }}>⋮</button>
                {menuDisciplina && (
                  <>
                    <div onClick={() => setMenuDisciplina(false)} style={{ position: 'fixed', inset: 0, zIndex: 20 }} />
                    <div style={{ position: 'absolute', right: 0, top: '100%', background: '#fff', border: '1px solid #E0DFD9', borderRadius: 9, boxShadow: '0 8px 24px rgba(0,0,0,.12)', padding: 5, zIndex: 21, minWidth: 160 }}>
                      <div onClick={() => { setMenuDisciplina(false); setConfirmacion({ titulo: 'Eliminar disciplina', texto: `Vas a eliminar "${disciplina.nombre}" y todos sus puntos de control. Esta acción no se puede deshacer.`, onSi: () => { deleteDisciplina(disciplina.id); setConfirmacion(null); } }); }}
                        style={{ padding: '7px 11px', borderRadius: 6, cursor: 'pointer', fontSize: 13, color: '#8A1F1F' }} className="hov-row">Eliminar disciplina</div>
                    </div>
                  </>
                )}
              </div>
            </div>

            {disciplina.puntos.length === 0 && (
              <div style={{ fontSize: 13, color: '#A5A5A0', padding: '12px 0' }}>Sin puntos de control. Añade el primero.</div>
            )}

            <div style={{ display: 'flex', flexDirection: 'column', gap: 6, marginBottom: 8 }}>
              {disciplina.puntos.map(p => {
                const est = ESTADOS_INSP[p.estado] || ESTADOS_INSP.pendiente;
                return (
                  <div key={p.id} style={{ border: '1px solid #E8E7E1', borderRadius: 11, overflow: 'hidden' }}>
                    <div style={{ display: 'flex', flexDirection: isMobile ? 'column' : 'row', alignItems: isMobile ? 'stretch' : 'center', gap: isMobile ? 8 : 10, padding: '10px 12px', background: '#fff' }}>
                      <div style={{ flex: 1, minWidth: 0 }}>
                        <div style={{ fontSize: 13, fontWeight: 400, color: '#18180F' }}>{p.nombre}</div>
                        {p.fecha && <div style={{ fontSize: 11, color: '#A5A5A0', marginTop: 2 }}>{fmtDate(p.fecha)}</div>}
                      </div>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 8, justifyContent: isMobile ? 'space-between' : 'flex-end' }}>
                        <select value={p.estado} onChange={e => updatePuntoEstado(p.id, e.target.value)}
                          style={{ width: isMobile ? '100%' : 'auto', fontSize: 12, padding: '5px 9px', borderRadius: 20, border: `1px solid ${est.color}30`, background: est.bg, color: est.color, fontWeight: 500, cursor: 'pointer' }}>
                          {Object.entries(ESTADOS_INSP).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
                        </select>
                        <button onClick={() => setConfirmacion({ titulo: 'Eliminar punto de control', texto: `Vas a eliminar "${p.nombre}". Esta acción no se puede deshacer.`, onSi: () => { deletePunto(p.id); setConfirmacion(null); } })} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#C4C3BE', fontSize: 18, padding: '0 2px', lineHeight: 1, flexShrink: 0 }}>×</button>
                      </div>
                    </div>
                    {p.notas !== undefined && (
                      <div style={{ padding: '0 12px 10px', background: '#fff' }}>
                        <TA value={p.notas || ''} onChange={e => {
                          const disciplinas = obra.disciplinas.map(d => d.id === disciplinaActiva ? { ...d, puntos: d.puntos.map(pp => pp.id === p.id ? { ...pp, notas: e.target.value } : pp) } : d);
                          onSave({ ...obra, disciplinas });
                        }} placeholder="Notas del punto de control..." style={{ minHeight: 44, fontSize: 12.5 }} />
                      </div>
                    )}
                  </div>
                );
              })}
            </div>

            {showNuevoPunto ? (
              <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
                <input autoFocus placeholder="Nombre del punto de control" value={nombrePunto} onChange={e => setNombrePunto(e.target.value)} onKeyDown={e => e.key === 'Enter' && addPunto()} style={{ flex: 1 }} />
                <Btn sm primary disabled={!nombrePunto.trim()} onClick={addPunto}>Añadir</Btn>
                <Btn sm onClick={() => { setShowNuevoPunto(false); setNombrePunto(''); }}>✕</Btn>
              </div>
            ) : (
              <DashedBtn onClick={() => setShowNuevoPunto(true)}>+ Añadir punto de control</DashedBtn>
            )}
          </>
        )}
      </div>
      )}
      {confirmacion && <ConfirmMini titulo={confirmacion.titulo} texto={confirmacion.texto} onSi={confirmacion.onSi} onNo={() => setConfirmacion(null)} />}
    </div>
    </>
  );
}

// ─── MÓDULO: Incidencias ──────────────────────────────────────────────────────

const ESTADOS_INC = {
  detectada: { label: 'Detectada',        bg: '#EEEDE7', color: '#52524E' },
  pendiente: { label: 'Pte. resolución',  bg: '#FEF3DB', color: '#7C4A00' },
  resuelta:  { label: 'Resuelta',         bg: '#E8F5E0', color: '#2D5E10' },
};

const DIAS_SEMANA = ['Domingo','Lunes','Martes','Miércoles','Jueves','Viernes','Sábado'];

// ─── Acta de Visita de Obra (VO) ──────────────────────────────────────────────
const ROLES_VO = [
  { k: 'promotor',     label: 'Promotor (PR)' },
  { k: 'do',           label: 'Dirección de Obra (DO)' },
  { k: 'deo',          label: 'Dirección de Ejecución (DEO)' },
  { k: 'estructuras',  label: 'Ing. Estructuras (DOE)' },
  { k: 'instalaciones',label: 'Ing. Instalaciones (DOI)' },
  { k: 'css',          label: 'Coordinador Seguridad (CSS)' },
  { k: 'contratista',  label: 'Contratista (EC)' },
];
const SECCIONES_VO = [
  { codigo: '1', titulo: 'TEMAS GENERALES, ARQUITECTURA Y ESTRUCTURA' },
  { codigo: '2', titulo: 'INSTALACIONES' },
  { codigo: '3', titulo: 'CONTROL DE CALIDAD' },
  { codigo: '4', titulo: 'LEED & BREAM' },
  { codigo: '5', titulo: 'PLANIFICACIÓN' },
];
const ESTADOS_VO = {
  P: { label: 'Pendiente',   bg: '#FEF3DB', color: '#7C4A00' },
  R: { label: 'Resuelto',    bg: '#E8F5E0', color: '#2D5E10' },
  I: { label: 'Informativo', bg: '#EEEDE7', color: '#52524E' },
};
// Colors específics per als punts d'activitat (dots) — més saturats que els de text,
// perquè a 5-7px de diàmetre els colors de text (pensats per llegir sobre fons clar)
// es veuen massa semblants entre ells.
const DOT_COLOR_VO = { P: '#F0A02B', R: '#2FA84F', I: '#3B82C4' };
// Llista de codis de responsable amb la qual s'inicialitza `vo.respList` la primera vegada
// que s'obre l'Acta VO d'una obra — a partir d'aquí cada obra té la seva pròpia llista,
// totalment editable (afegir/reanomenar/eliminar), sense afectar les altres obres.
const RESP_VO = ['EC', 'DO', 'DEO', 'PR', 'DOE', 'DOI', 'CSS', 'ATE', 'INT'];

// Modal per triar i gestionar els responsables d'aquesta obra: `lista` és la llista completa
// (vo.respList, editable sencera — no hi ha distinció entre "predeterminats" i "personalitzats"),
// `activos` els codis marcats per al seguiment/tema actual.
function ModalResponsables({ activos, lista = [], onChange, onAdd, onAddYActivar, onEdit, onDelete, onClose }) {
  const [nou, setNou] = useState('');
  const [editant, setEditant] = useState(null);
  const [editVal, setEditVal] = useState('');
  const [confirmDel, setConfirmDel] = useState(null);

  function toggle(r) {
    onChange(activos.includes(r) ? activos.filter(x => x !== r) : [...activos, r]);
  }
  function afegirNou() {
    const c = nou.trim().toUpperCase();
    setNou('');
    if (!c || lista.includes(c)) return;
    // Quan hi ha `onAddYActivar` cal fer-lo servir EN LLOC de onAdd()+onChange() seguits:
    // totes dues crides partirien del mateix estat de `vo` i la segona sobreescriuria el que
    // afegeix la primera (vegeu addRespYMarcarEnEntrada a ModuloActaVO).
    if (onAddYActivar) { onAddYActivar(c); return; }
    onAdd(c);
    if (!activos.includes(c)) onChange([...activos, c]);
  }
  function guardarEdicio() {
    const c = editVal.trim().toUpperCase();
    const antic = editant;
    setEditant(null); setEditVal('');
    if (!c || c === antic || lista.includes(c)) return;
    onEdit(antic, c);
  }

  return (
    <Modal title="Responsables" onClose={onClose}>
      <div style={{ display: 'flex', flexDirection: 'column' }}>
        {lista.map(r => (
          <div key={r} style={{ display: 'flex', alignItems: 'center', gap: 8, padding: '6px 4px' }}>
            <input type="checkbox" checked={activos.includes(r)} onChange={() => toggle(r)} style={{ width: 15, height: 15, flexShrink: 0 }} />
            {editant === r ? (
              <input autoFocus value={editVal} onChange={e => setEditVal(e.target.value.toUpperCase())}
                onKeyDown={e => { if (e.key === 'Enter') guardarEdicio(); if (e.key === 'Escape') { setEditant(null); setEditVal(''); } }}
                onBlur={guardarEdicio}
                style={{ flex: 1, fontSize: 13, fontWeight: 600, padding: '3px 6px' }} />
            ) : (
              <span onClick={() => toggle(r)} style={{ flex: 1, fontSize: 13, fontWeight: 600, cursor: 'pointer' }}>{r}</span>
            )}
            {editant !== r && (
              <>
                <button onClick={() => { setEditant(r); setEditVal(r); }} title="Editar código"
                  style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#C4C3BE', padding: '2px 4px', display: 'inline-flex' }}>✏️</button>
                <button onClick={() => setConfirmDel(r)} title="Eliminar de esta obra"
                  style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 16, lineHeight: 1, padding: '0 3px' }}>×</button>
              </>
            )}
          </div>
        ))}
        {lista.length === 0 && <div style={{ fontSize: 12.5, color: '#9B9B97', padding: '8px 4px' }}>No hay responsables en la lista de esta obra.</div>}
      </div>

      <div style={{ display: 'flex', gap: 6, marginTop: 14, paddingTop: 12, borderTop: '1px solid #ECEAE4' }}>
        <input value={nou} onChange={e => setNou(e.target.value.toUpperCase())}
          onKeyDown={e => { if (e.key === 'Enter') afegirNou(); }}
          placeholder="Código nuevo (p. ej. DAO)" style={{ flex: 1, fontSize: 13 }} />
        <Btn sm primary onClick={afegirNou}>Añadir</Btn>
      </div>

      {confirmDel && (
        <ConfirmMini titulo="Eliminar responsable" texto={`Vas a eliminar "${confirmDel}" de la lista de esta obra. Los seguimientos que ya lo tengan asignado lo conservarán igualmente.`}
          onSi={() => { onDelete(confirmDel); setConfirmDel(null); }} onNo={() => setConfirmDel(null)} />
      )}
    </Modal>
  );
}
// Editor de fotos de l'Acta VO — colors i eines de marcatge disponibles
const COLORS_EDITOR_FOTO = ['#E53935', '#FDD835', '#1E88E5', '#43A047', '#FFFFFF', '#111111'];
const EINES_EDITOR_FOTO = [
  { id: 'pen',    label: '✏️',  title: 'Lápiz' },
  { id: 'line',   label: '╱',  title: 'Línea' },
  { id: 'arrow',  label: '↗',  title: 'Flecha' },
  { id: 'rect',   label: '▭',  title: 'Rectángulo' },
  { id: 'circle', label: '◯',  title: 'Círculo' },
];
const GROSSORS_EDITOR_FOTO = [3, 6, 11];
// Rols possibles al quadre de firmes — l'usuari tria quins hi apareixen (no totes les obres tenen els mateixos signants)
// Llista fixa antiga de rols de firma — ja NO s'usa per mostrar el selector (ara surt
// directament de vo.equipo, vegeu migrateVO), només per traduir la selecció d'actes
// creades abans d'aquest canvi als rols equivalents de l'equip. No tocar sense revisar
// la migració a migrateVO.
const ROLES_FIRMA_LEGACY = [
  { id: 'promotor', clau: 'promotor' },
  { id: 'pm',       clau: 'PROJECT' },
  { id: 'do',       clau: 'OBRA (DO)' },
  { id: 'deo',      clau: ['EJECUCIÓN', 'EXECUCIÓ'] },
  { id: 'css',      clau: 'SEGUR' },
  { id: 'ec',       clau: 'CONTRA' },
  { id: 'dao',      clau: 'AMBIENT' },
];
const DIAS_DEFAULT = [1, 3]; // Lunes y Miércoles

function esHoyVisita(obra) {
  const dias = obra.diasVisita || [];
  if (dias.length === 0) return false;
  return dias.includes(new Date().getDay());
}
function revisadaHoy(inc) {
  return (inc.revisiones || []).some(r => r.fecha === today());
}
function diasSinRevisar(inc) {
  const revisiones = inc.revisiones || [];
  const ultima = revisiones.length > 0 ? revisiones[revisiones.length - 1].fecha : (inc.fechaCreacion || inc.ultimaActualizacion);
  return diasDesde(ultima);
}
function diasHasta(iso) {
  if (!iso) return null;
  return Math.ceil((new Date(iso) - new Date(today())) / 86400000);
}
function diasDesde(iso) {
  if (!iso) return 0;
  return Math.floor((Date.now() - new Date(iso)) / 86400000);
}
async function subirFotoStorage(obraId, fotoId, base64) {
  if (!window.db?.subirFoto || !obraId) return { id: fotoId, data: base64 };
  try {
    const { path, url, pendent } = await window.db.subirFoto(obraId, fotoId, base64);
    // El base64 solo se guarda dentro del registro de la obra mientras la subida a
    // Storage está pendiente (sin conexión / en cola) — es la red de seguridad para no
    // perder el archivo si todavía no está en Storage. Una vez confirmada la subida, no
    // se guarda: con cientos de fotos/actas por obra, mantenerlo para siempre duplicaría
    // su peso en cada guardado de la obra (todo el JSON se reenvía entero cada vez).
    return pendent ? { id: fotoId, path, url, data: base64 } : { id: fotoId, path, url };
  } catch(e) {
    console.error('Error subiendo foto a Storage:', e);
    return { id: fotoId, data: base64 }; // fallback: guardar base64
  }
}

// Renovar URLs firmadas (caducan, hay que renovarlas al cargar)
async function renovarUrlsFotos(fotos) {
  if (!window.db?.getFotoUrl || !fotos?.length) return fotos;
  return Promise.all(fotos.map(async f => {
    if (f.path && (!f.url || f.url.includes('token='))) {
      try {
        const url = await window.db.getFotoUrl(f.path);
        return { ...f, url };
      } catch(e) { return f; }
    }
    return f;
  }));
}

// Logo d'una altra empresa per a la capçalera de l'Acta VO (al costat del de PLAAT).
// És una sola imatge petita i reutilitzada sempre, per això es guarda com a PNG en
// base64 directament al camp `logoClienteB64` de l'obra — no passa per Storage com
// `pickFiles` (que és per a galeries de fotos que s'acumulen).
function pickLogoCliente(cb) {
  const inp = document.createElement('input');
  inp.type = 'file'; inp.accept = 'image/*';
  inp.style.position = 'fixed'; inp.style.left = '-9999px';
  document.body.appendChild(inp);
  const neteja = () => { if (inp.parentNode) document.body.removeChild(inp); };
  inp.onchange = e => {
    const f = e.target.files[0];
    if (!f) { neteja(); return; }
    const r = new FileReader();
    r.onload = ev => {
      const img = new Image();
      img.onload = () => {
        const maxW = 500, ratio = Math.min(1, maxW / img.width);
        const c = document.createElement('canvas');
        c.width = Math.round(img.width * ratio);
        c.height = Math.round(img.height * ratio);
        c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
        cb(c.toDataURL('image/png')); // PNG: conserva la transparència del logo
        neteja();
      };
      img.onerror = () => { alert('No se pudo procesar la imagen: ' + f.name); neteja(); };
      img.src = ev.target.result;
    };
    r.onerror = () => { alert('No se pudo leer el archivo: ' + f.name); neteja(); };
    r.readAsDataURL(f);
  };
  inp.click();
}

// Redimensiona y sube una imagen (File) como foto adjunta — factorizado para reutilizarlo
// tanto al elegir archivo (pickFiles) como al pegar una captura con Ctrl+V (pegarFotosPortapapeles).
function procesarImagenComoFoto(f, obraId, cb) {
  if (f.size > 15 * 1024 * 1024) { alert(`"${f.name || 'La imagen'}" supera 15 MB`); return; }
  const r = new FileReader();
  r.onload = ev => {
    const img = new Image();
    img.onload = () => {
      const maxW = 1080, ratio = Math.min(1, maxW / img.width);
      const c = document.createElement('canvas');
      c.width = Math.round(img.width * ratio);
      c.height = Math.round(img.height * ratio);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      const base64 = c.toDataURL('image/jpeg', 0.75);
      const fotoId = uid();
      subirFotoStorage(obraId, fotoId, base64).then(foto => {
        cb({ ...foto, nombre: f.name || 'Captura pegada', tipo: 'imagen' });
      });
    };
    img.onerror = () => alert('No se pudo procesar la imagen: ' + (f.name || ''));
    img.src = ev.target.result;
  };
  r.onerror = () => alert('No se pudo leer el archivo: ' + (f.name || ''));
  r.readAsDataURL(f);
}
function pickFiles(accept, cb, obraId) {
  const inp = document.createElement('input');
  inp.type = 'file'; inp.multiple = true; inp.accept = accept;
  inp.style.position = 'fixed'; inp.style.left = '-9999px';
  document.body.appendChild(inp);
  inp.onchange = e => {
    Array.from(e.target.files).forEach(f => {
      if (f.size > 15 * 1024 * 1024) { alert(`"${f.name}" supera 15 MB`); return; }
      if (f.type.startsWith('image/')) { procesarImagenComoFoto(f, obraId, cb); return; }
      const r = new FileReader();
      r.onload = ev => cb({ id: uid(), nombre: f.name, tipo: 'documento', data: ev.target.result });
      r.onerror = () => alert('No se pudo leer el archivo: ' + f.name);
      r.readAsDataURL(f);
    });
    setTimeout(() => { if (inp.parentNode) document.body.removeChild(inp); }, 100);
  };
  inp.click();
}
// Pegar una o varias capturas de pantalla con Ctrl+V — usado en la nota rápida de reunión
// y en el modal de edición de un punto de seguimiento.
function pegarFotosPortapapeles(e, obraId, cb) {
  const files = [...(e.clipboardData?.files || [])].filter(f => f.type.startsWith('image/'));
  if (!files.length) return false;
  e.preventDefault();
  files.forEach(f => procesarImagenComoFoto(f, obraId, cb));
  return true;
}

// Helper: obtener src de una foto (URL de Storage o base64 fallback)
function fotoSrc(foto) {
  if (!foto) return '';
  return foto.url || foto.data || '';
}

// ── EditorFoto ───────────────────────────────────────────────────────────────
// Marcatge sobre fotos (Acta VO): dibuixar formes/línies a mà per destacar algun
// punt. Desar SUBSTITUEIX la foto original (mateix id → mateix path a Storage).
function EditorFoto({ foto, obraId, onSave, onClose }) {
  const isMobile = useIsMobile();
  const baseRef = useRef(null);
  const overlayRef = useRef(null);
  const imgRef = useRef(null);
  const [tool, setTool] = useState('pen');
  const [color, setColor] = useState(COLORS_EDITOR_FOTO[0]);
  const [grossor, setGrossor] = useState(GROSSORS_EDITOR_FOTO[1]);
  const [strokes, setStrokes] = useState([]);
  const [size, setSize] = useState({ w: 0, h: 0 });
  const [cargant, setCargant] = useState(true);
  const [errorCarrega, setErrorCarrega] = useState(false);
  const [desant, setDesant] = useState(false);
  const puntInicial = useRef(null);
  const puntsLlapis = useRef([]);
  // Ref (no state): cal llegir-lo de manera immediata dins de pointermove/up sense
  // esperar un re-render — amb useState el primer moviment arribava a vegades abans
  // que React apliqués el "true" de pointerdown i el traç es descartava a l'instant.
  const dibuixantRef = useRef(false);

  useEffect(() => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => { imgRef.current = img; setSize({ w: img.naturalWidth, h: img.naturalHeight }); setCargant(false); };
    img.onerror = () => { setCargant(false); setErrorCarrega(true); };
    img.src = fotoSrc(foto);
  }, [foto]);

  function dibuixaForma(ctx, s) {
    ctx.strokeStyle = s.color; ctx.fillStyle = s.color;
    ctx.lineWidth = s.grossor; ctx.lineCap = 'round'; ctx.lineJoin = 'round';
    if (s.tool === 'pen') {
      if (s.punts.length < 2) return;
      ctx.beginPath();
      ctx.moveTo(s.punts[0].x, s.punts[0].y);
      s.punts.slice(1).forEach(p => ctx.lineTo(p.x, p.y));
      ctx.stroke();
    } else if (s.tool === 'arrow') {
      const ang = Math.atan2(s.y2 - s.y1, s.x2 - s.x1);
      const mida = Math.max(16, s.grossor * 3);
      // Escurcem la línia perquè el cap rodó no sobresurti per davant de la punta —
      // acaba per sota del triangle, no exactament a (x2,y2)
      const xLinia = s.x2 - mida * 0.6 * Math.cos(ang);
      const yLinia = s.y2 - mida * 0.6 * Math.sin(ang);
      ctx.beginPath(); ctx.moveTo(s.x1, s.y1); ctx.lineTo(xLinia, yLinia); ctx.stroke();
      ctx.beginPath();
      ctx.moveTo(s.x2, s.y2);
      ctx.lineTo(s.x2 - mida * Math.cos(ang - Math.PI / 6), s.y2 - mida * Math.sin(ang - Math.PI / 6));
      ctx.lineTo(s.x2 - mida * Math.cos(ang + Math.PI / 6), s.y2 - mida * Math.sin(ang + Math.PI / 6));
      ctx.closePath(); ctx.fill();
    } else if (s.tool === 'line') {
      ctx.beginPath(); ctx.moveTo(s.x1, s.y1); ctx.lineTo(s.x2, s.y2); ctx.stroke();
    } else if (s.tool === 'rect') {
      ctx.strokeRect(Math.min(s.x1, s.x2), Math.min(s.y1, s.y2), Math.abs(s.x2 - s.x1), Math.abs(s.y2 - s.y1));
    } else if (s.tool === 'circle') {
      const rx = Math.abs(s.x2 - s.x1) / 2, ry = Math.abs(s.y2 - s.y1) / 2;
      ctx.beginPath();
      ctx.ellipse((s.x1 + s.x2) / 2, (s.y1 + s.y2) / 2, rx || 0.01, ry || 0.01, 0, 0, Math.PI * 2);
      ctx.stroke();
    }
  }

  // Redibuixa el canvas base (imatge + traços confirmats) quan canvien els traços
  useEffect(() => {
    if (!size.w || !baseRef.current || !imgRef.current) return;
    const c = baseRef.current;
    c.width = size.w; c.height = size.h;
    if (overlayRef.current) { overlayRef.current.width = size.w; overlayRef.current.height = size.h; }
    const ctx = c.getContext('2d');
    ctx.clearRect(0, 0, c.width, c.height);
    ctx.drawImage(imgRef.current, 0, 0, c.width, c.height);
    strokes.forEach(s => dibuixaForma(ctx, s));
  }, [strokes, size]);

  function coordCanvas(e) {
    const c = overlayRef.current;
    const rect = c.getBoundingClientRect();
    return { x: (e.clientX - rect.left) * (c.width / rect.width), y: (e.clientY - rect.top) * (c.height / rect.height) };
  }
  function onPointerDown(e) {
    e.preventDefault();
    overlayRef.current.setPointerCapture(e.pointerId);
    const p = coordCanvas(e);
    dibuixantRef.current = true;
    if (tool === 'pen') puntsLlapis.current = [p]; else puntInicial.current = p;
  }
  function onPointerMove(e) {
    if (!dibuixantRef.current) return;
    e.preventDefault();
    const p = coordCanvas(e);
    const ctx = overlayRef.current.getContext('2d');
    ctx.clearRect(0, 0, overlayRef.current.width, overlayRef.current.height);
    if (tool === 'pen') { puntsLlapis.current.push(p); dibuixaForma(ctx, { tool: 'pen', color, grossor, punts: puntsLlapis.current }); }
    else dibuixaForma(ctx, { tool, color, grossor, x1: puntInicial.current.x, y1: puntInicial.current.y, x2: p.x, y2: p.y });
  }
  function onPointerUp(e) {
    if (!dibuixantRef.current) return;
    dibuixantRef.current = false;
    const ctx = overlayRef.current.getContext('2d');
    ctx.clearRect(0, 0, overlayRef.current.width, overlayRef.current.height);
    if (tool === 'pen') {
      // Capturem l'array ABANS de buidar el ref: si passéssim puntsLlapis.current
      // directament dins l'updater de setStrokes, per quan React l'executa (no és
      // immediat) ja s'hauria buidat i el traç es desaria sense punts (invisible).
      const punts = puntsLlapis.current;
      if (punts.length > 1) setStrokes(s => [...s, { tool: 'pen', color, grossor, punts }]);
      puntsLlapis.current = [];
    } else {
      const p = coordCanvas(e);
      const nova = { tool, color, grossor, x1: puntInicial.current.x, y1: puntInicial.current.y, x2: p.x, y2: p.y };
      if (Math.hypot(nova.x2 - nova.x1, nova.y2 - nova.y1) > 4) setStrokes(s => [...s, nova]);
      puntInicial.current = null;
    }
  }

  async function guardar() {
    if (!strokes.length) { onClose(); return; }
    setDesant(true);
    const base64 = baseRef.current.toDataURL('image/jpeg', 0.85);
    const pujat = await subirFotoStorage(obraId, foto.id, base64);
    const url = pujat.url ? `${pujat.url}${pujat.url.includes('?') ? '&' : '?'}v=${Date.now()}` : pujat.url;
    onSave({ ...foto, ...pujat, url });
  }

  const btnEina = (actiu) => ({ width: 34, height: 34, borderRadius: 8, border: `1px solid ${actiu ? '#fff' : 'rgba(255,255,255,.18)'}`, background: actiu ? 'rgba(255,255,255,.16)' : 'transparent', color: '#fff', fontSize: 15, cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0 });

  return createPortal(
    <div style={{ position: 'fixed', inset: 0, background: '#141412', zIndex: 10000, display: 'flex', flexDirection: 'column' }}>
      {/* Barra d'eines */}
      <div style={{ display: 'flex', alignItems: 'center', gap: 6, padding: isMobile ? '9px 10px' : '10px 16px', flexWrap: 'wrap', borderBottom: '1px solid rgba(255,255,255,.1)', flexShrink: 0 }}>
        {EINES_EDITOR_FOTO.map(e => (
          <button key={e.id} title={e.title} onClick={() => setTool(e.id)} style={btnEina(tool === e.id)}>{e.label}</button>
        ))}
        <div style={{ width: 1, alignSelf: 'stretch', background: 'rgba(255,255,255,.12)', margin: '0 4px' }} />
        {COLORS_EDITOR_FOTO.map(c => (
          <button key={c} title={c} onClick={() => setColor(c)}
            style={{ width: 24, height: 24, borderRadius: '50%', background: c, border: color === c ? '2px solid #fff' : '2px solid rgba(255,255,255,.25)', cursor: 'pointer', flexShrink: 0, boxShadow: color === c ? '0 0 0 2px rgba(255,255,255,.25)' : 'none' }} />
        ))}
        <div style={{ width: 1, alignSelf: 'stretch', background: 'rgba(255,255,255,.12)', margin: '0 4px' }} />
        {GROSSORS_EDITOR_FOTO.map(g => (
          <button key={g} title={`Grosor ${g}`} onClick={() => setGrossor(g)} style={btnEina(grossor === g)}>
            <span style={{ width: g, height: g, borderRadius: '50%', background: '#fff', display: 'block' }} />
          </button>
        ))}
        <div style={{ flex: 1, minWidth: 8 }} />
        <button onClick={() => setStrokes(s => s.slice(0, -1))} disabled={!strokes.length}
          style={{ ...btnEina(false), width: 'auto', padding: '0 10px', opacity: strokes.length ? 1 : 0.35 }}>↺ Deshacer</button>
        <button onClick={() => setStrokes([])} disabled={!strokes.length}
          style={{ ...btnEina(false), width: 'auto', padding: '0 10px', opacity: strokes.length ? 1 : 0.35 }}>Limpiar</button>
      </div>

      {/* Àrea de dibuix */}
      <div style={{ flex: 1, display: 'flex', alignItems: 'center', justifyContent: 'center', overflow: 'hidden', padding: 12, position: 'relative' }}>
        {cargant && <div style={{ color: 'rgba(255,255,255,.5)', fontSize: 13 }}>Cargando foto…</div>}
        {errorCarrega && <div style={{ color: 'rgba(255,255,255,.5)', fontSize: 13 }}>No se ha podido cargar la foto.</div>}
        {!cargant && !errorCarrega && (
          <div style={{ position: 'relative', maxWidth: '100%', maxHeight: '100%', aspectRatio: `${size.w} / ${size.h}` }}>
            <canvas ref={baseRef} style={{ width: '100%', height: '100%', display: 'block', borderRadius: 4 }} />
            <canvas ref={overlayRef}
              onPointerDown={onPointerDown} onPointerMove={onPointerMove} onPointerUp={onPointerUp} onPointerCancel={onPointerUp}
              style={{ position: 'absolute', inset: 0, width: '100%', height: '100%', touchAction: 'none', cursor: 'crosshair' }} />
          </div>
        )}
      </div>

      {/* Peu */}
      <div style={{ display: 'flex', gap: 10, padding: isMobile ? '10px 12px calc(10px + env(safe-area-inset-bottom))' : '12px 16px', borderTop: '1px solid rgba(255,255,255,.1)', flexShrink: 0 }}>
        <button onClick={onClose} disabled={desant}
          style={{ flex: 1, padding: '11px', borderRadius: 9, border: '1px solid rgba(255,255,255,.2)', background: 'transparent', color: '#fff', fontSize: 14, fontWeight: 500, cursor: 'pointer' }}>Cancelar</button>
        <button onClick={guardar} disabled={desant || cargant || errorCarrega}
          style={{ flex: 1, padding: '11px', borderRadius: 9, border: 'none', background: '#fff', color: '#141412', fontSize: 14, fontWeight: 600, cursor: 'pointer', opacity: desant ? 0.6 : 1 }}>{desant ? 'Guardando…' : 'Guardar'}</button>
      </div>
    </div>,
    document.body
  );
}
function IncCard({ inc, esVisitaHoy, onClick, onRevisar }) {
  const isMobile = useIsMobile();
  const est      = ESTADOS_INC[inc.estado] || ESTADOS_INC.detectada;
  const fotos    = (inc.historial || []).flatMap(h => h.adjuntos || []).filter(a => a.tipo === 'imagen');
  const foto     = fotos[0];
  const revisada = revisadaHoy(inc);
  const dias     = diasDesde(inc.ultimaActualizacion || inc.fechaCreacion);
  const sinRevisarAlerta = inc.estado !== 'resuelta' && diasSinRevisar(inc) >= 10;
  const ultNota  = (inc.historial || []).slice().reverse().find(h => h.nota && h.nota.trim());
  const mostrarRevisar = esVisitaHoy && inc.estado !== 'resuelta';

  return (
    <div className="tap" style={{ background: '#fff', border: `1px solid ${esVisitaHoy && !revisada && inc.estado !== 'resuelta' ? '#F5D98B' : '#E8E7E1'}`, borderRadius: 11, overflow: 'hidden', borderLeft: `3px solid ${est.color}` }}>

      <div style={{ display: 'flex', alignItems: 'stretch' }}>
        {/* Foto */}
        <div onClick={onClick} style={{ width: isMobile ? 70 : 80, flexShrink: 0, position: 'relative', background: foto ? 'transparent' : '#F5F4F0', display: 'flex', alignItems: 'center', justifyContent: 'center', cursor: 'pointer' }}>
          {foto
            ? <img src={fotoSrc(foto)} alt="" style={{ width: '100%', height: '100%', minHeight: isMobile ? 78 : 80, objectFit: 'cover', display: 'block' }} />
            : <span style={{ fontSize: 20, color: '#C5C4BE', fontWeight: 300 }}>—</span>}
          {fotos.length > 1 && (
            <span style={{ position: 'absolute', bottom: 4, right: 4, background: 'rgba(0,0,0,0.7)', color: '#fff', fontSize: 10, fontWeight: 500, padding: '1px 6px', borderRadius: 3 }}>{fotos.length} fotos</span>
          )}
        </div>

        {/* Info */}
        <div onClick={onClick} style={{ flex: 1, minWidth: 0, padding: '10px 13px', cursor: 'pointer', display: 'flex', flexDirection: 'column', justifyContent: 'center' }}>
          <div style={{ fontSize: 13.5, fontWeight: 600, color: '#141412', marginBottom: 3, lineHeight: 1.3, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{inc.titulo}</div>
          {ultNota && (
            <div style={{ fontSize: 12, color: '#9B9B97', marginBottom: 6, lineHeight: 1.35, overflow: 'hidden', display: '-webkit-box', WebkitLineClamp: 1, WebkitBoxOrient: 'vertical' }}>{ultNota.nota}</div>
          )}
          <div style={{ display: 'flex', gap: 7, alignItems: 'center', flexWrap: 'wrap' }}>
            <Pill label={est.label} bg={est.bg} color={est.color} />
            <span style={{ fontSize: 11, color: sinRevisarAlerta ? '#8A1F1F' : '#A5A5A0', fontWeight: sinRevisarAlerta ? 600 : 400 }}>
              {sinRevisarAlerta ? `${diasSinRevisar(inc)}d sin revisar` : dias === 0 ? 'Hoy' : `Hace ${dias}d`}
            </span>
          </div>
        </div>

        {/* Revisar a la derecha — solo escritorio */}
        {mostrarRevisar && !isMobile && (
          <div style={{ display: 'flex', alignItems: 'center', padding: '0 12px', borderLeft: '1px solid #E8E7E1', flexShrink: 0 }}>
            {revisada
              ? <span style={{ fontSize: 12, color: '#2D5E10', fontWeight: 500, display: 'flex', alignItems: 'center', gap: 4 }}>✓ Revisada</span>
              : <button onClick={e => { e.stopPropagation(); onRevisar(); }} style={{ padding: '6px 11px', borderRadius: 8, border: '1px solid #D4820A', background: '#FEF3DB', color: '#7C4A00', fontSize: 12, fontWeight: 500, cursor: 'pointer', whiteSpace: 'nowrap' }}>Revisar</button>}
          </div>
        )}
      </div>

      {/* Revisar abajo a lo ancho — solo móvil */}
      {mostrarRevisar && isMobile && (
        <div style={{ borderTop: '1px solid #F2F1ED', padding: '8px 12px' }}>
          {revisada
            ? <span style={{ fontSize: 12.5, color: '#2D5E10', fontWeight: 500, display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 5 }}>✓ Revisada hoy</span>
            : <button onClick={e => { e.stopPropagation(); onRevisar(); }} style={{ width: '100%', padding: '9px', borderRadius: 8, border: '1px solid #D4820A', background: '#FEF3DB', color: '#7C4A00', fontSize: 13, fontWeight: 600, cursor: 'pointer' }}>Revisar en visita</button>}
        </div>
      )}
    </div>
  );
}

// ── Formulario nueva incidencia ───────────────────────────────────────────────
function FormNuevaIncidencia({ onClose, onCrear, obraId }) {
  const [fotos,  setFotos]  = useState([]);
  const [titulo, setTitulo, clearTitulo] = useDraftState(`incNovaTitulo:${obraId}`, '');
  const [nota,   setNota,   clearNota]   = useDraftState(`incNovaNota:${obraId}`, '');
  const [estado, setEstado] = useState('detectada');

  function crear() {
    if (!titulo.trim()) return;
    const ahora = now();
    const inc = {
      id: uid(), titulo: titulo.trim(), estado,
      revisiones: [],
      historial: [{ id: uid(), tipo: 'creacion', estado, nota: nota.trim(), adjuntos: fotos, fecha: ahora }],
      fechaCreacion: ahora, ultimaActualizacion: ahora,
    };
    onCrear(inc);
    clearTitulo(); clearNota();
  }

  return (
    <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '16px' }}>
      <div style={{ fontSize: 13, fontWeight: 600, marginBottom: 14 }}>Nueva incidencia</div>

      {/* Fotos */}
      <div style={{ marginBottom: 12 }}>
        <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 6 }}>Fotos</label>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
          {fotos.map(f => (
            <div key={f.id} style={{ position: 'relative', flexShrink: 0 }}>
              <img src={fotoSrc(f)} alt="" style={{ width: 70, height: 56, objectFit: 'cover', borderRadius: 7, border: '1px solid #E0DFD9', display: 'block' }} />
              <button onClick={() => setFotos(p => p.filter(x => x.id !== f.id))} style={{ position: 'absolute', top: -5, right: -5, width: 16, height: 16, borderRadius: '50%', background: '#8A1F1F', color: '#fff', border: 'none', cursor: 'pointer', fontSize: 10, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>×</button>
            </div>
          ))}
          <button onClick={() => pickFiles('image/*', f => setFotos(p => [...p, f]), obraId)} style={{ width: 70, height: 56, borderRadius: 7, border: '1.5px dashed #E0DFD9', background: 'transparent', cursor: 'pointer', color: '#A5A5A0', display: 'flex', alignItems: 'center', justifyContent: 'center' }}><Icon name="camera" size={19} /></button>
        </div>
      </div>

      {/* Título */}
      <div style={{ marginBottom: 10 }}>
        <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 4 }}>Descripción breve *</label>
        <input autoFocus placeholder="¿Qué se ha detectado?" value={titulo} onChange={e => setTitulo(e.target.value)} />
      </div>

      {/* Nota */}
      <div style={{ marginBottom: 10 }}>
        <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 4 }}>Nota adicional</label>
        <TA placeholder="Ubicación, contexto, a quién se notificará..." value={nota} onChange={e => setNota(e.target.value)} style={{ minHeight: 56 }} />
      </div>

      {/* Estado */}
      <div style={{ marginBottom: 14 }}>
        <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 6 }}>Estado inicial</label>
        <div style={{ display: 'flex', gap: 6 }}>
          {Object.entries(ESTADOS_INC).filter(([k]) => k !== 'resuelta').map(([k, v]) => (
            <button key={k} onClick={() => setEstado(k)} style={{ padding: '6px 12px', borderRadius: 20, border: `1.5px solid ${estado === k ? v.color : '#E0DFD9'}`, background: estado === k ? v.bg : 'transparent', color: estado === k ? v.color : '#6B6B66', fontSize: 12, cursor: 'pointer', fontWeight: estado === k ? 600 : 400, transition: 'all .15s' }}>
              {v.label}
            </button>
          ))}
        </div>
      </div>

      <div style={{ display: 'flex', gap: 8 }}>
        <Btn onClick={onClose} full>Cancelar</Btn>
        <Btn primary onClick={crear} disabled={!titulo.trim()} full>Registrar</Btn>
      </div>
    </div>
  );
}

// ── Detalle de incidencia ─────────────────────────────────────────────────────
function DetalleIncidencia({ inc, onClose, onActualizar, onEliminar, obraId }) {
  const [nota,       setNota, clearNota] = useDraftState(`incNota:${inc.id}`, '');
  const [adjuntos,   setAdjuntos]   = useState([]);
  const [estado,     setEstado]     = useState(inc.estado);
  const [preview,    setPreview]    = useState(null);
  const [menu,       setMenu]       = useState(false);
  const [confirmar,  setConfirmar]  = useState(false);
  const [editTitulo, setEditTitulo] = useState(false);
  const [titulo,     setTitulo, clearTitulo] = useDraftState(`incTitulo:${inc.id}`, inc.titulo);
  const [editH,      setEditH]      = useState(null); // id de entrada del historial en edición
  const [confirmH,   setConfirmH]   = useState(null); // id de entrada del historial a eliminar

  function guardar() {
    if (!nota.trim() && adjuntos.length === 0 && estado === inc.estado) return;
    const estadoCambio = estado !== inc.estado;
    const entrada = { id: uid(), tipo: estadoCambio ? 'cambio_estado' : 'nota', estado, nota: nota.trim(), adjuntos, fecha: now() };
    onActualizar({ ...inc, titulo, estado, historial: [...(inc.historial || []), entrada], ultimaActualizacion: now() });
    clearNota(); setAdjuntos([]);
  }

  function guardarTitulo() {
    if (!titulo.trim()) return;
    onActualizar({ ...inc, titulo: titulo.trim(), ultimaActualizacion: now() });
    clearTitulo();
    setEditTitulo(false);
  }

  function guardarEntrada(entradaId, nuevaNota, nuevosAdjuntos) {
    const historial = (inc.historial || []).map(h =>
      h.id === entradaId ? { ...h, nota: nuevaNota, adjuntos: nuevosAdjuntos } : h
    );
    onActualizar({ ...inc, historial, ultimaActualizacion: now() });
    setEditH(null);
  }

  function eliminarEntrada(entradaId) {
    const historial = (inc.historial || []).filter(h => h.id !== entradaId);
    onActualizar({ ...inc, historial, ultimaActualizacion: now() });
  }

  const est = ESTADOS_INC[inc.estado] || ESTADOS_INC.detectada;

  return (
    <div style={{ display: 'flex', flexDirection: 'column', height: '100%', overflow: 'hidden' }}>
      {/* Header */}
      <div style={{ padding: '12px 16px', borderBottom: '1px solid #E8E7E1', display: 'flex', alignItems: 'center', gap: 10, flexShrink: 0 }}>
        <button onClick={onClose} style={{ background: 'none', border: 'none', cursor: 'pointer', fontSize: 13, color: '#6B6B66', display: 'flex', alignItems: 'center', gap: 4 }}>← Volver</button>
        <span style={{ color: '#D4D3CE' }}>/</span>
        {editTitulo ? (
          <input value={titulo} onChange={e => setTitulo(e.target.value)} onBlur={guardarTitulo} onKeyDown={e => e.key === 'Enter' && guardarTitulo()} autoFocus style={{ flex: 1, fontWeight: 500, fontSize: 13 }} />
        ) : (
          <>
            <span style={{ fontSize: 13, fontWeight: 500, flex: 1, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{inc.titulo}</span>
            <button onClick={() => setEditTitulo(true)} title="Editar título" style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#A5A5A0', padding: '0 2px', flexShrink: 0, display: 'inline-flex' }}>✏️</button>
          </>
        )}
        <Pill label={est.label} bg={est.bg} color={est.color} />
        <div style={{ position: 'relative', flexShrink: 0 }}>
          <button onClick={() => setMenu(m => !m)} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#A5A5A0', fontSize: 18, lineHeight: 1, padding: '0 2px' }}>⋮</button>
          {menu && (
            <>
              <div onClick={() => setMenu(false)} style={{ position: 'fixed', inset: 0, zIndex: 20 }} />
              <div style={{ position: 'absolute', right: 0, top: '100%', background: '#fff', border: '1px solid #E0DFD9', borderRadius: 9, boxShadow: '0 8px 24px rgba(0,0,0,.12)', padding: 5, zIndex: 21, minWidth: 130 }}>
                <div onClick={() => { setMenu(false); setEditTitulo(true); }} className="hov-row" style={{ padding: '7px 11px', borderRadius: 6, cursor: 'pointer', fontSize: 13, color: '#16160F', display: 'flex', alignItems: 'center', gap: 7 }}>✏️ Editar título</div>
                <div onClick={() => { setMenu(false); setConfirmar(true); }} className="hov-row" style={{ padding: '7px 11px', borderRadius: 6, cursor: 'pointer', fontSize: 13, color: '#8A1F1F' }}>Eliminar</div>
              </div>
            </>
          )}
        </div>
      </div>

      {confirmar && (
        <div style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.2)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000, backdropFilter: 'blur(3px)' }} onClick={e => { if (e.target === e.currentTarget) setConfirmar(false); }}>
          <div className="fade" style={{ background: '#fff', borderRadius: 14, width: 380, maxWidth: '95vw', border: '1px solid #E0DFD9', boxShadow: '0 24px 64px rgba(0,0,0,.14)', padding: 20 }}>
            <div style={{ fontSize: 15, fontWeight: 600, marginBottom: 8 }}>Eliminar incidencia</div>
            <div style={{ fontSize: 13, color: '#52524E', lineHeight: 1.5, marginBottom: 18 }}>Vas a eliminar <strong>{inc.titulo}</strong> y todo su historial. Esta acción no se puede deshacer.</div>
            <div style={{ display: 'flex', gap: 8 }}>
              <Btn onClick={() => setConfirmar(false)} full>Cancelar</Btn>
              <Btn danger full onClick={() => { setConfirmar(false); onEliminar(); }}>Eliminar</Btn>
            </div>
          </div>
        </div>
      )}
      {confirmH && <ConfirmMini titulo="Eliminar entrada" texto="Vas a eliminar esta entrada del historial. Esta acción no se puede deshacer." onSi={() => { eliminarEntrada(confirmH); setConfirmH(null); }} onNo={() => setConfirmH(null)} />}

      <div style={{ flex: 1, overflow: 'auto', padding: '14px 16px' }}>
        {/* Estado */}
        <div style={{ background: '#F9F8F5', borderRadius: 10, padding: '12px 14px', marginBottom: 14 }}>
          <div style={{ fontSize: 11, color: '#A5A5A0', textTransform: 'uppercase', letterSpacing: '0.08em', marginBottom: 8 }}>Estado</div>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
            {Object.entries(ESTADOS_INC).map(([k, v]) => (
              <button key={k} onClick={() => setEstado(k)} style={{ padding: '6px 12px', borderRadius: 20, border: `1.5px solid ${estado === k ? v.color : '#E0DFD9'}`, background: estado === k ? v.bg : 'transparent', color: estado === k ? v.color : '#6B6B66', fontSize: 12, cursor: 'pointer', fontWeight: estado === k ? 600 : 400, transition: 'all .15s' }}>
                {v.label}
              </button>
            ))}
          </div>
        </div>

        {/* Historial */}
        <div style={{ fontSize: 11, textTransform: 'uppercase', letterSpacing: '0.1em', color: '#A5A5A0', fontWeight: 500, marginBottom: 10 }}>Historial</div>

        {(inc.historial || []).slice().reverse().map(h => (
          <div key={h.id} style={{ padding: h.tipo === 'revision' ? '7px 12px' : '10px 12px', background: h.tipo === 'revision' ? 'transparent' : '#fff', border: `1px solid ${h.tipo === 'revision' ? '#EEECEA' : '#E8E7E1'}`, borderRadius: 9, marginBottom: 6 }}>

            {editH === h.id ? (
              // ── Modo edición inline ──────────────────────────────────────
              <EntradaEditor
                entrada={h}
                obraId={obraId}
                onGuardar={(nota, adjs) => guardarEntrada(h.id, nota, adjs)}
                onCancelar={() => setEditH(null)}
              />
            ) : (
              // ── Modo lectura ─────────────────────────────────────────────
              <>
                <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: (h.nota || h.adjuntos?.length) ? 6 : 0 }}>
                  <span style={{ fontSize: 11, color: '#A5A5A0' }}>{fmtDate(h.fecha)}</span>
                  {h.tipo === 'creacion'     && <span style={{ fontSize: 11, color: '#6B6B66', background: '#F0EFEA', padding: '1px 7px', borderRadius: 20 }}>Registrada</span>}
                  {h.tipo === 'cambio_estado'&& <Pill label={ESTADOS_INC[h.estado]?.label || h.estado} bg={ESTADOS_INC[h.estado]?.bg || '#eee'} color={ESTADOS_INC[h.estado]?.color || '#333'} />}
                  {h.tipo === 'nota'         && <span style={{ fontSize: 11, color: '#A5A5A0', fontStyle: 'italic' }}>Actualización</span>}
                  {h.tipo === 'revision'     && <span style={{ fontSize: 11, color: '#A5A5A0' }}>✓ Revisada · Sin cambios</span>}
                  {/* Botones editar/eliminar entrada */}
                  {(h.tipo === 'nota' || h.tipo === 'creacion' || h.tipo === 'cambio_estado') && (
                    <div style={{ marginLeft: 'auto', display: 'flex', gap: 4 }}>
                      <button onClick={() => setEditH(h.id)} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#A5A5A0', padding: '0 3px', display: 'inline-flex' }} title="Editar">✏️</button>
                      <button onClick={() => setConfirmH(h.id)} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#C4C3BE', fontSize: 15, lineHeight: 1, padding: '0 3px' }} title="Eliminar entrada">×</button>
                    </div>
                  )}
                </div>
                {h.nota && <div style={{ fontSize: 13, lineHeight: 1.5, marginBottom: h.adjuntos?.length ? 8 : 0 }}>{h.nota}</div>}
                {h.adjuntos?.length > 0 && (
                  <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                    {h.adjuntos.map(a => a.tipo === 'imagen'
                      ? <img key={a.id} src={fotoSrc(a)} alt={a.nombre} onClick={() => setPreview(a)} style={{ width: 140, height: 110, objectFit: 'cover', borderRadius: 8, border: '1px solid #E0DFD9', cursor: 'zoom-in' }} />
                      : <a key={a.id} href={fotoSrc(a)} download={a.nombre} style={{ display: 'inline-flex', alignItems: 'center', gap: 4, fontSize: 12, padding: '4px 9px', borderRadius: 7, background: '#F5F4F0', border: '1px solid #E0DFD9', color: '#18180F', textDecoration: 'none' }}><Icon name="doc" size={12} /> {a.nombre}</a>
                    )}
                  </div>
                )}
              </>
            )}
          </div>
        ))}

        {/* Añadir actualización */}
        <div style={{ background: '#F9F8F5', borderRadius: 10, padding: '12px 14px', marginTop: 4 }}>
          <div style={{ fontSize: 11, color: '#A5A5A0', textTransform: 'uppercase', letterSpacing: '0.08em', marginBottom: 8 }}>Añadir actualización</div>
          <TA placeholder="Nota de seguimiento..." value={nota} onChange={e => setNota(e.target.value)} style={{ marginBottom: 8, minHeight: 64 }} />
          {adjuntos.length > 0 && (
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginBottom: 8 }}>
              {adjuntos.map(a => (
                <div key={a.id} style={{ position: 'relative' }}>
                  {a.tipo === 'imagen'
                    ? <img src={fotoSrc(a)} alt="" style={{ width: 60, height: 48, objectFit: 'cover', borderRadius: 6, border: '1px solid #E0DFD9' }} />
                    : <div style={{ fontSize: 11, padding: '4px 8px', background: '#fff', border: '1px solid #E0DFD9', borderRadius: 6, display: 'inline-flex', alignItems: 'center', gap: 5 }}><Icon name="doc" size={12} /> {a.nombre}</div>}
                  <button onClick={() => setAdjuntos(p => p.filter(x => x.id !== a.id))} style={{ position: 'absolute', top: -4, right: -4, width: 14, height: 14, borderRadius: '50%', background: '#8A1F1F', color: '#fff', border: 'none', cursor: 'pointer', fontSize: 9, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>×</button>
                </div>
              ))}
            </div>
          )}
          <div style={{ display: 'flex', gap: 8 }}>
            <button onClick={() => pickFiles('image/*,.pdf,.doc,.docx', f => setAdjuntos(p => [...p, f]), obraId)} style={{ padding: '7px 12px', borderRadius: 8, border: '1px solid #E0DFD9', background: '#fff', cursor: 'pointer', fontSize: 13, whiteSpace: 'nowrap', display: 'inline-flex', alignItems: 'center', gap: 5 }}><Icon name="attach" size={13} /> Adjuntar</button>
            <Btn primary full onClick={guardar} disabled={!nota.trim() && adjuntos.length === 0 && estado === inc.estado}>Guardar</Btn>
          </div>
        </div>
      </div>

      {preview && (
        <div onClick={() => setPreview(null)} style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.85)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 2000, padding: 30, cursor: 'zoom-out' }}>
          <img src={fotoSrc(preview)} alt={preview.nombre} style={{ maxWidth: '100%', maxHeight: '100%', objectFit: 'contain', borderRadius: 6 }} />
          <button onClick={() => setPreview(null)} style={{ position: 'absolute', top: 20, right: 24, background: 'rgba(255,255,255,0.15)', border: 'none', color: '#fff', fontSize: 24, width: 40, height: 40, borderRadius: '50%', cursor: 'pointer', lineHeight: 1 }}>×</button>
          <a href={fotoSrc(preview)} download={preview.nombre} onClick={e => e.stopPropagation()} style={{ position: 'absolute', bottom: 24, background: 'rgba(255,255,255,0.15)', color: '#fff', fontSize: 13, padding: '8px 16px', borderRadius: 8, textDecoration: 'none' }}>↓ Descargar</a>
        </div>
      )}
    </div>
  );
}

// ── Editor inline de entrada del historial ────────────────────────────────────
function EntradaEditor({ entrada, obraId, onGuardar, onCancelar }) {
  const [nota,     setNota, clearNota] = useDraftState(`incEntEdit:${entrada.id}`, entrada.nota || '');
  const [adjuntos, setAdjuntos] = useState(entrada.adjuntos || []);

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
      <TA value={nota} onChange={e => setNota(e.target.value)} style={{ minHeight: 64, fontSize: 13 }} autoFocus />
      {/* Fotos actuales */}
      <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
        {adjuntos.map(a => a.tipo === 'imagen' ? (
          <div key={a.id} style={{ position: 'relative' }}>
            <img src={fotoSrc(a)} alt="" style={{ width: 60, height: 48, objectFit: 'cover', borderRadius: 6, border: '1px solid #E0DFD9' }} />
            <button onClick={() => setAdjuntos(p => p.filter(x => x.id !== a.id))} style={{ position: 'absolute', top: -4, right: -4, width: 14, height: 14, borderRadius: '50%', background: '#8A1F1F', color: '#fff', border: 'none', cursor: 'pointer', fontSize: 9, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>×</button>
          </div>
        ) : (
          <div key={a.id} style={{ position: 'relative', display: 'flex', alignItems: 'center', gap: 4, fontSize: 11, padding: '4px 8px', background: '#fff', border: '1px solid #E0DFD9', borderRadius: 6 }}>
            <Icon name="doc" size={12} /> {a.nombre}
            <button onClick={() => setAdjuntos(p => p.filter(x => x.id !== a.id))} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#C4C3BE', fontSize: 13, lineHeight: 1 }}>×</button>
          </div>
        ))}
        <button onClick={() => pickFiles('image/*,.pdf,.doc,.docx', f => setAdjuntos(p => [...p, f]), obraId)} style={{ width: 60, height: 48, borderRadius: 6, border: '1.5px dashed #E0DFD9', background: '#FAFAF8', cursor: 'pointer', fontSize: 18, color: '#A5A5A0', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>+</button>
      </div>
      <div style={{ display: 'flex', gap: 8 }}>
        <Btn sm onClick={onCancelar} full>Cancelar</Btn>
        <Btn sm primary onClick={() => { onGuardar(nota, adjuntos); clearNota(); }} full>Guardar cambios</Btn>
      </div>
    </div>
  );
}

// ── Modal de revisión en visita ───────────────────────────────────────────────
function ModalRevision({ inc, onSinCambios, onConCambios, onClose, obraId }) {
  const [fase,     setFase]     = useState('pregunta'); // pregunta | cambios
  const [estado,   setEstado]   = useState(inc.estado);
  const [comentario, setComentario, clearComentario] = useDraftState(`incRevision:${inc.id}`, '');
  const [adjuntos, setAdjuntos] = useState([]);

  return (
    <div style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.25)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000, backdropFilter: 'blur(3px)' }}
      onClick={e => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="fade" style={{ background: '#fff', borderRadius: 14, width: 440, maxWidth: '95vw', border: '1px solid #E0DFD9', boxShadow: '0 24px 64px rgba(0,0,0,.14)' }}>

        {/* Header */}
        <div style={{ padding: '15px 18px', borderBottom: '1px solid #ECEAE4' }}>
          <div style={{ fontSize: 15, fontWeight: 600 }}>Revisar en visita</div>
          <div style={{ fontSize: 12, color: '#9B9B97', marginTop: 2 }}>{inc.titulo}</div>
        </div>

        <div style={{ padding: '18px' }}>
          {fase === 'pregunta' ? (
            <>
              <p style={{ fontSize: 14, color: '#52524E', marginBottom: 18, textAlign: 'center' }}>
                ¿Hay cambios desde la última visita?
              </p>
              <div style={{ display: 'flex', gap: 10 }}>
                <button onClick={() => onSinCambios(inc.id)} style={{ flex: 1, padding: '14px', borderRadius: 10, border: '1.5px solid #E0DFD9', background: '#fff', cursor: 'pointer', display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 6, transition: 'all .15s' }}>
                  <span style={{ fontSize: 22 }}>✓</span>
                  <span style={{ fontSize: 13, fontWeight: 500, color: '#52524E' }}>Sin cambios</span>
                  <span style={{ fontSize: 11, color: '#A5A5A0' }}>Sigue igual</span>
                </button>
                <button onClick={() => setFase('cambios')} style={{ flex: 1, padding: '14px', borderRadius: 10, border: '1.5px solid #D48A0C', background: '#FEF3DB', cursor: 'pointer', display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 6, transition: 'all .15s' }}>
                  <span style={{ fontSize: 22 }}>✎</span>
                  <span style={{ fontSize: 13, fontWeight: 500, color: '#7C4A00' }}>Hay cambios</span>
                  <span style={{ fontSize: 11, color: '#A5780A' }}>Actualizar</span>
                </button>
              </div>
            </>
          ) : (
            <>
              {/* Estado */}
              <div style={{ marginBottom: 14 }}>
                <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 6 }}>Estado</label>
                <div style={{ display: 'flex', gap: 6 }}>
                  {Object.entries(ESTADOS_INC).map(([k, v]) => (
                    <button key={k} onClick={() => setEstado(k)} style={{ padding: '6px 12px', borderRadius: 20, border: `1.5px solid ${estado === k ? v.color : '#E0DFD9'}`, background: estado === k ? v.bg : 'transparent', color: estado === k ? v.color : '#6B6B66', fontSize: 12, cursor: 'pointer', fontWeight: estado === k ? 600 : 400, transition: 'all .15s' }}>
                      {v.label}
                    </button>
                  ))}
                </div>
                {estado === inc.estado && <div style={{ fontSize: 11, color: '#A5A5A0', marginTop: 5 }}>Mismo estado · solo se añadirá el comentario</div>}
              </div>

              {/* Comentario */}
              <div style={{ marginBottom: 12 }}>
                <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Comentario</label>
                <TA autoFocus placeholder="Qué ha cambiado, qué se ha hecho..." value={comentario} onChange={e => setComentario(e.target.value)} style={{ minHeight: 70 }} />
              </div>

              {/* Adjuntos */}
              {adjuntos.length > 0 && (
                <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginBottom: 10 }}>
                  {adjuntos.map(a => (
                    <div key={a.id} style={{ position: 'relative' }}>
                      {a.tipo === 'imagen'
                        ? <img src={fotoSrc(a)} alt="" style={{ width: 60, height: 48, objectFit: 'cover', borderRadius: 6, border: '1px solid #E0DFD9' }} />
                        : <div style={{ fontSize: 11, padding: '4px 8px', background: '#F5F4F0', border: '1px solid #E0DFD9', borderRadius: 6, display: 'inline-flex', alignItems: 'center', gap: 5 }}><Icon name="doc" size={12} /> {a.nombre}</div>}
                      <button onClick={() => setAdjuntos(p => p.filter(x => x.id !== a.id))} style={{ position: 'absolute', top: -4, right: -4, width: 14, height: 14, borderRadius: '50%', background: '#8A1F1F', color: '#fff', border: 'none', cursor: 'pointer', fontSize: 9 }}>×</button>
                    </div>
                  ))}
                </div>
              )}

              <button onClick={() => pickFiles('image/*,.pdf,.doc,.docx', f => setAdjuntos(p => [...p, f]), obraId)} style={{ width: '100%', padding: '8px', borderRadius: 8, border: '1.5px dashed #E0DFD9', background: 'transparent', cursor: 'pointer', fontSize: 12, color: '#6B6B66', marginBottom: 14, display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 5 }}><Icon name="attach" size={12} /> Adjuntar foto o documento</button>

              <div style={{ display: 'flex', gap: 8 }}>
                <Btn onClick={() => setFase('pregunta')} full>← Atrás</Btn>
                <Btn primary full onClick={() => { onConCambios(inc.id, estado, comentario, adjuntos); clearComentario(); }} disabled={estado === inc.estado && !comentario.trim()}>
                  Guardar
                </Btn>
              </div>
            </>
          )}
        </div>
      </div>
    </div>
  );
}

// ── Módulo principal ──────────────────────────────────────────────────────────
function ModuloIncidencias({ obra, onSave }) {
  const [vista,     setVista]     = useState('pendientes');
  const [incActiva, setIncActiva] = useState(null);
  const [showNueva, setShowNueva] = useState(false);
  const [revisando, setRevisando] = useState(null); // incidencia que se está revisando

  const esVisita    = esHoyVisita(obra);
  const pendientes  = obra.incidencias.filter(i => i.estado !== 'resuelta');
  const resueltas   = obra.incidencias.filter(i => i.estado === 'resuelta');
  const mostradas   = vista === 'pendientes' ? pendientes : vista === 'resueltas' ? resueltas : obra.incidencias;
  const sinRevisar  = pendientes.filter(i => !revisadaHoy(i));
  const incDetalle  = obra.incidencias.find(i => i.id === incActiva);

  function crearInc(inc) {
    onSave({ ...obra, incidencias: [inc, ...obra.incidencias] });
    setShowNueva(false);
    setIncActiva(inc.id);
  }

  function actualizarInc(updated) {
    onSave({ ...obra, incidencias: obra.incidencias.map(i => i.id === updated.id ? updated : i) });
  }

  async function borrarInc(incId) {
    // 1. Actualizar estado local inmediatamente
    const nuevas = obra.incidencias.filter(i => i.id !== incId);
    onSave({ ...obra, incidencias: nuevas });
    setIncActiva(null);
    // 2. Borrar de Supabase directamente
    try {
      await window.db.deleteModulo('incidencias', incId);
    } catch(e) { console.error('Error borrando incidencia:', e); }
  }

  // Revisión sin cambios — solo deja constancia
  function revisarSinCambios(incId) {
    const entrada = { id: uid(), tipo: 'revision', estado: obra.incidencias.find(i => i.id === incId)?.estado, nota: '', adjuntos: [], fecha: now() };
    onSave({
      ...obra,
      incidencias: obra.incidencias.map(i =>
        i.id === incId
          ? { ...i, revisiones: [...(i.revisiones || []), { fecha: today() }], historial: [...(i.historial || []), entrada], ultimaActualizacion: now() }
          : i
      ),
    });
    setRevisando(null);
  }

  // Revisión con cambios — cambia estado y/o añade comentario
  function revisarConCambios(incId, nuevoEstado, comentario, adjuntos) {
    const inc = obra.incidencias.find(i => i.id === incId);
    const estadoCambio = nuevoEstado !== inc.estado;
    const entrada = {
      id: uid(),
      tipo: estadoCambio ? 'cambio_estado' : 'nota',
      estado: nuevoEstado,
      nota: comentario.trim(),
      adjuntos: adjuntos || [],
      fecha: now(),
    };
    onSave({
      ...obra,
      incidencias: obra.incidencias.map(i =>
        i.id === incId
          ? { ...i, estado: nuevoEstado, revisiones: [...(i.revisiones || []), { fecha: today() }], historial: [...(i.historial || []), entrada], ultimaActualizacion: now() }
          : i
      ),
    });
    setRevisando(null);
  }

  // Vista detalle
  if (incDetalle) {
    return (
      <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, height: '100%', overflow: 'hidden', display: 'flex', flexDirection: 'column' }}>
        <DetalleIncidencia
          inc={incDetalle}
          onClose={() => setIncActiva(null)}
          onActualizar={updated => { actualizarInc(updated); }}
          onEliminar={() => borrarInc(incDetalle.id)}
          obraId={obra.id}
        />
      </div>
    );
  }

  const proximaDiaVisita = () => {
    const diasVisita = obra.diasVisita || DIAS_DEFAULT;
    const hoy = new Date().getDay();
    let dias = 1;
    while (dias <= 7) {
      if (diasVisita.includes((hoy + dias) % 7)) return DIAS_SEMANA[(hoy + dias) % 7];
      dias++;
    }
    return '';
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>

      {/* Banner visita */}
      {esVisita && pendientes.length > 0 && (
        <div style={{ background: sinRevisar.length === 0 ? '#E8F5E0' : '#FEF3DB', border: `1px solid ${sinRevisar.length === 0 ? '#B8DFA8' : '#F5D98B'}`, borderRadius: 10, padding: '10px 14px', display: 'flex', alignItems: 'center', gap: 10 }}>
          <Icon name={sinRevisar.length === 0 ? 'done' : 'clipboard'} size={18} style={{ color: sinRevisar.length === 0 ? '#2D5E10' : '#7C4A00' }} />
          <div>
            <div style={{ fontSize: 13, fontWeight: 500, color: '#18180F' }}>
              {sinRevisar.length === 0
                ? 'Todas las incidencias revisadas en la visita de hoy'
                : `${sinRevisar.length} incidencia${sinRevisar.length > 1 ? 's' : ''} pendiente${sinRevisar.length > 1 ? 's' : ''} de revisar hoy`
              }
            </div>
            {sinRevisar.length > 0 && <div style={{ fontSize: 11, color: '#7C4A00', marginTop: 2 }}>Pulsa "Revisar" en cada una para marcarlas como vistas esta visita</div>}
          </div>
        </div>
      )}

      {/* Sin visita hoy: próxima visita */}
      {!esVisita && pendientes.length > 0 && (
        <div style={{ background: '#F9F8F5', border: '1px solid #E8E7E1', borderRadius: 10, padding: '8px 14px', display: 'flex', alignItems: 'center', gap: 8 }}>
          <Icon name="calendar" size={13} style={{ color: '#6B6B66' }} />
          <span style={{ fontSize: 12, color: '#6B6B66' }}>Próxima visita: <strong>{proximaDiaVisita()}</strong> · {pendientes.length} incidencia{pendientes.length > 1 ? 's' : ''} pendiente{pendientes.length > 1 ? 's' : ''}</span>
        </div>
      )}

      {/* Config días de visita */}
      <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 10, padding: '10px 14px', display: 'flex', alignItems: 'center', gap: 12 }}>
        <div style={{ fontSize: 12, color: '#6B6B66', whiteSpace: 'nowrap', flexShrink: 0 }}>Días de visita:</div>
        <DiasPicker
          value={obra.diasVisita || []}
          onChange={dias => onSave({ ...obra, diasVisita: dias })}
        />
        {(!obra.diasVisita || obra.diasVisita.length === 0) && (
          <span style={{ fontSize: 11, color: '#A5A5A0' }}>Sin días configurados — selecciona los días que vas a esta obra</span>
        )}
      </div>

      {/* Filtros + botón nueva */}
      <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
        <div style={{ display: 'flex', gap: 4, flex: 1, flexWrap: 'wrap' }}>
          {[
            ['pendientes', 'Pendientes', pendientes.length],
            ['todas',      'Todas',      obra.incidencias.length],
            ['resueltas',  'Resueltas',  resueltas.length],
          ].map(([id, label, count]) => (
            <button key={id} onClick={() => setVista(id)} style={{ padding: '5px 12px', borderRadius: 20, border: `1px solid ${vista === id ? '#18180F' : '#E0DFD9'}`, background: vista === id ? '#18180F' : 'transparent', color: vista === id ? '#fff' : '#6B6B66', fontSize: 12, cursor: 'pointer', fontWeight: vista === id ? 500 : 400, transition: 'all .15s' }}>
              {label}{count > 0 ? ` (${count})` : ''}
            </button>
          ))}
        </div>
        <Btn primary onClick={() => setShowNueva(v => !v)}>
          {showNueva ? '✕ Cancelar' : '+ Nueva incidencia'}
        </Btn>
      </div>

      {/* Form nueva */}
      {showNueva && <FormNuevaIncidencia onClose={() => setShowNueva(false)} onCrear={crearInc} obraId={obra.id} />}

      {/* Lista */}
      {mostradas.length === 0 ? (
        <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '40px 20px', textAlign: 'center', color: '#A5A5A0' }}>
          <div style={{ marginBottom: 10 }}>{vista === 'resueltas' ? <Icon name="done" size={30} style={{ color: '#C5C4BE' }} /> : <span style={{ fontSize: 32 }}>✓</span>}</div>
          <div style={{ fontSize: 13 }}>
            {vista === 'pendientes' ? 'Sin incidencias pendientes' : vista === 'resueltas' ? 'Aún no hay incidencias resueltas' : 'Sin incidencias registradas'}
          </div>
          {vista === 'pendientes' && !showNueva && <div style={{ marginTop: 12 }}><Btn onClick={() => setShowNueva(true)}>+ Nueva incidencia</Btn></div>}
        </div>
      ) : (
        <div className="list-in" style={{ display: 'flex', flexDirection: 'column', gap: 7 }}>
          {mostradas.map(i => (
            <IncCard
              key={i.id}
              inc={i}
              esVisitaHoy={esVisita}
              onClick={() => setIncActiva(i.id)}
              onRevisar={() => setRevisando(i)}
            />
          ))}
        </div>
      )}

      {/* Modal de revisión */}
      {revisando && (
        <ModalRevision
          inc={revisando}
          onSinCambios={revisarSinCambios}
          onConCambios={revisarConCambios}
          onClose={() => setRevisando(null)}
          obraId={obra.id}
        />
      )}
    </div>
  );
}

// ─── MÓDULO: Acta de seguimiento de obra ──────────────────────────────────────
// Registro de temas pendientes que surgen en reuniones de seguimiento (presenciales o
// telemáticas), organizado por obra → reuniones → puntos. Sustituye a la antigua vista
// global "Seguimiento" del sidebar (tabla `seguimiento`, registro plano sin reuniones):
// esa vista se ha retirado y sus puntos se migran automáticamente a este módulo
// (ver migrarSeguimientoGlobalAntiguo).

const TEMATICAS_SEG_DEF = ['Estructuras', 'Instalaciones', 'Obra civil', 'Acabados', 'Planificación', 'Costes', 'Otros'];

const FASES_SEG = { pre: 'Preconstrucción', obra: 'Obra', post: 'Postobra' };
const TEMATICAS_SEG_POR_FASE_DEF = {
  pre: ['Compañías', 'Proyecto', 'Planificación', 'Costes', 'Licitación'],
  obra: TEMATICAS_SEG_DEF,
  post: ['Repasos', 'Puestas en marcha', 'Ayuntamiento', 'Compañías', 'LPO'],
};
// Compatibilidad: si la obra solo tiene el `seguimientoTematicas` plano antiguo con un
// valor ya personalizado por el usuario, se respeta como lista de la fase "obra" (la única
// que existía hasta ahora) en vez de descartarlo al introducir temáticas por fase.
function tematicasSegPorFase(obra) {
  if (obra.seguimientoTematicasPorFase) return obra.seguimientoTematicasPorFase;
  const plano = obra.seguimientoTematicas;
  const personalizado = plano?.length && JSON.stringify(plano) !== JSON.stringify(TEMATICAS_SEG_DEF);
  return { ...TEMATICAS_SEG_POR_FASE_DEF, obra: personalizado ? plano : TEMATICAS_SEG_POR_FASE_DEF.obra };
}
function tematicasSegDeFase(obra, fase) {
  const t = tematicasSegPorFase(obra)[fase || obra.seguimientoFase || 'obra'];
  return t?.length ? t : TEMATICAS_SEG_POR_FASE_DEF.obra;
}
// Unión de las temáticas de las 3 fases, para filtros que no están atados a una fase concreta
// (p. ej. el filtro del registro de puntos, que mezcla puntos de cualquier fase histórica).
function tematicasSegTodasFases(obra) {
  const por = tematicasSegPorFase(obra);
  return [...new Set([...por.pre, ...por.obra, ...por.post])];
}

const ESTADOS_SEG_INFO = {
  curso:    { label: 'En curso',  bg: '#FEF3DB', color: '#7C4A00' },
  decidido: { label: 'Decidido',  bg: '#E9E6FB', color: '#4A3B8F' },
  cerrado:  { label: 'Cerrado',   bg: '#E8F5E0', color: '#2D5E10' },
};

const ISO_DATE_RX = /^\d{4}-\d{2}-\d{2}$/;
function quitarAcentos(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, ''); }
function nuevoNumSeguimiento(n) { return 'P-' + String(n).padStart(3, '0'); }
function historialSeg(entry) { return { id: uid(), fecha: today(), momento: now(), ...entry }; }
function vencidoSeg(p) { return p.estado !== 'cerrado' && ISO_DATE_RX.test(p.fechaLimite || '') && p.fechaLimite < today(); }
function fmtLimiteSeg(v) { return !v ? '—' : ISO_DATE_RX.test(v) ? fmtDate(v) : v; }

// Clasificación local del estado a partir del texto de la nota — reglas de redacción
// típicas de actas de obra en castellano, sin IA (adaptadas de la herramienta que ya
// usa un compañero para lo mismo). Es solo una propuesta inicial: el usuario puede
// pisarla siempre con el selector de estado (y entonces queda marcada `estadoManual`).
const RX_SEG_CURSO = [
  /est[aá] pendiente/, /queda pendiente/, /pendiente de/, /^pendiente/, /se debe /, /se deben /,
  /debe definirse/, /debe decidirse/, /hay que /, /habr[aá] que /, /se tiene que /, /falta /, /faltan /,
  /por definir/, /a definir/, /sin definir/, /se solicita(?!r)/, /^reclamar/, /^revisar/, /^enviar/,
  /^corregir/, /^actualizar/, /^incluir/, /^insistir/,
];
const RX_SEG_CERRADO = [
  /se ha (enviado|realizado|ejecutado|entregado|resuelto|solucionado|firmado|recibido|aprobado|cerrado|completado|instalado|facilitado|remitido|corregido|actualizado|incorporado)/,
  /se han (enviado|realizado|ejecutado|entregado|resuelto|recibido|aprobado|firmado|incorporado)/,
  /ya se ha/, /ya est[aá] (hecho|ejecutado|resuelto|enviado)/,
  /ha sido (enviado|realizado|ejecutado|entregado|resuelto|aprobado|firmado)/,
  /queda (resuelto|solucionado|cerrado)/, /se da por (cerrado|resuelto)/,
  /\bresuelto\b/, /\bsolucionado\b/, /\bcompletado\b/, /\bfinalizado\b/,
];
const RX_SEG_DECIDIDO = [
  /se decide/, /se indica/, /se acuerda/, /se aprueba/, /se da soluci[oó]n/, /se soluciona/,
  /se concreta/, /se define /, /se confirma/, /se mantiene/, /se opta/,
];
const RX_SEG_FUTURO = /[a-zñ]{3,}(?:ar[aá]|er[aá]|ir[aá]|ar[aá]n|er[aá]n|ir[aá]n)(?=[\s.,;:)]|$)/;

function clasificarEstadoSeguimiento(texto) {
  const n = quitarAcentos(texto).trim();
  if (!n) return 'curso';
  if (RX_SEG_CURSO.some(r => r.test(n))) return 'curso';
  if (RX_SEG_CERRADO.some(r => r.test(n))) return 'cerrado';
  if (RX_SEG_DECIDIDO.some(r => r.test(n)) || RX_SEG_FUTURO.test(String(texto).toLowerCase())) return 'decidido';
  return 'curso';
}

// Sugerencias de relación con puntos pendientes por similitud de palabras (Jaccard sobre
// tokens, sin palabras vacías) — igual que la clasificación, sin IA ni llamadas de red.
const STOP_SEG = new Set('para como este esta estos estas entre sobre desde hasta donde cuando porque pero tambien debe deben debera seran sera hara haran realizara enviara parte todos todas cada otra otro otros otras mismo misma segun puede pueden tiene tienen hacer realizar enviar solicita solicitar indica decide queda pendiente'.split(' '));
function tokensSeg(s) { return new Set(quitarAcentos(s).split(/[^a-z0-9ñ]+/).filter(w => w.length > 3 && !STOP_SEG.has(w))); }
function jaccardSeg(a, b) {
  const A = tokensSeg(a), B = tokensSeg(b);
  if (!A.size || !B.size) return 0;
  let inter = 0;
  A.forEach(w => { if (B.has(w)) inter++; });
  return inter / (A.size + B.size - inter);
}
function sugerirRelacionadosSeg(texto, candidatos) {
  const estado = clasificarEstadoSeguimiento(texto);
  const out = [];
  candidatos.forEach(t => {
    const sim = jaccardSeg(texto, t.texto);
    if (sim < 0.3) return;
    let propuesta = null;
    if (estado === 'cerrado') propuesta = 'cerrado';
    else if (estado === 'decidido' && t.estado === 'curso') propuesta = 'decidido';
    if (!propuesta) return;
    out.push({ id: uid(), puntoId: t.id, propuesta, confianza: sim });
  });
  return out.sort((a, b) => b.confianza - a.confianza).slice(0, 5);
}

// Aviso en vivo de posibles datos personales en el texto de una nota/punto (DNI/NIE,
// teléfono, cuenta bancaria, correo, términos de salud) — adaptado del prototipo, sin IA,
// solo regex. Es un aviso, nunca bloquea: el usuario decide si lo deja o lo anonimiza.
function detectarPersonalesSeg(t) {
  const s = String(t || ''), hallazgos = [];
  if (/\b\d{8}\s?-?[A-Za-z]\b/.test(s) || /\b[XYZxyz]\s?-?\d{7}\s?-?[A-Za-z]\b/.test(s)) hallazgos.push('DNI/NIE');
  if (/(?:\+34[\s.]?)?\b[6789]\d{2}[\s.]?\d{3}[\s.]?\d{3}\b/.test(s)) hallazgos.push('teléfono');
  if (/\bES\d{2}[\s]?(?:\d{4}[\s]?){5}\b/i.test(s)) hallazgos.push('cuenta bancaria');
  if (/[\w.+-]+@[\w-]+\.[\w.]+/.test(s)) hallazgos.push('correo electrónico');
  if (/\b(baja m[ée]dica|enfermedad|diagn[óo]stic|lesi[óo]n|accidente laboral|hospital|tratamiento m[ée]dico|discapacidad|embaraz)/i.test(s)) hallazgos.push('datos de salud');
  return hallazgos;
}

// Actualización optimista local (el guardado real a Supabase lo hace saveUnaObra, que
// compara por referencia y sube solo los puntos/reuniones que cambiaron — igual que
// incidencias/notas). Las eliminaciones sí se hacen explícitas aquí porque ese diff por
// referencia nunca detecta que un elemento ha desaparecido del array.
function guardarPuntoSeg(obra, onSave, punto, extra = {}) {
  const lista = obra.seguimientoPuntos.some(p => p.id === punto.id)
    ? obra.seguimientoPuntos.map(p => p.id === punto.id ? punto : p)
    : [...obra.seguimientoPuntos, punto];
  onSave({ ...obra, ...extra, seguimientoPuntos: lista });
}
async function eliminarPuntoSeg(obra, onSave, puntoId) {
  onSave({ ...obra, seguimientoPuntos: obra.seguimientoPuntos.filter(p => p.id !== puntoId) });
  try { await window.db.deleteModulo('seguimiento_puntos', puntoId); }
  catch (e) { console.error('Error eliminando punto de seguimiento:', e); }
}
// Cambio de estado en bloque desde el registro (selección múltiple) — un único onSave con
// todos los puntos afectados en vez de uno por punto, para no disparar varios guardados seguidos.
function cambiarEstadoBulkSeg(obra, onSave, ids, nuevoEstado) {
  const idsSet = new Set(ids);
  const lista = obra.seguimientoPuntos.map(p => {
    if (!idsSet.has(p.id) || p.estado === nuevoEstado) return p;
    return {
      ...p, estado: nuevoEstado, estadoManual: true,
      fechaResolucion: nuevoEstado === 'cerrado' ? today() : (p.estado === 'cerrado' ? '' : p.fechaResolucion),
      historial: [...(p.historial || []), historialSeg({ reunionId: null, tipo: 'estado', de: p.estado, a: nuevoEstado, texto: 'Cambio en bloque' })],
    };
  });
  onSave({ ...obra, seguimientoPuntos: lista });
}
// Eliminación en bloque desde el registro (selección múltiple) — igual criterio que
// cambiarEstadoBulkSeg (un único onSave con el array ya filtrado) más un deleteModulo por
// punto: las eliminaciones son explícitas porque el diffing por referencia de saveUnaObra
// nunca detecta que un elemento ha desaparecido del array (ver eliminarPuntoSeg).
async function eliminarPuntosBulkSeg(obra, onSave, ids) {
  const idsSet = new Set(ids);
  onSave({ ...obra, seguimientoPuntos: obra.seguimientoPuntos.filter(p => !idsSet.has(p.id)) });
  await Promise.all(ids.map(id => window.db.deleteModulo('seguimiento_puntos', id).catch(e => console.error('Error eliminando punto de seguimiento:', e))));
}
// Aplica una o varias propuestas de "repaso de finalización" (candidatos detectados por
// similitud contra el historial) en un único onSave — si se hiciera una llamada de guardado
// por propuesta, cada una leería `obra.seguimientoPuntos` ya desactualizado por la anterior
// (la prop no se refresca hasta el siguiente render) y se perderían cambios por el camino,
// igual que el bug real que ya encontró el revisor en PuntoSegModal.
function aplicarPropuestasBulkSeg(obra, onSave, acciones, reunionId) {
  const porId = new Map(obra.seguimientoPuntos.map(p => [p.id, p]));
  const relLinks = new Map();
  acciones.forEach(({ puntoId, propuesta, notaId }) => {
    const t = porId.get(puntoId); if (!t) return;
    const n = notaId ? porId.get(notaId) : null;
    const texto = n ? `Relacionado con ${nuevoNumSeguimiento(n.num)} en el repaso de finalización` : 'Cambio en el repaso de finalización';
    const actualizado = propuesta === 'cerrar'
      ? { ...t, estado: 'cerrado', estadoManual: true, fechaResolucion: today(), cerradoPor: notaId ? { puntoId: notaId } : null,
          historial: [...(t.historial || []), historialSeg({ reunionId, tipo: 'cierre', de: t.estado, a: 'cerrado', texto })] }
      : { ...t, estado: 'decidido', estadoManual: true,
          historial: [...(t.historial || []), historialSeg({ reunionId, tipo: 'estado', de: t.estado, a: 'decidido', texto })] };
    porId.set(t.id, actualizado);
    if (n) { if (!relLinks.has(n.id)) relLinks.set(n.id, new Set()); relLinks.get(n.id).add(t.id); }
  });
  relLinks.forEach((ids, notaId) => {
    const n = porId.get(notaId); if (!n) return;
    porId.set(notaId, { ...n, relacionados: [...new Set([...(n.relacionados || []), ...ids])] });
  });
  onSave({ ...obra, seguimientoPuntos: obra.seguimientoPuntos.map(p => porId.get(p.id)) });
}
// Candidatos a cierre/decisión por similitud de texto contra TODO el historial de la obra
// (no solo contra lo tratado hoy) — puerto del branch de reglas locales de finalizar() del
// prototipo del compañero, sin IA. Para cada punto abierto busca la nota (otro punto) más
// parecida dada de alta igual o después que él y cuyo estado actual ya resuelve algo.
function candidatosRepasoSeg(puntos, excluirIds) {
  const abiertos = puntos.filter(p => p.estado !== 'cerrado' && !excluirIds.has(p.id));
  const candidatos = [];
  abiertos.forEach(t => {
    let mejor = null;
    puntos.forEach(n => {
      if (n.id === t.id) return;
      if (n.fechaAlta < t.fechaAlta) return;
      if (n.fechaAlta === t.fechaAlta && (n.num || 0) < (t.num || 0)) return;
      const propuesta = n.estado === 'cerrado' ? 'cerrar' : (n.estado === 'decidido' && t.estado === 'curso' ? 'decidido' : null);
      if (!propuesta) return;
      const sim = jaccardSeg(t.texto, n.texto);
      if (sim < 0.3) return;
      if (!mejor || sim > mejor.confianza) mejor = { id: t.id, propuesta, notaId: n.id, confianza: sim };
    });
    if (mejor) candidatos.push(mejor);
  });
  return candidatos;
}
// Exporta el registro de puntos a un Excel real tipo tabla (filtros por columna + cabecera
// fija + bandas de color, igual que la plantilla manual que usaba Jan antes de este módulo,
// que también era una Tabla de Excel) y con el Estado coloreado y las filas fuera de plazo
// resaltadas en rojo — la plantilla original tenía pensado ese mismo coloreado por formato
// condicional, pero la regla estaba rota (apuntaba a una celda ya borrada, #REF!) y nunca
// llegaba a pintar nada; aquí se aplica el color directamente, así que siempre funciona.
// Usa exceljs (no XLSX/SheetJS, que en su edición gratuita no escribe estilos) solo para
// generar el archivo de salida; la importación sigue leyendo con XLSX más arriba. Se carga con
// import() dinámico porque exceljs pesa casi 1MB — como bundlearlo de forma estática incluso
// rompía el build (el chunk principal superaba el límite de 2MB de precache de Workbox). El
// import() dinámico por sí solo NO basta para que sea perezoso de verdad: Workbox precachea
// igualmente cualquier chunk generado, sin mirar si el punto de entrada llega a pedirlo — por
// eso además hace falta excluirlo a mano en vite.config.js (`workbox.globIgnores`), si no se
// descargaría en la instalación de la PWA igual que si fuera estático.
async function exportarSeguimientoExcel(obra) {
  const { default: ExcelJS } = await import('exceljs');
  const puntos = [...(obra.seguimientoPuntos || [])].sort((a, b) => (a.num || 0) - (b.num || 0));
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Plaat Arquitectura Técnica';
  wb.created = new Date();
  const ws = wb.addWorksheet('Seguimiento', { views: [{ state: 'frozen', ySplit: 10 }] });
  const NEGRO = 'FF1A1A1A', GRIS_CAJETIN = 'FF595959', BLANCO = 'FFFFFFFF';

  ws.mergeCells('A1:I1');
  ws.getCell('A1').value = obra.nombre || 'Obra';
  ws.getCell('A1').font = { bold: true, size: 14 };
  ws.mergeCells('A2:I2');
  ws.getCell('A2').value = [obra.emplazamiento, obra.propiedad || obra.cliente].filter(Boolean).join(' · ');
  ws.getCell('A2').font = { color: { argb: 'FF6B6B66' }, size: 10 };
  ws.mergeCells('A3:I3');
  const abiertos = puntos.filter(p => p.estado !== 'cerrado').length;
  ws.getCell('A3').value = `Registro de seguimiento exportado el ${fmtDate(today())} — ${puntos.length} puntos (${abiertos} abiertos, ${puntos.length - abiertos} cerrados)`;
  ws.getCell('A3').font = { italic: true, color: { argb: 'FF9B9B97' }, size: 9.5 };

  // Cajetín igual al del Excel manual que se usaba antes de este módulo (banda "SEGUIMIENTO DE
  // TEMAS" + fila DO / PM-DEO / CONTRATISTA + banda "LISTADO DE TEMAS"), para que el fichero
  // exportado sea reconocible por quien ya conocía esa plantilla — ver consulta de Marta Colomo
  // (25 nov 2026): "el formato y cabecera no coincide con el Excel original al exportarlo".
  ws.mergeCells('A5:I5');
  ws.getCell('A5').value = 'SEGUIMIENTO DE TEMAS';
  ws.getCell('A5').font = { bold: true, size: 12, color: { argb: BLANCO } };
  ws.getCell('A5').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NEGRO } };
  ws.getCell('A5').alignment = { vertical: 'middle' };

  ws.mergeCells('A6:B6'); ws.mergeCells('C6:E6'); ws.mergeCells('F6:I6');
  ws.mergeCells('A7:B7'); ws.mergeCells('C7:E7'); ws.mergeCells('F7:I7');
  [['A6', 'DO:'], ['C6', 'PM / DEO:'], ['F6', 'CONTRATISTA']].forEach(([ref, label]) => {
    const cell = ws.getCell(ref);
    cell.value = label;
    cell.font = { bold: true, size: 9.5, color: { argb: BLANCO } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GRIS_CAJETIN } };
  });
  [['A7', obra.direccionObra || ''], ['C7', 'PLAAT'], ['F7', obra.constructora || '']].forEach(([ref, val]) => {
    ws.getCell(ref).value = val;
    ws.getCell(ref).font = { size: 10 };
  });

  ws.mergeCells('A9:I9');
  ws.getCell('A9').value = 'LISTADO DE TEMAS';
  ws.getCell('A9').font = { bold: true, size: 11, color: { argb: BLANCO } };
  ws.getCell('A9').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NEGRO } };
  ws.getCell('A9').alignment = { vertical: 'middle' };

  // Mismas columnas que la plantilla original (Num/Descripción/Responsable/Disciplina/3 fechas/
  // Estado/Observaciones) — el "motivo" propio de la app (captura rápida sin título) y el log de
  // `comentarios` se vuelcan juntos en Observaciones para no perder información aunque el Excel
  // original no tuviera una columna separada para eso.
  const columnas = [
    { name: 'Num', width: 10 }, { name: 'Descripción', width: 34 },
    { name: 'Responsable', width: 16 }, { name: 'Disciplina', width: 16 },
    { name: 'Fecha apertura', width: 13 }, { name: 'Fecha límite de respuesta', width: 16 }, { name: 'Fecha cierre', width: 13 },
    { name: 'Estado', width: 13 }, { name: 'Observaciones', width: 50 },
  ];
  columnas.forEach((c, i) => { ws.getColumn(i + 1).width = c.width; });

  const filas = puntos.map(p => [
    nuevoNumSeguimiento(p.num), tituloPuntoSeg(p), p.responsable || '', p.tematica || '',
    fmtDate(p.fechaAlta), fmtLimiteSeg(p.fechaLimite), p.fechaResolucion ? fmtDate(p.fechaResolucion) : '',
    ESTADOS_SEG_INFO[p.estado]?.label || p.estado,
    [p.texto, ...(p.comentarios || []).map(c => `${fmtShort(c.creadaEn)}: ${c.texto}`)].filter(Boolean).join(' · '),
  ]);
  ws.addTable({
    name: 'Seguimiento', ref: 'A10', headerRow: true, totalsRow: false,
    style: { theme: 'TableStyleMedium2', showRowStripes: true },
    columns: columnas.map(c => ({ name: c.name, filterButton: true })),
    rows: filas.length ? filas : [['', '', '', '', '', '', '', '', '']],
  });

  puntos.forEach((p, i) => {
    const row = ws.getRow(11 + i);
    row.getCell(2).font = { bold: true };
    row.getCell(2).alignment = { wrapText: true, vertical: 'top' };
    row.getCell(9).alignment = { wrapText: true, vertical: 'top' };
    [5, 6, 7, 8].forEach(c => { row.getCell(c).alignment = { horizontal: 'center', vertical: 'top' }; });
    const info = ESTADOS_SEG_INFO[p.estado];
    if (info) row.getCell(8).font = { bold: true, color: { argb: 'FF' + info.color.replace('#', '') } };
    if (vencidoSeg(p)) row.getCell(6).font = { bold: true, color: { argb: 'FFB3261E' } };
  });

  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const nomObra = (obra.nombre || 'Obra').replace(/[^a-zA-Z0-9À-ÿ\s\-_]/g, '').trim().replace(/\s+/g, '_');
  const fileName = `${nomObra}_Seguimiento_${today()}.xlsx`;
  // Intenta descarga con nombre (Chrome/Firefox/Edge); iOS Safari no soporta a.download, abre en pestaña nueva.
  const a = document.createElement('a');
  a.href = url; a.download = fileName;
  if (typeof a.download !== 'undefined') { document.body.appendChild(a); a.click(); document.body.removeChild(a); }
  else window.open(url, '_blank');
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

// Normaliza una temática en bruto del Excel manual a la grafía ya usada en la app cuando
// coincide con una conocida (p. ej. "ESTRUCTURA" → "Estructuras") — importa para que el punto
// encaje con el filtro de temática y con `reunion.tematica` (comparación exacta de texto en
// `anexoPuntosSeg`, `pendientes`, `candidatosRepasoSeg`...). Lo que no se reconoce se deja en
// formato Título en vez de forzarlo a "Otros", para no perder la información original.
const TEMATICAS_IMPORT_CANON = {
  ESTRUCTURA: 'Estructuras', ESTRUCTURAS: 'Estructuras',
  INSTALACION: 'Instalaciones', INSTALACIONES: 'Instalaciones',
  'OBRA CIVIL': 'Obra civil',
  ACABADO: 'Acabados', ACABADOS: 'Acabados',
  PLANIFICACION: 'Planificación',
  COSTE: 'Costes', COSTES: 'Costes',
  OTRO: 'Otros', OTROS: 'Otros',
};
function normalizarTematicaImport(raw) {
  const s = (raw ?? '').toString().trim();
  if (!s) return '';
  const key = quitarAcentos(s).toUpperCase();
  if (TEMATICAS_IMPORT_CANON[key]) return TEMATICAS_IMPORT_CANON[key];
  return s.toLowerCase().replace(/(^|\s)\S/g, c => c.toUpperCase());
}

// Convierte una fecha de Excel (número de serie del sistema 1900 de una celda con formato de
// fecha real, o texto DD/MM/AAAA de hojas más antiguas) a ISO 'YYYY-MM-DD'.
function excelFechaISO(v) {
  if (v == null || v === '') return '';
  if (typeof v === 'number') {
    const ms = Math.floor(v - 25569) * 86400000;
    return new Date(ms).toISOString().slice(0, 10);
  }
  const s = String(v).trim();
  if (ISO_DATE_RX.test(s)) return s;
  const m = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/);
  if (!m) return '';
  let [, d, mo, y] = m;
  if (y.length === 2) y = '20' + y;
  return `${y}-${mo.padStart(2, '0')}-${d.padStart(2, '0')}`;
}

// Lee el Excel "manual" de seguimiento de temas que se usaba obra a obra antes de este módulo
// (p. ej. las hojas tipo Ferrovial: Num / Descripción / Responsable / Disciplina / Fecha
// apertura / Fecha límite de respuesta / Fecha cierre / Estado / Observaciones). La cabecera
// se busca dinámicamente (columna "Num." + alguna columna "Estado" en la misma fila) porque
// las filas de preámbulo (promoción, promotor, DO...) varían de obra a obra, y las demás
// columnas se localizan por su texto (no por posición fija) para no asumir un orden de
// columnas concreto — ver nota en parseExcelSeguimientoManual.
// Responsable/Disciplina se leen literales (Responsable → responsable, Disciplina → temática):
// una versión anterior asumía el contenido invertido respecto al título de la columna para
// una plantilla concreta, pero la consulta real de Marta Colomo (25 nov 2026, Excel de
// otra obra) confirmó sobre datos reales que el contenido SÍ se corresponde con el título
// literal de cada columna (p. ej. "Responsable"=WIT/EIPE, "Disciplina"=Licencia/Compañías).
function parseExcelSeguimientoManual(uint8) {
  const wb = XLSX.read(uint8, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
  const headerIdx = rows.findIndex(r => {
    const col0 = quitarAcentos(r?.[0] ?? '').replace(/\./g, '').trim();
    return col0 === 'num' && r.some(c => quitarAcentos(c ?? '').includes('estado'));
  });
  if (headerIdx < 0) throw new Error('No se encontró la fila de cabecera (se busca una columna "Num." y otra "Estado").');
  const header = rows[headerIdx];
  // Columnas localizadas por el texto de la cabecera (no por posición fija): la plantilla
  // manual varía ligeramente de obra a obra (con o sin columna "Motivo", "Fecha límite" vs
  // "Fecha límite de respuesta"...) y asumir un orden fijo de columnas fue justo el bug real
  // reportado por Marta Colomo (25 nov 2026): al dar por hecho una columna "Motivo" que la
  // plantilla real no tiene, todo lo que venía después (fechas, estado, observaciones) se leía
  // de la celda de al lado — fechas sin sentido, "motivo" con un número de serie de Excel en
  // vez de texto, y las observaciones reales perdidas.
  const col = (...variantes) => header.findIndex(c => {
    const n = quitarAcentos(c ?? '').toLowerCase().trim();
    return variantes.some(v => n === v || n.startsWith(v));
  });
  const iDescripcion = col('descripcion', 'titulo');
  const iResponsable = col('responsable');
  const iDisciplina = col('disciplina');
  const iTematica = col('tematica');
  const iMotivo = col('motivo');
  const iApertura = col('fecha apertura');
  const iLimite = col('fecha limite');
  const iCierre = col('fecha cierre');
  const iEstado = col('estado');
  const iObservaciones = col('observaciones');
  // Si no se localiza ni "Descripción"/"Título" ni "Observaciones", probablemente la cabecera
  // tiene un formato distinto al previsto (y no solo le falta una columna opcional) — mejor
  // avisar aquí que importar puntos en blanco sin que nadie se dé cuenta.
  if (iDescripcion < 0 && iObservaciones < 0) {
    throw new Error('No se han reconocido las columnas de contenido (ni "Descripción"/"Título" ni "Observaciones"). Revisa que la cabecera de la plantilla no haya cambiado.');
  }
  const get = (r, i) => (i < 0 ? null : r[i]);

  return rows.slice(headerIdx + 1)
    .filter(r => r[0] != null && String(r[0]).trim() !== '')
    .map(r => {
      // "Temática" (si existe, p. ej. reimportando un Excel ya exportado por la propia app)
      // tiene prioridad sobre "Disciplina" para la temática; ambos mapeos son literales.
      const responsable = (get(r, iResponsable) ?? '').toString().trim();
      const tematica = normalizarTematicaImport(get(r, iTematica >= 0 ? iTematica : iDisciplina));
      const estadoRaw = get(r, iEstado);
      const estadoN = quitarAcentos(estadoRaw ?? '');
      const estado = estadoN.includes('resuel') || estadoN.includes('cerrad') ? 'cerrado' : 'curso';
      const fechaAlta = excelFechaISO(get(r, iApertura)) || today();
      const fechaLimite = excelFechaISO(get(r, iLimite));
      const fechaResolucion = excelFechaISO(get(r, iCierre)) || (estado === 'cerrado' ? (fechaLimite || fechaAlta) : '');
      return {
        // numExcel: el "Num" de la fila del Excel, para que el P-xxx asignado al importar
        // coincida con el que ya conocen los contratistas (ver puntosDesdeImportSeg).
        numExcel: Number(r[0]) || null,
        // Si el Excel no trae "Motivo" (la plantilla manual habitual no tiene esa columna), se
        // deja vacío en vez de repetir la Descripción: ya sale como título, y
        // layoutPuntoSeg()/dibujarContenidoPuntoSeg() (PDF) y la fila del registro mostrarían
        // la misma frase dos veces si también se copiara aquí.
        titulo: (get(r, iDescripcion) ?? '').toString().trim(),
        texto: (get(r, iMotivo) ?? '').toString().trim(),
        responsable, tematica,
        fechaAlta, fechaLimite, fechaResolucion, estado,
        observaciones: (get(r, iObservaciones) ?? '').toString().trim(),
      };
    });
}

// Abre selector de archivo y lee el Excel manual de seguimiento como arrayBuffer
function importarExcelSeguimientoManual(cb) {
  const inp = document.createElement('input');
  inp.type = 'file'; inp.accept = '.xlsx,.xls';
  inp.style.position = 'fixed'; inp.style.left = '-9999px';
  document.body.appendChild(inp);
  inp.onchange = e => {
    const f = e.target.files[0];
    if (!f) return;
    const r = new FileReader();
    r.onload = ev => {
      try {
        const data = new Uint8Array(ev.target.result);
        const filas = parseExcelSeguimientoManual(data);
        if (filas.length === 0) alert('No se encontraron puntos en el Excel. ¿Es la plantilla de seguimiento de temas?');
        else cb(filas, f.name);
      } catch (err) {
        alert('No se pudo leer el Excel: ' + err.message);
      }
      setTimeout(() => { if (inp.parentNode) document.body.removeChild(inp); }, 100);
    };
    r.readAsArrayBuffer(f);
  };
  inp.click();
}

// Construye los puntos de seguimiento definitivos a partir de las filas en bruto del Excel
// importado. El "Num" de la fila del Excel se usa directamente como num del punto siempre que
// sea un entero parseable — para que el P-xxx de la app coincida con el que ya conocen los
// contratistas por el Excel manual (demanda real: consulta de Marta Colomo, 25 nov 2026,
// "se pone una numeración que no coincide con el Excel"); el contador de la obra solo entra
// como fallback en filas sin un Num utilizable. No reutilizar accidentalmente un num ya
// existente no es crítico — num no es la PK (ver nota sobre `id` más arriba), como mucho se
// vería un "P-xxx" repetido (mismo caso ya documentado para la numeración de temas de Acta VO).
function puntosDesdeImportSeg(obra, filas) {
  let num = obra.seguimientoNextNum || 1;
  return filas.map(f => {
    const usaNumExcel = Number.isFinite(f.numExcel) && f.numExcel > 0;
    const n = usaNumExcel ? f.numExcel : num;
    if (!usaNumExcel) num++;
    const punto = {
      // Si no hay motivo pero sí título, se deja texto vacío (no se duplica la descripción) —
      // solo se usa un texto de relleno cuando ni siquiera hay título.
      id: uid(), num: n, titulo: f.titulo, texto: f.texto || (f.titulo ? '' : '(sin descripción)'),
      tematica: f.tematica, responsable: f.responsable, fase: 'obra',
      fechaAlta: f.fechaAlta, fechaLimite: f.fechaLimite, fechaResolucion: f.fechaResolucion,
      estado: f.estado, estadoManual: true, reunionOrigen: null, numActa: null,
      historial: [historialSeg({ reunionId: null, tipo: 'alta', a: f.estado, texto: 'Importado desde Excel' })],
      relacionados: [], cerradoPor: null, fotos: [],
      comentarios: f.observaciones ? [{ id: uid(), texto: f.observaciones, creadaEn: now() }] : [],
    };
    return punto;
  });
}
function guardarReunionSeg(obra, onSave, reunion) {
  const lista = obra.seguimientoReuniones.some(r => r.id === reunion.id)
    ? obra.seguimientoReuniones.map(r => r.id === reunion.id ? reunion : r)
    : [...obra.seguimientoReuniones, reunion];
  onSave({ ...obra, seguimientoReuniones: lista });
}
// Log libre de seguimiento posterior sobre un punto ya creado (equivalente a la columna
// "Observaciones" del Excel) — distinto del `historial` automático de cambios de campo.
function addComentarioSeg(obra, onSave, puntoId, texto) {
  if (!texto.trim()) return;
  const punto = obra.seguimientoPuntos.find(p => p.id === puntoId);
  if (!punto) return;
  guardarPuntoSeg(obra, onSave, { ...punto, comentarios: [...(punto.comentarios || []), { id: uid(), texto: texto.trim(), creadaEn: now() }] });
}
function delComentarioSeg(obra, onSave, puntoId, comId) {
  const punto = obra.seguimientoPuntos.find(p => p.id === puntoId);
  if (!punto) return;
  guardarPuntoSeg(obra, onSave, { ...punto, comentarios: (punto.comentarios || []).filter(c => c.id !== comId) });
}
// Suma/resta días a una fecha límite ISO (usado al ampliar el plazo de un punto vencido)
function ampliarLimiteSeg(fechaLimite, dias) {
  const base = ISO_DATE_RX.test(fechaLimite || '') ? fechaLimite : today();
  const d = new Date(base); d.setDate(d.getDate() + dias);
  return d.toISOString().slice(0, 10);
}

// ── Migración: registro global antiguo "Seguimiento" (tabla `seguimiento`, sin pestaña
// propia desde ahora) → puntos por obra de este módulo. Se ejecuta una sola vez en
// segundo plano al cargar el tablero; si una obra ya no existe o no es accesible, sus
// puntos antiguos se dejan sin tocar (no se borran) en vez de perderlos.
async function migrarSeguimientoGlobalAntiguo(rows, obrasCompletas, userId) {
  if (!window.db?.getSeguimiento) return;
  let antiguos = [];
  try { antiguos = await window.db.getSeguimiento(); } catch { return; }
  if (!antiguos.length) return;
  const porObra = {};
  antiguos.forEach(p => { if (p.obraId) (porObra[p.obraId] = porObra[p.obraId] || []).push(p); });
  for (const [obraId, lista] of Object.entries(porObra)) {
    const row = rows.find(r => r.id === obraId);
    const obraCompleta = obrasCompletas.find(o => o.id === obraId);
    if (!row || !obraCompleta) continue;
    let siguiente = obraCompleta.seguimientoNextNum || 1;
    try {
      for (const p of lista.slice().sort((a, b) => (a.num || 0) - (b.num || 0))) {
        const estado = p.estado === 'Cerrado' ? 'cerrado' : 'curso';
        const punto = {
          // `id` es el identificador real (único, clave primaria en Supabase) — nunca el
          // "P-xxx" visible, que solo es una etiqueta derivada de `num` (ver nuevoNumSeguimiento).
          // Usar el propio "P-xxx" como id provocaba que dos puntos creados casi a la vez
          // (dos pestañas, o esta migración solapándose con una creación manual) colisionaran
          // en la misma fila y uno se sobrescribiera en silencio.
          id: uid(), num: siguiente++, titulo: '',
          texto: p.tema || '', tematica: p.tematica || '', responsable: p.responsable || '',
          fechaAlta: p.fecha || today(), fechaLimite: p.fechaLimite || '', fechaResolucion: p.fechaResolucion || '',
          estado, estadoManual: true, reunionOrigen: null, numActa: null,
          historial: [historialSeg({ reunionId: null, tipo: 'alta', a: estado, texto: `Migrado del registro de seguimiento anterior${p.via ? ' (vía ' + p.via + ')' : ''}.` })],
          relacionados: [], cerradoPor: null, fotos: [], comentarios: [],
        };
        await window.db.upsertModulo('seguimiento_puntos', { id: punto.id, obra_id: obraId, data: punto, updated_at: now() });
      }
      await window.db.upsertObra({ id: obraId, user_id: userId, data: { ...row.data, seguimientoNextNum: siguiente }, updated_at: now() });
      for (const p of lista) await window.db.deletePuntoSeg(p.id).catch(() => {});
    } catch (e) { console.error('Error migrando seguimiento antiguo de la obra', obraId, e); }
  }
}

// Título corto a mostrar: el campo `titulo` si existe, si no las primeras palabras del
// motivo (`texto`) — igual patrón que `tituloDisplay` en los temas del Acta VO. Se corta
// por palabra entera (nunca a mitad) para no dejar una frase con pinta de inacabada.
function tituloPuntoSeg(p) {
  if (p.titulo) return p.titulo;
  const t = p.texto || '';
  if (t.length <= 80) return t;
  const corte = t.lastIndexOf(' ', 80);
  return t.slice(0, corte > 0 ? corte : 80) + '…';
}

function FilaPuntoSeg({ punto: p, onClick, seleccionable, seleccionado, onToggleSel, numRepetido }) {
  const info = ESTADOS_SEG_INFO[p.estado] || ESTADOS_SEG_INFO.curso;
  return (
    <div className="hov-row" style={{ padding: '10px 16px', borderTop: '1px solid #F0EFEA', display: 'flex', alignItems: 'flex-start', gap: 10 }}>
      {seleccionable && (
        <input type="checkbox" checked={!!seleccionado} onChange={e => { e.stopPropagation(); onToggleSel(); }} onClick={e => e.stopPropagation()}
          style={{ width: 16, height: 16, marginTop: 3, flexShrink: 0, cursor: 'pointer' }} />
      )}
      <div onClick={onClick} style={{ flex: 1, minWidth: 0, display: 'flex', alignItems: 'flex-start', gap: 10, cursor: 'pointer' }}>
        <div style={{ fontSize: 11.5, fontWeight: 700, color: numRepetido ? '#C47610' : '#9B9B97', width: 46, flexShrink: 0, paddingTop: 2, display: 'flex', alignItems: 'center', gap: 2 }}>
          {nuevoNumSeguimiento(p.num)}
          {numRepetido && <span title="Este número coincide con otro punto del registro (no se ha perdido ningún dato: num no es el identificador real, solo el P-xxx visible)."><Icon name="warning" size={10} style={{ color: '#C47610' }} /></span>}
        </div>
        <div style={{ flex: 1, minWidth: 0 }}>
          <div style={{ fontSize: 13, color: '#16160F', lineHeight: 1.4 }}>
            {tituloPuntoSeg(p)}
            {(p.fotos || []).length > 0 && <span style={{ marginLeft: 6, fontSize: 11, color: '#9B9B97' }}>📎 {p.fotos.length}</span>}
            {(p.comentarios || []).length > 0 && <span style={{ marginLeft: 6, fontSize: 11, color: '#9B9B97' }}>💬 {p.comentarios.length}</span>}
          </div>
          <div style={{ fontSize: 11.5, color: '#9B9B97', marginTop: 3, display: 'flex', gap: 10, flexWrap: 'wrap' }}>
            {p.tematica && <span>{p.tematica}</span>}
            {p.responsable && <span>{p.responsable}</span>}
            <span style={{ color: vencidoSeg(p) ? '#B3261E' : '#9B9B97', fontWeight: vencidoSeg(p) ? 600 : 400 }}>Límite: {fmtLimiteSeg(p.fechaLimite)}</span>
          </div>
        </div>
        <Pill label={info.label} bg={info.bg} color={info.color} />
      </div>
    </div>
  );
}

function ModalNuevaReunionSeg({ obra, onSave, onCrear, onClose }) {
  const [fase, setFase] = useState(obra.seguimientoFase || 'obra');
  const tematicas = tematicasSegDeFase(obra, fase);
  const [f, setF] = useState({ fecha: today(), titulo: '', tematica: tematicas[0] || '', modalidad: 'presencial', lugar: '', asistentes: [] });
  const upd = (k, v) => setF(prev => ({ ...prev, [k]: v }));

  function cambiarFase(nueva) {
    setFase(nueva);
    const lista = tematicasSegDeFase(obra, nueva);
    upd('tematica', lista[0] || '');
  }

  function crear() {
    if (!f.tematica.trim()) return;
    // La fase elegida pasa a ser la fase "actual" de la obra para la próxima vez (igual
    // que el prototipo hacía con `O.ultimaFase`).
    if (fase !== obra.seguimientoFase) onSave({ ...obra, seguimientoFase: fase });
    onCrear({
      id: 'R' + uid(), fecha: f.fecha, titulo: f.titulo.trim(), tematica: f.tematica.trim(), fase,
      modalidad: f.modalidad, lugar: f.lugar.trim(), asistentes: f.asistentes,
      estado: 'abierta', creadaEn: now(),
    });
  }

  return (
    <Modal title="Nueva reunión de seguimiento" onClose={onClose} wide
      footer={<><div /><Btn primary onClick={crear}>Empezar reunión</Btn></>}>
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
        <Field label="Fecha"><input type="date" value={f.fecha} onChange={e => upd('fecha', e.target.value)} /></Field>
        <Field label="Fase">
          <select value={fase} onChange={e => cambiarFase(e.target.value)}>
            {Object.entries(FASES_SEG).map(([k, v]) => <option key={k} value={k}>{v}</option>)}
          </select>
        </Field>
        <Field label="Temática">
          <input value={f.tematica} onChange={e => upd('tematica', e.target.value)} list="tematicasSegList" />
          <datalist id="tematicasSegList">{tematicas.map(t => <option key={t} value={t} />)}</datalist>
        </Field>
        <Field label="Título (opcional)"><input value={f.titulo} onChange={e => upd('titulo', e.target.value)} placeholder="p. ej. Seguimiento instalaciones" /></Field>
        <Field label="Modalidad">
          <select value={f.modalidad} onChange={e => upd('modalidad', e.target.value)}>
            <option value="presencial">Presencial</option>
            <option value="video">Videollamada</option>
          </select>
        </Field>
        <Field label="Lugar (si presencial)"><input value={f.lugar} onChange={e => upd('lugar', e.target.value)} disabled={f.modalidad !== 'presencial'} /></Field>
      </div>
      <div style={{ marginTop: 14 }}>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', fontWeight: 600, marginBottom: 6 }}>Asistentes</label>
        <AttendeePicker obra={obra} onSave={onSave} selected={f.asistentes} onChange={a => upd('asistentes', a)} />
      </div>
    </Modal>
  );
}

// Selector de asistentes agrupado por empresa (paso 1: empresas convocadas, paso 2:
// personas de cada una) — adaptado de `attPicker()` del prototipo del compañero. Los
// elementos de `selected` llevan `dirId` (referencia al directorio) además del snapshot
// de datos, para poder saber qué casillas están marcadas.
function AttendeePicker({ obra, onSave, selected, onChange }) {
  const directorio = obra.seguimientoDirectorio || [];
  const porEmpresa = {};
  const empresas = [];
  directorio.forEach(d => {
    const e = (d.empresa || '').trim() || 'Sin empresa';
    if (!porEmpresa[e]) { porEmpresa[e] = []; empresas.push(e); }
    porEmpresa[e].push(d);
  });
  const [abiertas, setAbiertas] = useState(() => new Set(
    empresas.filter(e => porEmpresa[e].some(d => selected.some(s => s.dirId === d.id)))
  ));
  const [showForm, setShowForm] = useState(false);
  const [nuevo, setNuevo] = useState({ empresa: '', persona: '', rol: '', email: '', telefono: '' });

  const snap = d => ({ dirId: d.id, empresa: d.empresa, persona: d.persona, rol: d.rol, email: d.email, telefono: d.telefono });

  function toggleEmpresa(e) {
    const on = !abiertas.has(e);
    setAbiertas(s => { const n = new Set(s); on ? n.add(e) : n.delete(e); return n; });
    if (!on) onChange(selected.filter(s => !porEmpresa[e].some(d => d.id === s.dirId)));
  }
  function toggleUno(d) {
    const yaSel = selected.some(s => s.dirId === d.id);
    onChange(yaSel ? selected.filter(s => s.dirId !== d.id) : [...selected, snap(d)]);
  }
  function toggleTodosEmpresa(e) {
    const ds = porEmpresa[e];
    const todos = ds.every(d => selected.some(s => s.dirId === d.id));
    onChange(todos
      ? selected.filter(s => !ds.some(d => d.id === s.dirId))
      : [...selected.filter(s => !ds.some(d => d.id === s.dirId)), ...ds.map(snap)]);
  }
  function addNuevo() {
    if (!nuevo.persona.trim() && !nuevo.empresa.trim()) return;
    const d = { id: uid(), empresa: nuevo.empresa.trim(), rol: nuevo.rol.trim(), persona: nuevo.persona.trim(), email: nuevo.email.trim(), telefono: nuevo.telefono.trim() };
    onSave({ ...obra, seguimientoDirectorio: [...directorio, d] });
    onChange([...selected, snap(d)]);
    setAbiertas(s => new Set(s).add(d.empresa || 'Sin empresa'));
    setNuevo({ empresa: '', persona: '', rol: '', email: '', telefono: '' });
    setShowForm(false);
  }

  return (
    <div>
      {empresas.length === 0 ? (
        <div style={{ fontSize: 12, color: '#9B9B97', marginBottom: 8 }}>El directorio de esta obra está vacío. Añade intervinientes abajo.</div>
      ) : (
        <>
          <div style={{ fontSize: 11, color: '#6B6B66', fontWeight: 600, marginBottom: 4 }}>1. Empresas convocadas</div>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6, marginBottom: 10 }}>
            {empresas.map(e => (
              <button key={e} type="button" onClick={() => toggleEmpresa(e)}
                style={{ fontSize: 12, padding: '4px 10px', borderRadius: 20, border: `1px solid ${abiertas.has(e) ? '#16160F' : '#E0DFD9'}`, background: abiertas.has(e) ? '#16160F' : 'transparent', color: abiertas.has(e) ? '#fff' : '#52524E', cursor: 'pointer' }}>
                {e} <span style={{ opacity: .7 }}>{porEmpresa[e].length}</span>
              </button>
            ))}
          </div>
          {abiertas.size > 0 && (
            <>
              <div style={{ fontSize: 11, color: '#6B6B66', fontWeight: 600, marginBottom: 4 }}>
                2. Asistentes {selected.length > 0 && <span style={{ fontWeight: 400, color: '#9B9B97' }}>· {selected.length} seleccionados</span>}
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(200px,1fr))', gap: 8, marginBottom: 10 }}>
                {empresas.filter(e => abiertas.has(e)).map(e => {
                  const ds = porEmpresa[e];
                  const todos = ds.every(d => selected.some(s => s.dirId === d.id));
                  return (
                    <div key={e} style={{ border: '1px solid #E0DFD9', borderRadius: 8, padding: '6px 10px' }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 4 }}>
                        <b style={{ fontSize: 12 }}>{e}</b>
                        <button type="button" onClick={() => toggleTodosEmpresa(e)} style={{ fontSize: 11, background: 'none', border: 'none', color: '#6B6B66', cursor: 'pointer' }}>{todos ? 'Ninguno' : 'Todos'}</button>
                      </div>
                      {ds.map(d => (
                        <label key={d.id} style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 12.5, padding: '2px 0', cursor: 'pointer' }}>
                          <input type="checkbox" checked={selected.some(s => s.dirId === d.id)} onChange={() => toggleUno(d)} />
                          <span>{d.persona || '(sin nombre)'} <span style={{ color: '#9B9B97' }}>{d.rol}</span></span>
                        </label>
                      ))}
                    </div>
                  );
                })}
              </div>
            </>
          )}
        </>
      )}
      {!showForm ? (
        <Btn sm onClick={() => setShowForm(true)}>+ Añadir asistente que no está en la lista</Btn>
      ) : (
        <div style={{ border: '1px solid #16160F', borderRadius: 8, padding: 10 }}>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill,minmax(110px,1fr))', gap: 6 }}>
            <input placeholder="Empresa" value={nuevo.empresa} onChange={e => setNuevo(n => ({ ...n, empresa: e.target.value }))} />
            <input placeholder="Nombre" value={nuevo.persona} onChange={e => setNuevo(n => ({ ...n, persona: e.target.value }))} />
            <input placeholder="Rol" value={nuevo.rol} onChange={e => setNuevo(n => ({ ...n, rol: e.target.value }))} />
            <input placeholder="Correo" type="email" value={nuevo.email} onChange={e => setNuevo(n => ({ ...n, email: e.target.value }))} />
            <input placeholder="Teléfono" type="tel" value={nuevo.telefono} onChange={e => setNuevo(n => ({ ...n, telefono: e.target.value }))} />
          </div>
          <div style={{ display: 'flex', gap: 6, marginTop: 8 }}>
            <Btn sm primary onClick={addNuevo}>Añadir y marcar</Btn>
            <Btn sm ghost onClick={() => setShowForm(false)}>Cancelar</Btn>
          </div>
        </div>
      )}
    </div>
  );
}

// Lightbox de fotos de un punto, con navegación ←/→ y Escape cuando hay varias — equivalente
// a verAdj() del prototipo.
function LightboxFotosSeg({ fotos, indice, onIndice, onClose }) {
  useEffect(() => {
    function onKeyDown(e) {
      if (e.key === 'Escape') onClose();
      else if (e.key === 'ArrowRight' && fotos.length > 1) onIndice(i => (i + 1) % fotos.length);
      else if (e.key === 'ArrowLeft' && fotos.length > 1) onIndice(i => (i - 1 + fotos.length) % fotos.length);
    }
    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, [fotos.length, onIndice, onClose]);

  const foto = fotos[indice];
  return (
    <div onClick={onClose} style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.85)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 2000, padding: 30, cursor: 'zoom-out' }}>
      <img src={foto.url || foto.data} onClick={e => e.stopPropagation()} style={{ maxWidth: '100%', maxHeight: '100%', objectFit: 'contain', borderRadius: 6 }} />
      {fotos.length > 1 && (
        <>
          <button onClick={e => { e.stopPropagation(); onIndice((indice - 1 + fotos.length) % fotos.length); }}
            style={{ position: 'absolute', left: 20, top: '50%', transform: 'translateY(-50%)', background: 'rgba(255,255,255,0.15)', border: 'none', color: '#fff', fontSize: 22, width: 40, height: 40, borderRadius: '50%', cursor: 'pointer' }}>‹</button>
          <button onClick={e => { e.stopPropagation(); onIndice((indice + 1) % fotos.length); }}
            style={{ position: 'absolute', right: 20, top: '50%', transform: 'translateY(-50%)', background: 'rgba(255,255,255,0.15)', border: 'none', color: '#fff', fontSize: 22, width: 40, height: 40, borderRadius: '50%', cursor: 'pointer' }}>›</button>
          <div style={{ position: 'absolute', bottom: 20, color: '#fff', fontSize: 12 }}>{indice + 1} / {fotos.length}</div>
        </>
      )}
      <button onClick={e => { e.stopPropagation(); onClose(); }} style={{ position: 'absolute', top: 20, right: 24, background: 'rgba(255,255,255,0.15)', border: 'none', color: '#fff', fontSize: 24, width: 40, height: 40, borderRadius: '50%', cursor: 'pointer', lineHeight: 1 }}>×</button>
    </div>
  );
}

function PuntoSegModal({ obra, onSave, punto, reunionContextId, onClose, onEliminar }) {
  const tematicas = tematicasSegDeFase(obra, punto.fase);
  const [f, setF] = useState(punto);
  const [confirmDel, setConfirmDel] = useState(false);
  const [nuevoComentario, setNuevoComentario] = useState('');
  const [preview, setPreview] = useState(null);
  const [arrastrando, setArrastrando] = useState(false);
  const upd = (k, v) => setF(prev => ({ ...prev, [k]: v }));
  const limiteEspecial = ['n/p', 'ASAP'].includes(f.fechaLimite) ? f.fechaLimite : '';

  function adjuntarFoto() { pickFiles('image/*', foto => upd('fotos', [...(f.fotos || []), foto]), obra.id); }
  function quitarFoto(i) { upd('fotos', f.fotos.filter((_, idx) => idx !== i)); }
  // Los comentarios se guardan al instante (no esperan al botón "Guardar" del formulario),
  // igual que en ModuloApuntes — por eso leen y escriben `punto.comentarios` (prop viva),
  // no `f.comentarios` (borrador local que no se refresca con los cambios de otra persona).
  function addComentario() {
    if (!nuevoComentario.trim()) return;
    addComentarioSeg(obra, onSave, punto.id, nuevoComentario);
    setNuevoComentario('');
  }

  function guardar() {
    const cambios = [];
    if (f.titulo !== punto.titulo) cambios.push('título');
    if (f.texto !== punto.texto) cambios.push('texto');
    if (f.responsable !== punto.responsable) cambios.push('responsable');
    if (f.fechaLimite !== punto.fechaLimite) cambios.push('fecha límite');
    let historial = f.historial || [];
    if (f.estado !== punto.estado) {
      historial = [...historial, historialSeg({ reunionId: reunionContextId, tipo: 'estado', de: punto.estado, a: f.estado, texto: 'Cambio manual' })];
    }
    if (cambios.length) {
      historial = [...historial, historialSeg({ reunionId: reunionContextId, tipo: 'edicion', texto: 'Editado: ' + cambios.join(', ') })];
    }
    const actualizado = {
      ...f,
      // `comentarios` se añaden/borran al instante sobre la prop viva (ver addComentario),
      // no sobre `f` — si no se fija aquí, "Guardar" pisaría con el array congelado de
      // cuando se abrió el modal y se perdería cualquier anotación añadida mientras tanto.
      comentarios: punto.comentarios,
      estadoManual: f.estado !== punto.estado ? true : f.estadoManual,
      fechaResolucion: f.estado === 'cerrado' ? (f.fechaResolucion || today()) : (punto.estado === 'cerrado' ? '' : f.fechaResolucion),
      historial,
    };
    guardarPuntoSeg(obra, onSave, actualizado);
    onClose();
  }

  return (
    <Modal title={nuevoNumSeguimiento(punto.num)} onClose={onClose} wide
      footer={<>
        <Btn danger onClick={() => setConfirmDel(true)}>Eliminar</Btn>
        <div style={{ display: 'flex', gap: 8 }}><Btn ghost onClick={onClose}>Cancelar</Btn><Btn primary onClick={guardar}>Guardar</Btn></div>
      </>}>
      <Field label="Título (opcional)"><input value={f.titulo || ''} onChange={e => upd('titulo', e.target.value)} placeholder={tituloPuntoSeg(f)} /></Field>
      <div style={{ marginTop: 10 }}>
        <Field label="Motivo">
          <TA value={f.texto} onChange={e => upd('texto', e.target.value)} style={{ minHeight: 70 }}
            onPaste={e => pegarFotosPortapapeles(e, obra.id, foto => upd('fotos', [...(f.fotos || []), foto]))} />
        </Field>
        {detectarPersonalesSeg(f.texto).length > 0 && (
          <div style={{ background: '#FEF3DB', color: '#7C4A00', borderRadius: 7, padding: '6px 9px', fontSize: 11.5, marginTop: 6 }}>
            Posibles datos personales ({detectarPersonalesSeg(f.texto).join(', ')}). Anonimízalos antes de guardar si puedes evitarlos.
          </div>
        )}
      </div>
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12, marginTop: 10 }}>
        <Field label="Responsable"><input value={f.responsable} onChange={e => upd('responsable', e.target.value)} /></Field>
        <Field label="Temática">
          <input value={f.tematica} onChange={e => upd('tematica', e.target.value)} list="tematicasSegList2" />
          <datalist id="tematicasSegList2">{tematicas.map(t => <option key={t} value={t} />)}</datalist>
        </Field>
        <Field label="Estado">
          <select value={f.estado} onChange={e => upd('estado', e.target.value)}>
            {Object.entries(ESTADOS_SEG_INFO).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
          </select>
        </Field>
        {/* Editable aparte de "Fecha límite": sobre todo útil tras importar un Excel, donde la
            fecha de alta viene de una celda histórica (o de un valor por defecto si faltaba). */}
        <Field label="Fecha de alta">
          <input type="date" value={ISO_DATE_RX.test(f.fechaAlta || '') ? f.fechaAlta : ''} onChange={e => upd('fechaAlta', e.target.value)} />
        </Field>
        <Field label="Fecha límite">
          <input type="date" value={ISO_DATE_RX.test(f.fechaLimite || '') ? f.fechaLimite : ''} onChange={e => upd('fechaLimite', e.target.value)} disabled={!!limiteEspecial} />
          <div style={{ display: 'flex', gap: 4, marginTop: 4 }}>
            {['n/p', 'ASAP'].map(v => (
              <button key={v} onClick={() => upd('fechaLimite', limiteEspecial === v ? '' : v)} style={{ fontSize: 11, padding: '2px 8px', borderRadius: 20, border: `1px solid ${limiteEspecial === v ? '#16160F' : '#E0DFD9'}`, background: limiteEspecial === v ? '#16160F' : 'transparent', color: limiteEspecial === v ? '#fff' : '#6B6B66', cursor: 'pointer' }}>{v}</button>
            ))}
          </div>
        </Field>
        {f.estado === 'cerrado' && (
          <Field label="Fecha resolución"><input type="date" value={f.fechaResolucion || ''} onChange={e => upd('fechaResolucion', e.target.value)} /></Field>
        )}
      </div>

      <div style={{ marginTop: 14 }}>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', fontWeight: 600, marginBottom: 6 }}>Fotos</label>
        <div onDragOver={e => { e.preventDefault(); setArrastrando(true); }} onDragLeave={() => setArrastrando(false)}
          onDrop={e => { e.preventDefault(); setArrastrando(false); [...(e.dataTransfer?.files || [])].forEach(file => procesarImagenComoFoto(file, obra.id, foto => upd('fotos', [...(f.fotos || []), foto]))); }}
          style={{ display: 'flex', gap: 8, flexWrap: 'wrap', border: arrastrando ? '1px dashed #16160F' : '1px dashed transparent', borderRadius: 8, padding: arrastrando ? 6 : 0 }}>
          {(f.fotos || []).map((foto, i) => (
            <div key={foto.id || i} style={{ position: 'relative', width: 72, height: 54, borderRadius: 7, overflow: 'hidden', border: '1px solid #E0DFD9' }}>
              <img src={foto.url || foto.data} onClick={() => setPreview(i)} style={{ width: '100%', height: '100%', objectFit: 'cover', cursor: 'zoom-in' }} />
              <button onClick={() => quitarFoto(i)} style={{ position: 'absolute', top: 1, right: 1, background: 'rgba(0,0,0,.65)', color: '#fff', border: 'none', borderRadius: '50%', width: 18, height: 18, fontSize: 11, cursor: 'pointer' }}>×</button>
            </div>
          ))}
          <button onClick={adjuntarFoto} style={{ width: 72, height: 54, borderRadius: 7, border: '1px dashed #C5C4BE', background: '#FAFAF8', cursor: 'pointer', color: '#6B6B66', fontSize: 11 }}>+ Foto</button>
        </div>
        <div style={{ fontSize: 10.5, color: '#C5C4BE', marginTop: 4 }}>Arrastra una imagen aquí o pégala con Ctrl+V en el motivo</div>
      </div>

      <div style={{ marginTop: 16 }}>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', fontWeight: 600, marginBottom: 6 }}>Seguimiento</label>
        <div style={{ display: 'flex', flexDirection: 'column', gap: 4, maxHeight: 180, overflowY: 'auto', marginBottom: 8 }}>
          {(punto.comentarios || []).length === 0 && <div style={{ fontSize: 11.5, color: '#C5C4BE', fontStyle: 'italic' }}>Sin anotaciones todavía</div>}
          {(punto.comentarios || []).slice().reverse().map(c => (
            <div key={c.id} style={{ display: 'flex', alignItems: 'flex-start', gap: 6, fontSize: 12, borderBottom: '1px dashed #ECEAE4', padding: '4px 0' }}>
              <span style={{ flex: 1 }}><b>{fmtShort(c.creadaEn)}</b> — {c.texto}</span>
              <button onClick={() => delComentarioSeg(obra, onSave, punto.id, c.id)} style={{ background: 'none', border: 'none', color: '#C4C3BE', cursor: 'pointer', fontSize: 13 }}>×</button>
            </div>
          ))}
        </div>
        <div style={{ display: 'flex', gap: 6 }}>
          <input value={nuevoComentario} onChange={e => setNuevoComentario(e.target.value)} placeholder="Añadir anotación de seguimiento..."
            onKeyDown={e => { if (e.key === 'Enter') { e.preventDefault(); addComentario(); } }} />
          <Btn sm onClick={addComentario}>Añadir</Btn>
        </div>
      </div>

      <div style={{ marginTop: 16 }}>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', fontWeight: 600, marginBottom: 6 }}>Trazabilidad</label>
        <div style={{ fontSize: 11.5, color: '#9B9B97', marginBottom: 6 }}>
          Creado el {fmtDate(f.fechaAlta)}{f.reunionOrigen ? '' : ' · sin reunión asociada'}.
          {f.cerradoPor?.puntoId && (() => {
            const n = (obra.seguimientoPuntos || []).find(x => x.id === f.cerradoPor.puntoId);
            return n ? ` Cerrado por relación con ${nuevoNumSeguimiento(n.num)}.` : '';
          })()}
          {(f.relacionados || []).length > 0 && ` Esta nota actualizó: ${f.relacionados.map(id => { const n = (obra.seguimientoPuntos || []).find(x => x.id === id); return n ? nuevoNumSeguimiento(n.num) : null; }).filter(Boolean).join(', ')}.`}
        </div>
        <div style={{ display: 'flex', flexDirection: 'column', gap: 4, maxHeight: 160, overflowY: 'auto' }}>
          {(f.historial || []).slice().reverse().map(h => (
            <div key={h.id} style={{ fontSize: 11.5, color: '#6B6B66', borderBottom: '1px dashed #ECEAE4', padding: '4px 0' }}>
              <b>{fmtDate(h.fecha)}</b> — {h.tipo === 'alta' ? 'Alta' : h.tipo === 'cierre' ? 'Cierre' : h.tipo === 'estado' ? `Cambio de estado${h.de ? ' de ' + (ESTADOS_SEG_INFO[h.de]?.label || h.de) : ''} a ${ESTADOS_SEG_INFO[h.a]?.label || h.a}` : 'Edición'}
              {h.texto ? `: ${h.texto}` : ''}
            </div>
          ))}
        </div>
      </div>

      {preview !== null && (f.fotos || [])[preview] && (
        <LightboxFotosSeg fotos={f.fotos} indice={preview} onIndice={setPreview} onClose={() => setPreview(null)} />
      )}

      {confirmDel && (
        <ConfirmMini titulo="Eliminar punto" texto={`Vas a eliminar ${nuevoNumSeguimiento(punto.num)}. Esta acción no se puede deshacer.`} onSi={onEliminar} onNo={() => setConfirmDel(false)} />
      )}
    </Modal>
  );
}

// Ajustes del módulo de Seguimiento de esta obra: fase actual, temáticas por fase y
// directorio de intervinientes reutilizable — equivalente al modalObra() del prototipo
// pero acotado a este módulo, sin tocar el formulario general de datos de la obra.
function ModalAjustesSeg({ obra, onSave, onClose }) {
  const isMobile = useIsMobile();
  const [fase, setFase] = useState(obra.seguimientoFase || 'obra');
  const [tPorFase, setTPorFase] = useState(() => tematicasSegPorFase(obra));
  const [directorio, setDirectorio] = useState(() => obra.seguimientoDirectorio || []);

  const updDir = (i, campo, v) => setDirectorio(d => d.map((x, idx) => idx === i ? { ...x, [campo]: v } : x));
  const addDir = () => setDirectorio(d => [...d, { id: uid(), empresa: '', rol: '', persona: '', email: '', telefono: '' }]);
  const delDir = i => setDirectorio(d => d.filter((_, idx) => idx !== i));

  function guardar() {
    onSave({
      ...obra, seguimientoFase: fase, seguimientoTematicasPorFase: tPorFase,
      seguimientoDirectorio: directorio.filter(d => d.empresa.trim() || d.persona.trim()),
    });
    onClose();
  }

  return (
    <Modal title="Ajustes de seguimiento" onClose={onClose} wide
      footer={<><div /><Btn primary onClick={guardar}>Guardar</Btn></>}>
      <Field label="Fase actual de la obra">
        <select value={fase} onChange={e => setFase(e.target.value)}>
          {Object.entries(FASES_SEG).map(([k, v]) => <option key={k} value={k}>{v}</option>)}
        </select>
      </Field>

      <div style={{ marginTop: 14 }}>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', fontWeight: 600, marginBottom: 6 }}>Temáticas por fase (una por línea)</label>
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(180px,1fr))', gap: 10 }}>
          {Object.entries(FASES_SEG).map(([k, v]) => (
            <Field key={k} label={v}>
              <TA value={(tPorFase[k] || []).join('\n')}
                onChange={e => setTPorFase(t => ({ ...t, [k]: e.target.value.split('\n').map(s => s.trim()).filter(Boolean) }))}
                style={{ minHeight: 90 }} />
            </Field>
          ))}
        </div>
      </div>

      <div style={{ marginTop: 16 }}>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', fontWeight: 600, marginBottom: 6 }}>Directorio de intervinientes</label>
        <div style={{ background: '#FEF3DB', color: '#7C4A00', borderRadius: 8, padding: '8px 10px', fontSize: 11.5, marginBottom: 8 }}>
          Persona y correo son datos personales. Inclúyelos solo si el acta los necesita.
        </div>
        <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
          {directorio.map((d, i) => (
            <div key={d.id} style={{ display: 'grid', gridTemplateColumns: isMobile ? '1fr 1fr' : '1fr 1fr 1fr 1.3fr 1fr auto', gap: 6 }}>
              <input placeholder="Empresa" value={d.empresa} onChange={e => updDir(i, 'empresa', e.target.value)} />
              <input placeholder="Rol" value={d.rol} onChange={e => updDir(i, 'rol', e.target.value)} />
              <input placeholder="Persona" value={d.persona} onChange={e => updDir(i, 'persona', e.target.value)} />
              <input placeholder="Correo" type="email" value={d.email} onChange={e => updDir(i, 'email', e.target.value)} />
              <input placeholder="Teléfono" type="tel" value={d.telefono} onChange={e => updDir(i, 'telefono', e.target.value)} />
              <Btn sm danger onClick={() => delDir(i)}>Quitar</Btn>
            </div>
          ))}
        </div>
        <div style={{ marginTop: 8 }}><Btn sm onClick={addDir}>+ Añadir interviniente</Btn></div>
      </div>
    </Modal>
  );
}

// Confirmación previa a volcar en el registro los puntos leídos de un Excel manual — nunca se
// aplican directamente al leer el archivo, para poder revisar antes cuántos y cuáles son.
function ModalImportarSeg({ filas, nombre, obra, onCancelar, onConfirmar }) {
  const abiertos = filas.filter(f => f.estado !== 'cerrado').length;
  const cerrados = filas.length - abiertos;
  // Aviso de colisión de num: el "Num" del Excel se usa tal cual (puntosDesdeImportSeg), así
  // que si la obra ya tiene puntos creados antes de importar su histórico, es habitual que
  // ambas numeraciones empiecen por 1 y choquen de forma sistemática (no es una carrera rara).
  // No se pierde ningún dato (num no es la PK), pero se avisa para que no sorprenda un P-xxx
  // repetido en el registro — mismo criterio que el aviso ya existente para los num de tema
  // repetidos en Acta VO (ver numRepetido en FilaPuntoSeg).
  const numsExistentes = new Set((obra?.seguimientoPuntos || []).map(p => p.num));
  const colisiones = filas.filter(f => Number.isFinite(f.numExcel) && f.numExcel > 0 && numsExistentes.has(f.numExcel)).length;
  return (
    <Modal title="Importar Excel de seguimiento" onClose={onCancelar} wide
      footer={<><Btn ghost onClick={onCancelar}>Cancelar</Btn><Btn primary onClick={onConfirmar}>Importar {filas.length} puntos</Btn></>}>
      <div style={{ fontSize: 13, color: '#52524E', marginBottom: 10, lineHeight: 1.5 }}>
        <b>{nombre}</b> — se han reconocido <b>{filas.length}</b> puntos ({abiertos} abiertos, {cerrados} cerrados).
        Se añadirán al registro actual de esta obra; no se borra ni modifica nada existente.
      </div>
      {colisiones > 0 && (
        <div style={{ display: 'flex', gap: 8, alignItems: 'flex-start', background: '#FEF3DB', border: '1px solid #F5DFA8', borderRadius: 8, padding: '8px 10px', marginBottom: 10, fontSize: 12.5, color: '#7C4A00' }}>
          <Icon name="warning" size={13} style={{ flexShrink: 0, marginTop: 1 }} />
          <span><b>{colisiones}</b> punto{colisiones !== 1 ? 's' : ''} del Excel trae{colisiones !== 1 ? 'n' : ''} un "Num" que ya existe en el registro de esta obra.
          Se importarán igual (no se pierde ningún dato), pero el P-xxx se verá repetido hasta que se corrija a mano.</span>
        </div>
      )}
      <div style={{ maxHeight: 320, overflowY: 'auto', border: '1px solid #E8E7E1', borderRadius: 8 }}>
        {filas.map((f, i) => {
          const choca = Number.isFinite(f.numExcel) && f.numExcel > 0 && numsExistentes.has(f.numExcel);
          return (
            <div key={i} style={{ padding: '7px 10px', borderTop: i ? '1px solid #F0EFEA' : 'none', display: 'flex', gap: 8, alignItems: 'baseline' }}>
              {f.numExcel ? <span title={choca ? `Num ${f.numExcel} ya existe en el registro` : undefined} style={{ fontSize: 11, fontWeight: 700, color: choca ? '#C47610' : '#9B9B97', flexShrink: 0, width: 30 }}>{nuevoNumSeguimiento(f.numExcel)}</span> : null}
              <Pill label={ESTADOS_SEG_INFO[f.estado]?.label || f.estado} bg={ESTADOS_SEG_INFO[f.estado]?.bg} color={ESTADOS_SEG_INFO[f.estado]?.color} />
              <span style={{ flex: 1, minWidth: 0, fontSize: 12.5, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{f.titulo || f.texto}</span>
              <span style={{ fontSize: 11, color: '#9B9B97', flexShrink: 0, maxWidth: 220, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{f.tematica || '—'} · {f.responsable || '—'}</span>
            </div>
          );
        })}
      </div>
    </Modal>
  );
}

// Alta de un punto directo al registro, sin pasar por una reunión — el uso real de Jan es
// mayoritariamente así (ver Excel de Ferrovial: la mayoría de puntos recientes se añaden
// sin estructura de acta formal).
function NuevoPuntoModal({ obra, onSave, onClose }) {
  const tematicas = tematicasSegDeFase(obra);
  const [titulo, setTitulo] = useState('');
  const [texto, setTexto] = useState('');
  const [responsable, setResponsable] = useState('');
  const [tematica, setTematica] = useState(tematicas[0] || '');
  const [fechaAlta, setFechaAlta] = useState(today());
  const [fechaLimite, setFechaLimite] = useState(() => { const d = new Date(); d.setDate(d.getDate() + 7); return d.toISOString().slice(0, 10); });
  const [limiteEspecial, setLimiteEspecial] = useState('');
  const [estadoDraft, setEstadoDraft] = useState('curso');
  const [estadoManualDraft, setEstadoManualDraft] = useState(false);

  function onCambioTexto(v) {
    setTexto(v);
    if (!estadoManualDraft) setEstadoDraft(v.trim() ? clasificarEstadoSeguimiento(v) : 'curso');
  }

  function crear() {
    const t = texto.trim();
    if (!t) return;
    const num = obra.seguimientoNextNum || 1;
    const estado = estadoManualDraft ? estadoDraft : clasificarEstadoSeguimiento(t);
    const punto = {
      id: uid(), num, titulo: titulo.trim(),
      texto: t, tematica: tematica.trim(), responsable: responsable.trim(), fase: obra.seguimientoFase || 'obra',
      fechaAlta, fechaLimite: limiteEspecial || fechaLimite,
      fechaResolucion: estado === 'cerrado' ? fechaAlta : '',
      estado, estadoManual: estadoManualDraft, reunionOrigen: null, numActa: null,
      historial: [historialSeg({ reunionId: null, tipo: 'alta', a: estado })],
      relacionados: [], cerradoPor: null, fotos: [], comentarios: [],
    };
    guardarPuntoSeg(obra, onSave, punto, { seguimientoNextNum: num + 1 });
    onClose();
  }

  return (
    <Modal title="Nuevo punto" onClose={onClose} wide
      footer={<><div /><Btn primary onClick={crear} disabled={!texto.trim()}>Crear</Btn></>}>
      <Field label="Título (opcional)"><input value={titulo} onChange={e => setTitulo(e.target.value)} /></Field>
      <div style={{ marginTop: 10 }}><Field label="Motivo"><TA value={texto} onChange={e => onCambioTexto(e.target.value)} style={{ minHeight: 70 }} autoFocus /></Field></div>
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12, marginTop: 10 }}>
        <Field label="Responsable">
          <input value={responsable} onChange={e => setResponsable(e.target.value)} />
        </Field>
        <Field label="Temática">
          <input value={tematica} onChange={e => setTematica(e.target.value)} list="tematicasSegListNuevo" />
          <datalist id="tematicasSegListNuevo">{tematicas.map(t => <option key={t} value={t} />)}</datalist>
        </Field>
        <Field label="Fecha de alta"><input type="date" value={fechaAlta} onChange={e => setFechaAlta(e.target.value)} /></Field>
        <Field label="Fecha límite">
          <input type="date" value={ISO_DATE_RX.test(fechaLimite) ? fechaLimite : ''} onChange={e => setFechaLimite(e.target.value)} disabled={!!limiteEspecial} />
          <div style={{ display: 'flex', gap: 4, marginTop: 4 }}>
            {['n/p', 'ASAP'].map(v => (
              <button key={v} onClick={() => setLimiteEspecial(x => x === v ? '' : v)} style={{ fontSize: 11, padding: '2px 8px', borderRadius: 20, border: `1px solid ${limiteEspecial === v ? '#16160F' : '#E0DFD9'}`, background: limiteEspecial === v ? '#16160F' : 'transparent', color: limiteEspecial === v ? '#fff' : '#6B6B66', cursor: 'pointer' }}>{v}</button>
            ))}
          </div>
        </Field>
      </div>
      <div style={{ marginTop: 14 }}>
        <div style={{ fontSize: 11, color: '#6B6B66', fontWeight: 600, marginBottom: 3 }}>Estado</div>
        <div style={{ display: 'flex', gap: 4 }}>
          {Object.entries(ESTADOS_SEG_INFO).map(([k, v]) => (
            <button key={k} onClick={() => { setEstadoDraft(k); setEstadoManualDraft(true); }}
              style={{ fontSize: 11, padding: '5px 9px', borderRadius: 7, border: `1px solid ${estadoDraft === k ? v.color : '#E0DFD9'}`, background: estadoDraft === k ? v.bg : 'transparent', color: estadoDraft === k ? v.color : '#6B6B66', fontWeight: estadoDraft === k ? 600 : 400, cursor: 'pointer' }}>
              {v.label}
            </button>
          ))}
        </div>
      </div>
    </Modal>
  );
}

function VistaReunionSeg({ obra, onSave, reunion, onVolver }) {
  const isMobile = useIsMobile();
  const puntos = obra.seguimientoPuntos || [];

  const [titulo, setTitulo] = useState('');
  const [texto, setTexto] = useState('');
  const [responsable, setResponsable] = useState('');
  const [fechaLimite, setFechaLimite] = useState(() => { const d = new Date(reunion.fecha); d.setDate(d.getDate() + 7); return d.toISOString().slice(0, 10); });
  const [limiteEspecial, setLimiteEspecial] = useState('');
  const [estadoDraft, setEstadoDraft] = useState('curso');
  const [estadoManualDraft, setEstadoManualDraft] = useState(false);
  const [fotosDraft, setFotosDraft] = useState([]);
  const [sugerencias, setSugerencias] = useState([]);
  const [filtroPendTematica, setFiltroPendTematica] = useState(true);
  const [puntoActivoId, setPuntoActivoId] = useState(null);
  const [mostrarRepaso, setMostrarRepaso] = useState(false);
  const [incluirAnexo, setIncluirAnexo] = useState(false);
  const [generandoPdf, setGenerandoPdf] = useState(false);
  const [mostrarDatos, setMostrarDatos] = useState(false);

  const propios = puntos.filter(p => p.reunionOrigen === reunion.id).sort((a, b) => (a.numActa || 0) - (b.numActa || 0));
  const tratados = puntos.filter(p => p.reunionOrigen !== reunion.id && (p.historial || []).some(h => h.reunionId === reunion.id));
  const pendientes = puntos.filter(p => p.estado !== 'cerrado' && p.reunionOrigen !== reunion.id && (!filtroPendTematica || p.tematica === reunion.tematica))
    .sort((a, b) => (a.fechaAlta || '').localeCompare(b.fechaAlta || ''));
  const responsablesSugeridos = [...new Set(puntos.map(p => p.responsable).filter(Boolean))];
  const puntoActivo = puntos.find(p => p.id === puntoActivoId) || null;

  // Atajos de teclado: Alt+1/2/3 fija el estado de la nota en curso, Alt+N enfoca la
  // textarea — mismo propósito que el prototipo (ahí: Alt+1/2/3 + Alt+N).
  useEffect(() => {
    if (reunion.estado === 'finalizada') return;
    function onKeyDown(e) {
      if (!e.altKey || e.ctrlKey || e.metaKey) return;
      const mapa = { Digit1: 'curso', Digit2: 'decidido', Digit3: 'cerrado' };
      if (mapa[e.code]) { e.preventDefault(); setEstadoDraft(mapa[e.code]); setEstadoManualDraft(true); }
      else if (e.code === 'KeyN') { e.preventDefault(); document.getElementById('notaSegTexto')?.focus(); }
    }
    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, [reunion.estado]);

  function onCambioTexto(v) {
    setTexto(v);
    if (!estadoManualDraft) setEstadoDraft(v.trim() ? clasificarEstadoSeguimiento(v) : 'curso');
  }

  function guardarNota() {
    const t = texto.trim();
    if (!t) return;
    const num = obra.seguimientoNextNum || 1;
    const estado = estadoManualDraft ? estadoDraft : clasificarEstadoSeguimiento(t);
    const punto = {
      id: uid(), num, titulo: titulo.trim(), // id real (único) separado del "P-xxx" visible — ver nota en migrarSeguimientoGlobalAntiguo
      texto: t, tematica: reunion.tematica, responsable: responsable.trim(), fase: reunion.fase || obra.seguimientoFase || 'obra',
      fechaAlta: reunion.fecha, fechaLimite: limiteEspecial || fechaLimite,
      fechaResolucion: estado === 'cerrado' ? reunion.fecha : '',
      estado, estadoManual: estadoManualDraft, reunionOrigen: reunion.id, numActa: propios.length + 1,
      historial: [historialSeg({ reunionId: reunion.id, tipo: 'alta', a: estado })],
      relacionados: [], cerradoPor: null, fotos: fotosDraft, comentarios: [],
    };
    guardarPuntoSeg(obra, onSave, punto, { seguimientoNextNum: num + 1 });
    const candidatos = puntos.filter(x => x.estado !== 'cerrado' && x.reunionOrigen !== reunion.id);
    setSugerencias(prev => [...sugerirRelacionadosSeg(t, candidatos), ...prev]);
    setTitulo(''); setTexto(''); setResponsable(''); setFotosDraft([]); setEstadoDraft('curso'); setEstadoManualDraft(false); setLimiteEspecial('');
    const d = new Date(reunion.fecha); d.setDate(d.getDate() + 7); setFechaLimite(d.toISOString().slice(0, 10));
  }

  function aceptarSugerencia(s) {
    const t = puntos.find(p => p.id === s.puntoId);
    if (!t) { setSugerencias(sg => sg.filter(x => x.id !== s.id)); return; }
    const actualizado = s.propuesta === 'cerrado'
      ? { ...t, estado: 'cerrado', fechaResolucion: reunion.fecha, historial: [...(t.historial || []), historialSeg({ reunionId: reunion.id, tipo: 'cierre', de: t.estado, a: 'cerrado', texto: 'Relacionado automáticamente por similitud de texto' })] }
      : { ...t, estado: 'decidido', historial: [...(t.historial || []), historialSeg({ reunionId: reunion.id, tipo: 'estado', de: t.estado, a: 'decidido', texto: 'Relacionado automáticamente por similitud de texto' })] };
    guardarPuntoSeg(obra, onSave, actualizado);
    setSugerencias(sg => sg.filter(x => x.id !== s.id));
  }

  function cambiarEstadoPendiente(punto, nuevoEstado) {
    if (punto.estado === nuevoEstado) return;
    guardarPuntoSeg(obra, onSave, {
      ...punto, estado: nuevoEstado, estadoManual: true,
      fechaResolucion: nuevoEstado === 'cerrado' ? reunion.fecha : (punto.estado === 'cerrado' ? '' : punto.fechaResolucion),
      historial: [...(punto.historial || []), historialSeg({ reunionId: reunion.id, tipo: 'estado', de: punto.estado, a: nuevoEstado, texto: 'Cambio manual durante la reunión' })],
    });
  }

  function anexoPuntosSeg(conAnexo) {
    return conAnexo
      ? puntos.filter(p => p.estado !== 'cerrado' && p.tematica === reunion.tematica && !propios.includes(p) && !tratados.includes(p))
      : [];
  }

  // Finaliza y genera el acta en el mismo paso (igual que "Finalizar y generar acta" del
  // prototipo) — si falla el PDF, la reunión igualmente queda finalizada, nada se pierde.
  async function finalizar(conAnexo) {
    guardarReunionSeg(obra, onSave, { ...reunion, estado: 'finalizada' });
    setMostrarRepaso(false);
    setGenerandoPdf(true);
    try { await generarActaSeguimiento(obra, reunion, [...propios, ...tratados], anexoPuntosSeg(conAnexo)); }
    catch (e) { console.error('Error generando PDF de seguimiento:', e); alert('La reunión se ha finalizado, pero no se ha podido generar el PDF. Puedes generarlo con el botón «Generar PDF».'); }
    setGenerandoPdf(false);
  }

  async function generarPdf() {
    setGenerandoPdf(true);
    try { await generarActaSeguimiento(obra, reunion, [...propios, ...tratados], anexoPuntosSeg(incluirAnexo)); }
    catch (e) { console.error('Error generando PDF de seguimiento:', e); alert('No se ha podido generar el PDF.'); }
    setGenerandoPdf(false);
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
      <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
        <button onClick={onVolver} style={{ background: 'none', border: 'none', color: '#6B6B66', fontSize: 13, cursor: 'pointer', padding: 0 }}>← Volver</button>
        <div style={{ flex: 1, fontSize: 15, fontWeight: 600 }}>{reunion.titulo || reunion.tematica}</div>
        {reunion.estado === 'finalizada' && <Pill label="Finalizada" bg="#E8F5E0" color="#2D5E10" />}
        <label style={{ fontSize: 11.5, color: '#6B6B66', display: 'flex', alignItems: 'center', gap: 5, cursor: 'pointer' }}>
          <input type="checkbox" checked={incluirAnexo} onChange={e => setIncluirAnexo(e.target.checked)} /> Incluir anexo de pendientes anteriores
        </label>
        <Btn sm onClick={() => setMostrarDatos(true)}>Datos de la reunión</Btn>
        <Btn sm onClick={generarPdf} disabled={generandoPdf}>{generandoPdf ? 'Generando…' : 'Generar PDF'}</Btn>
        {reunion.estado !== 'finalizada' && <Btn sm primary onClick={() => setMostrarRepaso(true)}>Finalizar reunión</Btn>}
      </div>
      <div style={{ fontSize: 12, color: '#9B9B97', display: 'flex', gap: 10, flexWrap: 'wrap' }}>
        <span>{fmtDate(reunion.fecha)}</span><span>{reunion.tematica}</span>
        <span>{reunion.modalidad === 'video' ? 'Videollamada' : (reunion.lugar || 'Presencial')}</span>
        <span>{reunion.asistentes.length} asistente{reunion.asistentes.length !== 1 ? 's' : ''}</span>
      </div>

      {reunion.estado !== 'finalizada' && (
        <div style={{ background: '#fff', border: '2px solid #16160F', borderRadius: 12, padding: 14 }}>
          <input value={titulo} onChange={e => setTitulo(e.target.value)} placeholder="Título (opcional)"
            style={{ border: 'none', borderBottom: '1px solid #ECEAE4', borderRadius: 0, padding: '2px 0 6px', marginBottom: 6, fontSize: 13, fontWeight: 600 }} />
          <TA id="notaSegTexto" value={texto} onChange={e => onCambioTexto(e.target.value)} placeholder="Escribe el tema tratado..." style={{ minHeight: 60 }}
            onKeyDown={e => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); guardarNota(); } }}
            onPaste={e => pegarFotosPortapapeles(e, obra.id, foto => setFotosDraft(fs => [...fs, foto]))} />
          {detectarPersonalesSeg(texto).length > 0 && (
            <div style={{ background: '#FEF3DB', color: '#7C4A00', borderRadius: 7, padding: '6px 9px', fontSize: 11.5, marginTop: 6 }}>
              Posibles datos personales ({detectarPersonalesSeg(texto).join(', ')}). Anonimízalos antes de guardar si puedes evitarlos.
            </div>
          )}
          {fotosDraft.length > 0 && (
            <div style={{ display: 'flex', gap: 6, marginTop: 8, flexWrap: 'wrap' }}>
              {fotosDraft.map((f, i) => (
                <div key={i} style={{ position: 'relative', width: 54, height: 40, borderRadius: 6, overflow: 'hidden', border: '1px solid #E0DFD9' }}>
                  <img src={f.url || f.data} style={{ width: '100%', height: '100%', objectFit: 'cover' }} />
                  <button onClick={() => setFotosDraft(fs => fs.filter((_, idx) => idx !== i))} style={{ position: 'absolute', top: 0, right: 0, background: 'rgba(0,0,0,.6)', color: '#fff', border: 'none', width: 16, height: 16, fontSize: 10, cursor: 'pointer' }}>×</button>
                </div>
              ))}
            </div>
          )}
          <div style={{ display: 'flex', gap: 8, alignItems: 'flex-end', marginTop: 10, flexWrap: 'wrap' }}>
            <div style={{ flex: '1 1 160px' }}>
              <Field label="Responsable"><input value={responsable} onChange={e => setResponsable(e.target.value)} list="respSegList" /></Field>
              <datalist id="respSegList">{responsablesSugeridos.map(r => <option key={r} value={r} />)}</datalist>
            </div>
            <div style={{ flex: '0 1 140px' }}>
              <Field label="Fecha límite"><input type="date" value={fechaLimite} onChange={e => setFechaLimite(e.target.value)} disabled={!!limiteEspecial} /></Field>
              <div style={{ display: 'flex', gap: 4, marginTop: 4 }}>
                {['n/p', 'ASAP'].map(v => (
                  <button key={v} onClick={() => setLimiteEspecial(x => x === v ? '' : v)} style={{ fontSize: 11, padding: '2px 8px', borderRadius: 20, border: `1px solid ${limiteEspecial === v ? '#16160F' : '#E0DFD9'}`, background: limiteEspecial === v ? '#16160F' : 'transparent', color: limiteEspecial === v ? '#fff' : '#6B6B66', cursor: 'pointer' }}>{v}</button>
                ))}
              </div>
            </div>
            <div>
              <div style={{ fontSize: 11, color: '#6B6B66', fontWeight: 600, marginBottom: 3 }}>Estado</div>
              <div style={{ display: 'flex', gap: 4 }}>
                {Object.entries(ESTADOS_SEG_INFO).map(([k, v]) => (
                  <button key={k} onClick={() => { setEstadoDraft(k); setEstadoManualDraft(true); }}
                    style={{ fontSize: 11, padding: '5px 9px', borderRadius: 7, border: `1px solid ${estadoDraft === k ? v.color : '#E0DFD9'}`, background: estadoDraft === k ? v.bg : 'transparent', color: estadoDraft === k ? v.color : '#6B6B66', fontWeight: estadoDraft === k ? 600 : 400, cursor: 'pointer' }}>
                    {v.label}
                  </button>
                ))}
              </div>
            </div>
            <button onClick={() => pickFiles('image/*', foto => setFotosDraft(fs => [...fs, foto]), obra.id)} title="Adjuntar foto" style={{ width: 34, height: 34, borderRadius: 8, border: '1px solid #E0DFD9', background: '#fff', cursor: 'pointer' }}><Icon name="camera" size={15} /></button>
            <Btn primary onClick={guardarNota}>Guardar</Btn>
          </div>
          <div style={{ fontSize: 10.5, color: '#C5C4BE', marginTop: 6 }}>Intro guarda · Mayús+Intro salto de línea · Alt+1/2/3 fija el estado · Alt+N vuelve a la nota · Ctrl+V pega una captura</div>
        </div>
      )}

      {sugerencias.length > 0 && (
        <div style={{ background: '#F0F3FF', border: '1px solid #D7DEFB', borderRadius: 10, padding: 12 }}>
          <div style={{ fontSize: 12, fontWeight: 600, color: '#3B3B8F', marginBottom: 6 }}>Sugerencias — nada cambia sin tu confirmación</div>
          {sugerencias.map(s => {
            const t = puntos.find(p => p.id === s.puntoId);
            if (!t) return null;
            return (
              <div key={s.id} style={{ fontSize: 12.5, display: 'flex', alignItems: 'center', gap: 8, padding: '5px 0', flexWrap: 'wrap' }}>
                <span style={{ flex: 1 }}>¿La nota nueva {s.propuesta === 'cerrado' ? 'cierra' : 'decide'} <b>{nuevoNumSeguimiento(t.num)}</b>: "{t.texto.slice(0, 70)}{t.texto.length > 70 ? '…' : ''}"?</span>
                <Btn sm primary onClick={() => aceptarSugerencia(s)}>Aceptar</Btn>
                <Btn sm ghost onClick={() => setSugerencias(sg => sg.filter(x => x.id !== s.id))}>Descartar</Btn>
              </div>
            );
          })}
        </div>
      )}

      <div style={{ display: 'grid', gridTemplateColumns: isMobile ? '1fr' : '1.4fr 1fr', gap: 14 }}>
        <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, overflow: 'hidden' }}>
          <div style={{ padding: '10px 16px', borderBottom: '1px solid #E8E7E1', fontSize: 13, fontWeight: 600 }}>
            Temas tratados en esta reunión {(propios.length + tratados.length) > 0 && <span style={{ color: '#9B9B97', fontWeight: 400 }}>({propios.length} nuevos{tratados.length ? `, ${tratados.length} actualizados` : ''})</span>}
          </div>
          {propios.length === 0 && tratados.length === 0 ? (
            <div style={{ padding: '20px 16px', textAlign: 'center', color: '#A5A5A0', fontSize: 13 }}>Escribe la primera nota arriba</div>
          ) : (
            <div>
              {propios.map(p => <FilaPuntoSeg key={p.id} punto={p} onClick={() => setPuntoActivoId(p.id)} />)}
              {tratados.map(p => <FilaPuntoSeg key={p.id} punto={p} onClick={() => setPuntoActivoId(p.id)} />)}
            </div>
          )}
        </div>

        <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, overflow: 'hidden' }}>
          <div style={{ padding: '10px 16px', borderBottom: '1px solid #E8E7E1', display: 'flex', alignItems: 'center', gap: 8 }}>
            <div style={{ fontSize: 13, fontWeight: 600, flex: 1 }}>Pendientes</div>
            <button onClick={() => setFiltroPendTematica(v => !v)} style={{ fontSize: 11, padding: '3px 9px', borderRadius: 20, border: '1px solid #E0DFD9', background: filtroPendTematica ? '#16160F' : 'transparent', color: filtroPendTematica ? '#fff' : '#6B6B66', cursor: 'pointer' }}>
              {filtroPendTematica ? reunion.tematica : 'Todas'}
            </button>
          </div>
          <div style={{ maxHeight: 420, overflowY: 'auto' }}>
            {pendientes.length === 0 ? (
              <div style={{ padding: '20px 16px', textAlign: 'center', color: '#A5A5A0', fontSize: 13 }}>Sin pendientes{filtroPendTematica ? ' de esta temática' : ''}</div>
            ) : pendientes.map(p => (
              <div key={p.id} style={{ padding: '9px 14px', borderTop: '1px solid #F0EFEA', display: 'flex', alignItems: 'flex-start', gap: 8 }}>
                <div onClick={() => setPuntoActivoId(p.id)} style={{ flex: 1, cursor: 'pointer', minWidth: 0 }}>
                  <div style={{ fontSize: 12.5, color: '#16160F' }}>{p.texto}</div>
                  <div style={{ fontSize: 11, color: '#9B9B97', marginTop: 2 }}>{nuevoNumSeguimiento(p.num)} · {p.responsable || '—'} · Límite: {fmtLimiteSeg(p.fechaLimite)}</div>
                </div>
                <select value={p.estado} onChange={e => cambiarEstadoPendiente(p, e.target.value)} style={{ width: 'auto', fontSize: 11, padding: '3px 6px' }}>
                  {Object.entries(ESTADOS_SEG_INFO).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
                </select>
              </div>
            ))}
          </div>
        </div>
      </div>

      {puntoActivo && (
        <PuntoSegModal obra={obra} onSave={onSave} punto={puntoActivo} reunionContextId={reunion.id}
          onClose={() => setPuntoActivoId(null)}
          onEliminar={() => { eliminarPuntoSeg(obra, onSave, puntoActivo.id); setPuntoActivoId(null); }} />
      )}
      {mostrarRepaso && (
        <RepasoFinalizarModal obra={obra} onSave={onSave} reunion={reunion} onFinalizar={finalizar} onClose={() => setMostrarRepaso(false)} />
      )}
      {mostrarDatos && (
        <ModalDatosReunionSeg obra={obra} onSave={onSave} reunion={reunion} onClose={() => setMostrarDatos(false)} />
      )}
    </div>
  );
}

// Editar los datos de una reunión ya creada (título/modalidad/lugar/asistentes) — equivalente
// a modalReunion() del prototipo, hoy no existía ninguna forma de corregir esto tras crearla.
function ModalDatosReunionSeg({ obra, onSave, reunion, onClose }) {
  const [titulo, setTitulo] = useState(reunion.titulo || '');
  const [modalidad, setModalidad] = useState(reunion.modalidad);
  const [lugar, setLugar] = useState(reunion.lugar || '');
  const [asistentes, setAsistentes] = useState(reunion.asistentes || []);

  function guardar() {
    guardarReunionSeg(obra, onSave, { ...reunion, titulo: titulo.trim(), modalidad, lugar: modalidad === 'presencial' ? lugar.trim() : '', asistentes });
    onClose();
  }

  return (
    <Modal title="Datos de la reunión" onClose={onClose} wide
      footer={<><div /><Btn primary onClick={guardar}>Guardar</Btn></>}>
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
        <Field label="Título"><input value={titulo} onChange={e => setTitulo(e.target.value)} /></Field>
        <Field label="Modalidad">
          <select value={modalidad} onChange={e => setModalidad(e.target.value)}>
            <option value="presencial">Presencial</option>
            <option value="video">Videollamada</option>
          </select>
        </Field>
        <Field label="Lugar (si presencial)"><input value={lugar} onChange={e => setLugar(e.target.value)} disabled={modalidad !== 'presencial'} /></Field>
      </div>
      <div style={{ marginTop: 14 }}>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', fontWeight: 600, marginBottom: 6 }}>Asistentes</label>
        <AttendeePicker obra={obra} onSave={onSave} selected={asistentes} onChange={setAsistentes} />
      </div>
    </Modal>
  );
}

// Repaso de vencidos al finalizar la reunión — por defecto solo los de la temática de la
// reunión (igual criterio que el panel de "Pendientes"), con acción rápida por fila.
// Reglas locales ya existentes, nada de IA nueva.
function RepasoFinalizarModal({ obra, onSave, reunion, onFinalizar, onClose }) {
  const [soloTematica, setSoloTematica] = useState(true);
  const [atendidos, setAtendidos] = useState(() => new Set());
  const [incluirAnexo, setIncluirAnexo] = useState(false);
  const puntos = obra.seguimientoPuntos || [];

  const candidatos = candidatosRepasoSeg(puntos, atendidos)
    .filter(c => !soloTematica || puntos.find(p => p.id === c.id)?.tematica === reunion.tematica);
  const idsCandidatos = new Set(candidatos.map(c => c.id));
  const vencidos = puntos.filter(p => vencidoSeg(p) && !atendidos.has(p.id) && !idsCandidatos.has(p.id) && (!soloTematica || p.tematica === reunion.tematica))
    .sort((a, b) => (a.fechaLimite || '').localeCompare(b.fechaLimite || ''));

  function accionVencido(punto, tipo) {
    setAtendidos(s => new Set(s).add(punto.id));
    if (tipo === 'cerrar') {
      guardarPuntoSeg(obra, onSave, {
        ...punto, estado: 'cerrado', estadoManual: true, fechaResolucion: today(),
        historial: [...(punto.historial || []), historialSeg({ reunionId: reunion.id, tipo: 'cierre', de: punto.estado, a: 'cerrado', texto: 'Cerrado en el repaso de finalización' })],
      });
    } else if (tipo === 'ampliar') {
      guardarPuntoSeg(obra, onSave, {
        ...punto, fechaLimite: ampliarLimiteSeg(punto.fechaLimite, 7),
        historial: [...(punto.historial || []), historialSeg({ reunionId: reunion.id, tipo: 'edicion', texto: 'Fecha límite ampliada 7 días en el repaso de finalización' })],
      });
    }
  }
  function accionCandidato(c) {
    setAtendidos(s => new Set(s).add(c.id));
    aplicarPropuestasBulkSeg(obra, onSave, [{ puntoId: c.id, propuesta: c.propuesta, notaId: c.notaId }], reunion.id);
  }
  function marcarTodas() {
    setAtendidos(s => new Set([...s, ...candidatos.map(c => c.id)]));
    aplicarPropuestasBulkSeg(obra, onSave, candidatos.map(c => ({ puntoId: c.id, propuesta: c.propuesta, notaId: c.notaId })), reunion.id);
  }

  return (
    <Modal title="Repaso antes de finalizar" onClose={onClose} wide
      footer={<>
        <label style={{ fontSize: 11.5, color: '#6B6B66', display: 'flex', alignItems: 'center', gap: 5, cursor: 'pointer' }}>
          <input type="checkbox" checked={incluirAnexo} onChange={e => setIncluirAnexo(e.target.checked)} /> Incluir anexo de pendientes anteriores
        </label>
        <Btn primary onClick={() => onFinalizar(incluirAnexo)}>Finalizar y generar PDF</Btn>
      </>}>
      <label style={{ fontSize: 12, color: '#6B6B66', display: 'flex', alignItems: 'center', gap: 6, marginBottom: 10, cursor: 'pointer' }}>
        <input type="checkbox" checked={soloTematica} onChange={e => setSoloTematica(e.target.checked)} /> Mostrar solo de la temática "{reunion.tematica}"
      </label>

      <h3 style={{ fontSize: 13, margin: '0 0 8px' }}>Candidatos a cambio de estado ({candidatos.length})</h3>
      {candidatos.length === 0 ? (
        <div style={{ fontSize: 12.5, color: '#9B9B97', marginBottom: 16 }}>No se han encontrado puntos anteriores que otras notas den por resueltos o decididos.</div>
      ) : (
        <>
          <div style={{ marginBottom: 8 }}><Btn sm onClick={marcarTodas}>Marcar todas las propuestas</Btn></div>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 6, maxHeight: 260, overflowY: 'auto', marginBottom: 16 }}>
            {candidatos.map(c => {
              const t = puntos.find(p => p.id === c.id), n = puntos.find(p => p.id === c.notaId);
              return (
                <div key={c.id} style={{ border: '1px solid #E0DFD9', borderRadius: 8, padding: '8px 10px' }}>
                  <div style={{ fontSize: 12.5, color: '#16160F' }}>{nuevoNumSeguimiento(t.num)} — {tituloPuntoSeg(t)}</div>
                  <div style={{ fontSize: 11, color: '#6B6B66', marginTop: 2, marginBottom: 6 }}>
                    Propuesta: <b>{c.propuesta === 'cerrar' ? 'Cerrar' : 'Decidido'}</b>, según {n ? nuevoNumSeguimiento(n.num) : '—'} ({Math.round(c.confianza * 100)}% de coincidencia)
                  </div>
                  <div style={{ display: 'flex', gap: 6 }}>
                    <Btn sm onClick={() => setAtendidos(s => new Set(s).add(c.id))}>Mantener</Btn>
                    <Btn sm primary onClick={() => accionCandidato(c)}>{c.propuesta === 'cerrar' ? 'Cerrar' : 'Cambiar a Decidido'}</Btn>
                  </div>
                </div>
              );
            })}
          </div>
        </>
      )}

      <h3 style={{ fontSize: 13, margin: '0 0 8px' }}>Puntos con fecha límite vencida ({vencidos.length})</h3>
      {vencidos.length === 0 ? (
        <div style={{ fontSize: 12.5, color: '#9B9B97' }}>Ninguno.</div>
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 6, maxHeight: 260, overflowY: 'auto' }}>
          {vencidos.map(p => (
            <div key={p.id} style={{ border: '1px solid #F4ABAB', background: '#FDECEC', borderRadius: 8, padding: '8px 10px' }}>
              <div style={{ fontSize: 12.5, color: '#16160F' }}>{nuevoNumSeguimiento(p.num)} — {tituloPuntoSeg(p)}</div>
              <div style={{ fontSize: 11, color: '#8A1F1F', marginTop: 2, marginBottom: 6 }}>{p.responsable || '—'} · Límite: {fmtLimiteSeg(p.fechaLimite)}</div>
              <div style={{ display: 'flex', gap: 6 }}>
                <Btn sm onClick={() => accionVencido(p, 'mantener')}>Mantener</Btn>
                <Btn sm onClick={() => accionVencido(p, 'ampliar')}>Ampliar 7 días</Btn>
                <Btn sm primary onClick={() => accionVencido(p, 'cerrar')}>Cerrar</Btn>
              </div>
            </div>
          ))}
        </div>
      )}
    </Modal>
  );
}

function VistaSeguimientoObra({ obra, onSave, onAbrirReunion }) {
  const [showNueva, setShowNueva] = useState(false);
  const [showNuevoPunto, setShowNuevoPunto] = useState(false);
  const [showAjustes, setShowAjustes] = useState(false);
  const [puntoActivoId, setPuntoActivoId] = useState(null);
  const [filtro, setFiltro] = useState({ estado: 'abiertos', tematica: '', q: '' });
  const [seleccionados, setSeleccionados] = useState(() => new Set());
  const [estadoBulk, setEstadoBulk] = useState('cerrado');
  const [importPendiente, setImportPendiente] = useState(null); // { filas, nombre } a confirmar
  const [confirmDelBulk, setConfirmDelBulk] = useState(false);
  const [exportando, setExportando] = useState(false);
  const [generandoPdfRegistro, setGenerandoPdfRegistro] = useState(false);

  async function onExportarExcel() {
    setExportando(true);
    try { await exportarSeguimientoExcel(obra); }
    catch (e) { console.error('Error exportando Excel de seguimiento:', e); alert('No se ha podido generar el Excel.'); }
    setExportando(false);
  }
  async function onGenerarPdfRegistro() {
    setGenerandoPdfRegistro(true);
    try { await generarPdfRegistroSeg(obra, [...(obra.seguimientoPuntos || [])].sort((a, b) => (a.num || 0) - (b.num || 0))); }
    catch (e) { console.error('Error generando PDF del registro de seguimiento:', e); alert('No se ha podido generar el PDF.'); }
    setGenerandoPdfRegistro(false);
  }

  function toggleSel(id) {
    setSeleccionados(s => { const n = new Set(s); n.has(id) ? n.delete(id) : n.add(id); return n; });
  }
  function aplicarBulk() {
    if (!seleccionados.size) return;
    cambiarEstadoBulkSeg(obra, onSave, [...seleccionados], estadoBulk);
    setSeleccionados(new Set());
  }
  function eliminarBulk() {
    eliminarPuntosBulkSeg(obra, onSave, [...seleccionados]);
    setSeleccionados(new Set());
    setConfirmDelBulk(false);
  }
  // Cambiar el filtro limpia la selección: si no, "seleccionados" podía arrastrar ids que ya
  // no se ven en la lista actual (se seleccionaban "No cerrados", se cambiaba a "Cerrados" y
  // se sumaban más sin darse cuenta) — con el nuevo borrado en bloque, irreversible, ese arrastre
  // ya no es tolerable como lo era con el cambio de estado en bloque.
  function cambiarFiltro(patch) {
    setFiltro(f => ({ ...f, ...patch }));
    setSeleccionados(new Set());
  }

  const puntos = obra.seguimientoPuntos || [];
  const reuniones = [...(obra.seguimientoReuniones || [])].sort((a, b) => (b.fecha + (b.creadaEn || '')).localeCompare(a.fecha + (a.creadaEn || '')));
  const puntoActivo = puntos.find(p => p.id === puntoActivoId) || null;
  // num no es la PK (ver nota sobre `id` más arriba), pero un P-xxx repetido confunde al
  // leerlo — sobre todo ahora que importar un Excel puede traer un "Num" que ya existía en el
  // registro (num del Excel preservado tal cual, ver puntosDesdeImportSeg). Mismo aviso visual
  // que el ya usado para los num de tema repetidos en Acta VO.
  const numsRepetidos = (() => {
    const vistos = new Set(), repetidos = new Set();
    puntos.forEach(p => { if (vistos.has(p.num)) repetidos.add(p.num); else vistos.add(p.num); });
    return repetidos;
  })();
  // Unión con las temáticas que de verdad tienen puntos (p. ej. tras una importación con
  // temáticas no contempladas en la configuración), para que el filtro nunca oculte un valor
  // que sí existe en el registro.
  const tematicas = [...new Set([...tematicasSegTodasFases(obra), ...puntos.map(p => p.tematica).filter(Boolean)])];

  function crearReunion(reunion) {
    guardarReunionSeg(obra, onSave, reunion);
    setShowNueva(false);
    onAbrirReunion(reunion.id);
  }

  const filtrados = puntos.filter(p => {
    if (filtro.estado === 'abiertos' && p.estado === 'cerrado') return false;
    if (filtro.estado !== 'abiertos' && filtro.estado && p.estado !== filtro.estado) return false;
    if (filtro.tematica && p.tematica !== filtro.tematica) return false;
    if (filtro.q) {
      const q = quitarAcentos(filtro.q);
      if (!quitarAcentos(p.texto + ' ' + (p.responsable || '') + ' ' + nuevoNumSeguimiento(p.num)).includes(q)) return false;
    }
    return true;
  // Mismo orden (num ascendente) que exportarSeguimientoExcel()/generarPdfRegistroSeg(), para
  // que el registro en pantalla coincida con el Excel importado — antes se ordenaba por fecha
  // de alta descendente, que no tiene por qué seguir el orden de filas del Excel original
  // (consulta de Marta Colomo, 25 nov 2026: "se pone un orden que no coincide con el Excel").
  }).sort((a, b) => (a.num || 0) - (b.num || 0));

  const vencidosTotal = puntos.filter(vencidoSeg).length;

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
      <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '14px 16px', display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(110px, 1fr))', gap: 10 }}>
        <div>
          <div style={{ fontSize: 10.5, color: '#9B9B97', textTransform: 'uppercase', letterSpacing: '.04em' }}>Obra</div>
          <div style={{ fontSize: 14, fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{obra.nombre}</div>
        </div>
        <div>
          <div style={{ fontSize: 10.5, color: '#9B9B97', textTransform: 'uppercase', letterSpacing: '.04em' }}>Emplazamiento</div>
          <div style={{ fontSize: 13, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{obra.emplazamiento || '—'}</div>
        </div>
        <div>
          <div style={{ fontSize: 10.5, color: '#9B9B97', textTransform: 'uppercase', letterSpacing: '.04em' }}>Promotor</div>
          <div style={{ fontSize: 13, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{obra.propiedad || obra.cliente || '—'}</div>
        </div>
        <div>
          <div style={{ fontSize: 10.5, color: '#9B9B97', textTransform: 'uppercase', letterSpacing: '.04em' }}>Fase actual</div>
          <div style={{ fontSize: 13, fontWeight: 600 }}>{FASES_SEG[obra.seguimientoFase || 'obra']}</div>
        </div>
        <div>
          <div style={{ fontSize: 10.5, color: '#9B9B97', textTransform: 'uppercase', letterSpacing: '.04em' }}>Puntos abiertos</div>
          <div style={{ fontSize: 18, fontWeight: 700 }}>{puntos.filter(p => p.estado !== 'cerrado').length}</div>
        </div>
        <div>
          <div style={{ fontSize: 10.5, color: '#9B9B97', textTransform: 'uppercase', letterSpacing: '.04em' }}>Fuera de plazo</div>
          <div style={{ fontSize: 18, fontWeight: 700, color: vencidosTotal ? '#B3261E' : '#16160F' }}>{vencidosTotal}</div>
        </div>
        <div style={{ display: 'flex', alignItems: 'flex-end' }}>
          <Btn sm onClick={() => setShowAjustes(true)}>⚙ Ajustes</Btn>
        </div>
      </div>

      <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, overflow: 'hidden' }}>
        <div style={{ padding: '12px 16px', borderBottom: '1px solid #E8E7E1', display: 'flex', alignItems: 'center', gap: 10 }}>
          <div style={{ fontSize: 14, fontWeight: 600, flex: 1 }}>Reuniones de seguimiento</div>
          <Btn primary sm onClick={() => setShowNueva(true)}>+ Nueva reunión</Btn>
        </div>
        {reuniones.length === 0 ? (
          <div style={{ padding: '28px 16px', textAlign: 'center', color: '#A5A5A0', fontSize: 13 }}>Todavía no hay reuniones registradas</div>
        ) : (
          <div style={{ display: 'flex', flexDirection: 'column' }}>
            {reuniones.map(r => {
              const n = puntos.filter(p => p.reunionOrigen === r.id).length;
              return (
                <div key={r.id} onClick={() => onAbrirReunion(r.id)} className="hov-row" style={{ padding: '11px 16px', borderTop: '1px solid #F0EFEA', display: 'flex', alignItems: 'center', gap: 10, cursor: 'pointer' }}>
                  <div style={{ fontSize: 12.5, color: '#6B6B66', width: 80, flexShrink: 0 }}>{fmtDate(r.fecha)}</div>
                  <div style={{ flex: 1, minWidth: 0, fontSize: 13, fontWeight: 500, color: '#16160F', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', display: 'flex', alignItems: 'center', gap: 8 }}>
                    <span style={{ overflow: 'hidden', textOverflow: 'ellipsis' }}>{r.titulo || r.tematica || 'Reunión de seguimiento'}</span>
                    {r.estado === 'abierta' && <Pill label="Abierta" bg="#FEF3DB" color="#7C4A00" />}
                  </div>
                  <div style={{ fontSize: 12, color: '#9B9B97', flexShrink: 0 }}>{n} punto{n !== 1 ? 's' : ''}</div>
                  <Icon name="chevronRight" size={14} style={{ color: '#C5C4BE' }} />
                </div>
              );
            })}
          </div>
        )}
      </div>

      <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, overflow: 'hidden' }}>
        <div style={{ padding: '12px 16px', borderBottom: '1px solid #E8E7E1', display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          <div style={{ fontSize: 14, fontWeight: 600, marginRight: 'auto' }}>Registro de puntos</div>
          <select value={filtro.estado} onChange={e => cambiarFiltro({ estado: e.target.value })} style={{ width: 'auto', fontSize: 12, padding: '5px 8px' }}>
            <option value="abiertos">No cerrados</option>
            <option value="">Todos los estados</option>
            {Object.entries(ESTADOS_SEG_INFO).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
          </select>
          <select value={filtro.tematica} onChange={e => cambiarFiltro({ tematica: e.target.value })} style={{ width: 'auto', fontSize: 12, padding: '5px 8px' }}>
            <option value="">Todas las temáticas</option>
            {tematicas.map(t => <option key={t} value={t}>{t}</option>)}
          </select>
          <input type="search" placeholder="Buscar..." value={filtro.q} onChange={e => cambiarFiltro({ q: e.target.value })} style={{ width: 160, fontSize: 12, padding: '5px 8px' }} />
          <Btn sm onClick={() => importarExcelSeguimientoManual((filas, nombre) => setImportPendiente({ filas, nombre }))}>Importar Excel</Btn>
          <Btn sm onClick={onExportarExcel} disabled={exportando}>{exportando ? 'Generando…' : 'Exportar Excel'}</Btn>
          <Btn sm onClick={onGenerarPdfRegistro} disabled={generandoPdfRegistro}>{generandoPdfRegistro ? 'Generando…' : 'Generar PDF'}</Btn>
          <Btn sm primary onClick={() => setShowNuevoPunto(true)}>+ Nuevo punto</Btn>
        </div>
        {seleccionados.size > 0 && (
          <div style={{ padding: '8px 16px', borderBottom: '1px solid #E8E7E1', background: '#F0F3FF', display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
            <span style={{ fontSize: 12.5, color: '#3B3B8F', fontWeight: 600 }}>{seleccionados.size} seleccionado{seleccionados.size !== 1 ? 's' : ''}</span>
            <select value={estadoBulk} onChange={e => setEstadoBulk(e.target.value)} style={{ width: 'auto', fontSize: 12, padding: '4px 8px' }}>
              {Object.entries(ESTADOS_SEG_INFO).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
            </select>
            <Btn sm primary onClick={aplicarBulk}>Aplicar</Btn>
            <Btn sm danger onClick={() => setConfirmDelBulk(true)}>Eliminar</Btn>
            <Btn sm ghost onClick={() => setSeleccionados(new Set())}>Cancelar</Btn>
          </div>
        )}
        {filtrados.length === 0 ? (
          <div style={{ padding: '28px 16px', textAlign: 'center', color: '#A5A5A0', fontSize: 13 }}>
            {puntos.length ? 'Ningún punto coincide con los filtros' : 'Los puntos que anotes en las reuniones se acumularán aquí'}
          </div>
        ) : (
          <div style={{ display: 'flex', flexDirection: 'column' }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: 8, padding: '6px 16px', borderBottom: '1px solid #F0EFEA', fontSize: 11.5, color: '#9B9B97', cursor: 'pointer' }}>
              <input type="checkbox"
                checked={filtrados.length > 0 && filtrados.every(p => seleccionados.has(p.id))}
                ref={el => { if (el) el.indeterminate = filtrados.some(p => seleccionados.has(p.id)) && !filtrados.every(p => seleccionados.has(p.id)); }}
                onChange={e => setSeleccionados(e.target.checked ? new Set(filtrados.map(p => p.id)) : new Set())} />
              Seleccionar los {filtrados.length} de la lista
            </label>
            {filtrados.map(p => (
              <FilaPuntoSeg key={p.id} punto={p} onClick={() => setPuntoActivoId(p.id)}
                numRepetido={numsRepetidos.has(p.num)}
                seleccionable seleccionado={seleccionados.has(p.id)} onToggleSel={() => toggleSel(p.id)} />
            ))}
          </div>
        )}
      </div>
      {confirmDelBulk && (
        <ConfirmMini titulo="Eliminar puntos seleccionados"
          texto={`Vas a eliminar ${seleccionados.size} punto${seleccionados.size !== 1 ? 's' : ''} de seguimiento. Esta acción no se puede deshacer.`}
          onSi={eliminarBulk} onNo={() => setConfirmDelBulk(false)} />
      )}

      {showNueva && <ModalNuevaReunionSeg obra={obra} onSave={onSave} onCrear={crearReunion} onClose={() => setShowNueva(false)} />}
      {showNuevoPunto && <NuevoPuntoModal obra={obra} onSave={onSave} onClose={() => setShowNuevoPunto(false)} />}
      {showAjustes && <ModalAjustesSeg obra={obra} onSave={onSave} onClose={() => setShowAjustes(false)} />}
      {importPendiente && (
        <ModalImportarSeg filas={importPendiente.filas} nombre={importPendiente.nombre} obra={obra}
          onCancelar={() => setImportPendiente(null)}
          onConfirmar={() => {
            const nuevos = puntosDesdeImportSeg(obra, importPendiente.filas);
            // Las temáticas importadas que no estén ya configuradas para la fase "obra" se añaden,
            // para que salgan también al crear una reunión nueva y no solo en el filtro del registro.
            const porFaseActual = tematicasSegPorFase(obra);
            const tematicasNuevas = [...new Set(nuevos.map(p => p.tematica).filter(Boolean))].filter(t => !porFaseActual.obra.includes(t));
            // El contador avanza hasta por encima del num más alto que haya quedado en uso (el
            // de la obra o el importado del Excel), no simplemente "+ nuevos.length" — ahora que
            // puntosDesdeImportSeg() puede asignar directamente el Num del Excel (que puede ser
            // mayor que el contador actual), sumar solo la cantidad de filas ya no basta para
            // evitar que el siguiente punto creado a mano choque con uno recién importado.
            const siguienteNum = Math.max((obra.seguimientoNextNum || 1) - 1, ...nuevos.map(p => p.num || 0)) + 1;
            onSave({
              ...obra, seguimientoPuntos: [...puntos, ...nuevos], seguimientoNextNum: siguienteNum,
              ...(tematicasNuevas.length ? { seguimientoTematicasPorFase: { ...porFaseActual, obra: [...porFaseActual.obra, ...tematicasNuevas] } } : {}),
            });
            setImportPendiente(null);
          }} />
      )}
      {puntoActivo && (
        <PuntoSegModal obra={obra} onSave={onSave} punto={puntoActivo} reunionContextId={null}
          onClose={() => setPuntoActivoId(null)}
          onEliminar={() => { eliminarPuntoSeg(obra, onSave, puntoActivo.id); setPuntoActivoId(null); }} />
      )}
    </div>
  );
}

function ModuloSeguimiento({ obra, onSave }) {
  const [reunionActivaId, setReunionActivaId] = useState(null);
  const reunionActiva = (obra.seguimientoReuniones || []).find(r => r.id === reunionActivaId) || null;
  if (reunionActiva) return <VistaReunionSeg obra={obra} onSave={onSave} reunion={reunionActiva} onVolver={() => setReunionActivaId(null)} />;
  return <VistaSeguimientoObra obra={obra} onSave={onSave} onAbrirReunion={setReunionActivaId} />;
}

// PDF del acta de seguimiento de una reunión — carga jsPDF dinámicamente igual que el
// resto de generadores de la app (ver generarActaVO_v2).
// `anexo`: puntos abiertos de la misma temática no tratados en esta reunión, a imprimir
// en una sección final aparte — opcional (checkbox "Incluir anexo..." en VistaReunionSeg).
// Mide (sin dibujar) el contenido de la celda "Temas tratados" de un punto: título en
// negrita + motivo justificado + últimas observaciones en cursiva + fotos emparejadas de
// 2 en 2 — separado de dibujarContenidoPuntoSeg() porque autoTable necesita conocer la
// altura de la fila (didParseCell) antes de poder dibujar nada (didDrawCell).
function layoutPuntoSeg(doc, p, anchoTexto) {
  const lh = 3.2;
  doc.setFont('helvetica', 'bold'); doc.setFontSize(7.5);
  const lineasTitulo = doc.splitTextToSize(tituloPuntoSeg(p), anchoTexto - 2);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(7.2);
  // Si no hay título propio, tituloPuntoSeg() ya muestra (recortado) el propio motivo como
  // título — no tiene sentido repetir el motivo completo debajo en ese caso.
  const lineasMotivo = p.titulo ? doc.splitTextToSize(p.texto || '', anchoTexto - 2) : [];
  doc.setFontSize(6.8);
  const lineasObs = (p.comentarios || []).slice(-2).flatMap(c => doc.splitTextToSize(`${fmtShort(c.creadaEn)}: ${c.texto}`, anchoTexto - 3));
  const fotos = p.fotos || [];
  const fW = (anchoTexto - 2 - 3) / 2;
  const fotoRows = [];
  for (let i = 0; i < fotos.length; i += 2) {
    const pair = [fotos[i], fotos[i + 1]].filter(Boolean);
    const dims = pair.map(f => { try { const pr = doc.getImageProperties(f.url || f.data); const r = pr.height / pr.width; const h = Math.min(fW * r, 32); return { w: h / r, h }; } catch (e) { return { w: fW, h: 24 }; } });
    fotoRows.push({ pair, dims, rh: Math.max(...dims.map(d => d.h)) });
  }
  const hTitulo = lineasTitulo.length * lh + 1;
  const hMotivo = lineasMotivo.length ? lineasMotivo.length * lh + 1 : 0;
  const hObs = lineasObs.length ? lineasObs.length * 2.9 + 1.5 : 0;
  const hFotos = fotoRows.reduce((a, r) => a + r.rh + 1.5, 0);
  return { lineasTitulo, lineasMotivo, lineasObs, fotoRows, fW, lh, alturaTotal: Math.max(7, hTitulo + hMotivo + hObs + hFotos + 2) };
}
function dibujarContenidoPuntoSeg(doc, layout, x, y, anchoTexto) {
  let yy = y + layout.lh - 0.8;
  doc.setFont('helvetica', 'bold'); doc.setFontSize(7.5); doc.setTextColor(0);
  layout.lineasTitulo.forEach(l => { doc.text(l, x, yy); yy += layout.lh; });
  if (layout.lineasMotivo.length) {
    doc.setFont('helvetica', 'normal'); doc.setFontSize(7.2);
    dibuixarLiniesJustificades(doc, layout.lineasMotivo, x, yy, layout.lh, anchoTexto - 2);
    yy += layout.lineasMotivo.length * layout.lh;
  }
  if (layout.lineasObs.length) {
    doc.setFont('helvetica', 'italic'); doc.setFontSize(6.8); doc.setTextColor(100);
    layout.lineasObs.forEach(l => { doc.text(l, x, yy); yy += 2.9; });
    doc.setTextColor(0); yy += 1.5;
  }
  layout.fotoRows.forEach(row => {
    row.pair.forEach((f, pi) => { const src = f.url || f.data; if (src) try { doc.addImage(src, 'JPEG', x + pi * (layout.fW + 3), yy, row.dims[pi].w, row.dims[pi].h); } catch (e) {} });
    yy += row.rh + 1.5;
  });
}

async function generarActaSeguimiento(obra, reunion, puntos, anexo = []) {
  if (!window.jspdf) {
    await new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
      s.onload = resolve; s.onerror = () => reject(new Error('No se pudo cargar jsPDF'));
      document.head.appendChild(s);
    });
  }
  // Tabla real con autoTable — mismo plugin y versión que usaba el prototipo del compañero
  // (compatible con jsPDF 2.5.1), cargado igual que jsPDF: por CDN, no bundleado.
  if (!window.jspdf.jsPDF.API.autoTable) {
    await new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = 'https://cdn.jsdelivr.net/npm/jspdf-autotable@3.8.2/dist/jspdf.plugin.autotable.min.js';
      s.onload = resolve; s.onerror = () => reject(new Error('No se pudo cargar jsPDF-AutoTable'));
      document.head.appendChild(s);
    });
  }
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: 'mm', format: 'a4' });
  const M = 15, W = doc.internal.pageSize.getWidth(), H = doc.internal.pageSize.getHeight();
  const CW = W - 2 * M;
  const MB = { left: M, right: M, top: M, bottom: 18 };
  let y = M;

  // ── Cabecera: nombre de obra + logos (mismo ajuste de caja que generarActaVO_v2, sin
  // tocar PLAAT_LOGO_B64/logoClienteB64 — solo se reutilizan) ──────────────────────────
  doc.setFont('helvetica', 'bold'); doc.setFontSize(13);
  doc.text(obra.nombre || '', M, y + 4);
  if (obra.emplazamiento) { doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.text(obra.emplazamiento.toUpperCase(), M, y + 8); }
  const promotor = (obra.propiedad || obra.cliente || '').toUpperCase();
  if (promotor) { doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.text(promotor, M, y + 11.5); }
  if (reunion.estado !== 'finalizada') { doc.setFont('helvetica', 'bold'); doc.setFontSize(8); doc.setTextColor(179, 38, 30); doc.text('BORRADOR', W - M, y + 1.5, { align: 'right' }); doc.setTextColor(0); }

  const logoH = 11, logoW = logoH * (515 / 152);
  const xLogoPlaat = W - M - logoW;
  try { doc.addImage(PLAAT_LOGO_B64, 'PNG', xLogoPlaat, y + 3.5, logoW, logoH); }
  catch (e) { doc.setFont('helvetica', 'bold'); doc.setFontSize(20); doc.text('Plaat.', W - M, y + 11, { align: 'right' }); }
  if (obra.logoClienteB64) {
    try {
      const propsCli = doc.getImageProperties(obra.logoClienteB64);
      const boxW = 26, gap = 6;
      let w2 = boxW, h2 = boxW * (propsCli.height / propsCli.width);
      if (h2 > logoH) { h2 = logoH; w2 = logoH * (propsCli.width / propsCli.height); }
      doc.addImage(obra.logoClienteB64, 'PNG', xLogoPlaat - gap - w2, y + 3.5 + (logoH - h2) / 2, w2, h2);
    } catch (e) { /* logo guardado ilegible: se omite sin romper el resto del PDF */ }
  }
  y += 16;

  // ── Cajetín de la reunión: título / fase / temática / fecha, con casillas de modalidad
  // dibujadas a mano en la celda inferior (igual que el prototipo) ───────────────────
  const L = t => ({ content: t, styles: { fontStyle: 'bold', fontSize: 7 } });
  const V = t => ({ content: t, styles: { fontStyle: 'bold', halign: 'center', fontSize: 7.5 } });
  const pres = reunion.modalidad !== 'video';
  doc.autoTable({
    startY: y, margin: MB, theme: 'grid', tableWidth: CW,
    styles: { font: 'helvetica', fontSize: 7.5, cellPadding: { top: 0.9, bottom: 0.9, left: 1.2, right: 1.2 }, lineColor: [0, 0, 0], lineWidth: 0.2, textColor: 0, valign: 'middle' },
    columnStyles: { 0: { cellWidth: CW - 26 - 66 }, 1: { cellWidth: 26 }, 2: { cellWidth: 66 } },
    body: [
      [{ content: 'REUNIÓN DE SEGUIMIENTO', rowSpan: 2, styles: { fontStyle: 'bold', fontSize: 9 } }, L('FASE'), V((FASES_SEG[reunion.fase || 'obra'] || '').toUpperCase())],
      [L('TEMA'), V((reunion.titulo || reunion.tematica || '').toUpperCase())],
      [{ content: '' }, L('FECHA'), V(fmtDate(reunion.fecha))],
    ],
    didDrawCell: d => {
      if (d.section !== 'body' || d.row.index !== 2 || d.column.index !== 0) return;
      let x = d.cell.x + 1.2; const cy = d.cell.y + d.cell.height / 2;
      const txt = (t, b) => { doc.setFont('helvetica', b ? 'bold' : 'normal'); doc.setFontSize(7); doc.text(t, x, cy + 1); x += doc.getTextWidth(t) + 1.6; };
      const box = on => {
        doc.setDrawColor(0); doc.setLineWidth(0.2); doc.rect(x, cy - 1.4, 2.8, 2.8);
        if (on) { doc.setLineWidth(0.35); doc.line(x + 0.5, cy, x + 1.2, cy + 0.8); doc.line(x + 1.2, cy + 0.8, x + 2.4, cy - 0.9); }
        x += 4;
      };
      txt('MODALIDAD', true); box(pres); txt('PRESENCIAL'); txt('LUGAR:'); txt(pres ? (reunion.lugar || '').toUpperCase().slice(0, 22) : '');
      x += 1; box(!pres); txt('VLL');
    },
  });

  // ── Tabla de asistentes, con mailto real ────────────────────────────────────────────
  const asis = reunion.asistentes || [];
  doc.autoTable({
    startY: doc.lastAutoTable.finalY + 5, margin: MB, theme: 'grid', tableWidth: CW,
    styles: { font: 'helvetica', fontSize: 7, cellPadding: { top: 0.6, bottom: 0.6, left: 1, right: 1 }, lineColor: [170, 170, 170], lineWidth: 0.15, textColor: 0, valign: 'middle' },
    headStyles: { fillColor: [0, 0, 0], textColor: [255, 255, 255], fontStyle: 'bold', halign: 'center', lineColor: [0, 0, 0] },
    columnStyles: { 0: { cellWidth: 40, fontStyle: 'bold' }, 1: { cellWidth: 40, fontStyle: 'bold' }, 2: { cellWidth: 38 }, 3: { cellWidth: 44 }, 4: { cellWidth: 18 } },
    head: [['EMPRESA', 'ROL', 'ASISTENTE', 'CORREO', 'TELÉFONO']],
    body: asis.length
      ? asis.map(a => [(a.empresa || '').toUpperCase(), (a.rol || '').toUpperCase(), a.persona || '', a.email || '', a.telefono || ''])
      : [[{ content: 'Sin asistentes registrados', colSpan: 5, styles: { halign: 'center', textColor: 110 } }]],
    didDrawCell: d => {
      if (d.section !== 'body' || d.column.index !== 3 || !d.cell.raw) return;
      const t = String(d.cell.raw);
      doc.setFontSize(7);
      const tw = Math.min(doc.getTextWidth(t), d.cell.width - 2), x = d.cell.x + 1, yb = d.cell.y + d.cell.height / 2 + 1.3;
      doc.setDrawColor(0); doc.setLineWidth(0.12); doc.line(x, yb, x + tw, yb);
      try { doc.link(x, d.cell.y, tw, d.cell.height, { url: 'mailto:' + t }); } catch (e) {}
    },
  });

  // ── Tabla(s) de puntos ──────────────────────────────────────────────────────────────
  const colNum = 14, colResp = 24, colFecha = 15, colLim = 16, colRes = 16, colEst = 16;
  const colText = CW - colNum - colResp - colFecha - colLim - colRes - colEst;

  function tituloSeccion(texto) {
    let yy = doc.lastAutoTable.finalY + 6;
    if (yy > H - MB.bottom - 25) { doc.addPage(); yy = MB.top + 2; }
    doc.setFont('helvetica', 'bold'); doc.setFontSize(9); doc.setTextColor(0);
    doc.text(texto, M, yy);
    return yy + 3;
  }
  function tablaPuntos(startY, lista, numDe) {
    const layouts = {};
    doc.autoTable({
      startY, margin: MB, theme: 'grid', tableWidth: CW, showHead: 'firstPage', rowPageBreak: 'avoid',
      styles: { font: 'helvetica', fontSize: 7.2, cellPadding: 1.2, lineColor: [0, 0, 0], lineWidth: 0.2, textColor: 0, valign: 'top', halign: 'center' },
      headStyles: { fillColor: [191, 191, 191], textColor: 0, fontStyle: 'bold', fontSize: 6.5, valign: 'middle', halign: 'center' },
      columnStyles: { 0: { cellWidth: colNum }, 1: { cellWidth: colText, halign: 'left' }, 2: { cellWidth: colResp }, 3: { cellWidth: colFecha }, 4: { cellWidth: colLim }, 5: { cellWidth: colRes }, 6: { cellWidth: colEst } },
      head: [['NUM', 'TEMAS TRATADOS', 'Responsable', 'Fecha', 'Fecha\nlímite\nresolución', 'Fecha\nresolución', 'Estado']],
      body: lista.length
        ? lista.map(p => [numDe(p), '', p.responsable || '', fmtDate(p.fechaAlta), fmtLimiteSeg(p.fechaLimite), p.fechaResolucion ? fmtDate(p.fechaResolucion) : '', ESTADOS_SEG_INFO[p.estado]?.label || ''])
        : [['', { content: 'Sin puntos registrados', styles: { halign: 'left' } }, '', '', '', '', '']],
      didParseCell: d => {
        if (d.section !== 'body' || !lista.length) return;
        const p = lista[d.row.index]; if (!p) return;
        if (d.column.index === 1) {
          const layout = layoutPuntoSeg(doc, p, colText);
          layouts[d.row.index] = layout;
          d.cell.text = [];
          d.cell.styles.minCellHeight = layout.alturaTotal;
        }
        if (d.column.index === 6) {
          const info = ESTADOS_SEG_INFO[p.estado];
          if (info) { d.cell.styles.fillColor = hexToRgb(info.bg); d.cell.styles.textColor = hexToRgb(info.color); }
        }
      },
      didDrawCell: d => {
        if (d.section !== 'body' || d.column.index !== 1 || !lista.length) return;
        const layout = layouts[d.row.index]; if (!layout) return;
        dibujarContenidoPuntoSeg(doc, layout, d.cell.x + 1.2, d.cell.y + 1, colText);
      },
    });
  }

  const propios = puntos.filter(p => p.reunionOrigen === reunion.id).sort((a, b) => (a.numActa || 0) - (b.numActa || 0));
  const tratados = puntos.filter(p => p.reunionOrigen !== reunion.id);
  tablaPuntos(doc.lastAutoTable.finalY + 5, propios, p => String(p.numActa ?? ''));
  if (tratados.length) tablaPuntos(tituloSeccion('SEGUIMIENTO DE PUNTOS ANTERIORES ACTUALIZADOS EN ESTA REUNIÓN'), tratados, p => nuevoNumSeguimiento(p.num));
  if (anexo.length) tablaPuntos(tituloSeccion(`ANEXO. PUNTOS PENDIENTES DE REUNIONES ANTERIORES: ${(reunion.tematica || '').toUpperCase()}`), anexo, p => nuevoNumSeguimiento(p.num));

  // ── Pie de página: numeración + enlace real a plaat.es ──────────────────────────────
  const totalPaginas = doc.getNumberOfPages();
  for (let i = 1; i <= totalPaginas; i++) {
    doc.setPage(i);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(6.5); doc.setTextColor(0);
    doc.text('Plaat Arquitectura Técnica', M + 2, H - 9);
    doc.text('Barcelona-Madrid', W / 2, H - 9, { align: 'center' });
    doc.text(`Página ${i} de ${totalPaginas}`, W - M - 2, H - 11, { align: 'right' });
    doc.text('www.plaat.es', W - M - 2, H - 8, { align: 'right' });
    try { doc.link(W - M - 2 - doc.getTextWidth('www.plaat.es'), H - 10.5, doc.getTextWidth('www.plaat.es'), 3, { url: 'https://www.plaat.es' }); } catch (e) {}
  }

  // iOS Safari no permite descargas programáticas — abrir en nueva pestaña, igual que el
  // resto de generadores de PDF de la app (ver generarActaVO_v2).
  const pdfBlob = doc.output('blob');
  const url = URL.createObjectURL(pdfBlob);
  window.open(url, '_blank');
  setTimeout(() => URL.revokeObjectURL(url), 10 * 60 * 1000);
}

// PDF del registro completo de puntos de una obra (equivalente en PDF al "Exportar Excel" de
// VistaSeguimientoObra, no ligado a una reunión concreta) — mismo patrón de carga de jsPDF +
// autoTable por CDN y mismo cajetín de cabecera que generarActaSeguimiento, reutilizando
// layoutPuntoSeg/dibujarContenidoPuntoSeg para el contenido de cada punto. A diferencia de la
// tabla por reunión, la cabecera se repite en cada página ('everyPage') porque aquí sí se
// esperan listados largos (puede haber cientos de puntos, p. ej. tras importar un Excel).
async function generarPdfRegistroSeg(obra, puntos) {
  if (!window.jspdf) {
    await new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
      s.onload = resolve; s.onerror = () => reject(new Error('No se pudo cargar jsPDF'));
      document.head.appendChild(s);
    });
  }
  if (!window.jspdf.jsPDF.API.autoTable) {
    await new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = 'https://cdn.jsdelivr.net/npm/jspdf-autotable@3.8.2/dist/jspdf.plugin.autotable.min.js';
      s.onload = resolve; s.onerror = () => reject(new Error('No se pudo cargar jsPDF-AutoTable'));
      document.head.appendChild(s);
    });
  }
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: 'mm', format: 'a4' });
  const M = 15, W = doc.internal.pageSize.getWidth(), H = doc.internal.pageSize.getHeight();
  const CW = W - 2 * M;
  const MB = { left: M, right: M, top: M, bottom: 18 };
  let y = M;

  doc.setFont('helvetica', 'bold'); doc.setFontSize(13);
  doc.text(obra.nombre || '', M, y + 4);
  if (obra.emplazamiento) { doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.text(obra.emplazamiento.toUpperCase(), M, y + 8); }
  const promotor = (obra.propiedad || obra.cliente || '').toUpperCase();
  if (promotor) { doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.text(promotor, M, y + 11.5); }

  const logoH = 11, logoW = logoH * (515 / 152);
  const xLogoPlaat = W - M - logoW;
  try { doc.addImage(PLAAT_LOGO_B64, 'PNG', xLogoPlaat, y + 3.5, logoW, logoH); }
  catch (e) { doc.setFont('helvetica', 'bold'); doc.setFontSize(20); doc.text('Plaat.', W - M, y + 11, { align: 'right' }); }
  if (obra.logoClienteB64) {
    try {
      const propsCli = doc.getImageProperties(obra.logoClienteB64);
      const boxW = 26, gap = 6;
      let w2 = boxW, h2 = boxW * (propsCli.height / propsCli.width);
      if (h2 > logoH) { h2 = logoH; w2 = logoH * (propsCli.width / propsCli.height); }
      doc.addImage(obra.logoClienteB64, 'PNG', xLogoPlaat - gap - w2, y + 3.5 + (logoH - h2) / 2, w2, h2);
    } catch (e) { /* logo guardado ilegible: se omite sin romper el resto del PDF */ }
  }
  y += 16;

  const abiertos = puntos.filter(p => p.estado !== 'cerrado').length;
  doc.setFont('helvetica', 'bold'); doc.setFontSize(10.5); doc.setTextColor(0);
  doc.text('REGISTRO DE SEGUIMIENTO', M, y + 2);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(7.5); doc.setTextColor(90);
  doc.text(`Exportado el ${fmtDate(today())} — ${puntos.length} puntos (${abiertos} abiertos, ${puntos.length - abiertos} cerrados)`, M, y + 6.5);
  doc.setTextColor(0);
  y += 11;

  const colNum = 13, colResp = 19, colTematica = 18, colFecha = 14, colLim = 15, colEst = 15;
  const colText = CW - colNum - colResp - colTematica - colFecha - colLim - colEst;
  const layouts = {};
  doc.autoTable({
    startY: y, margin: MB, theme: 'grid', tableWidth: CW, showHead: 'everyPage', rowPageBreak: 'avoid',
    styles: { font: 'helvetica', fontSize: 7.2, cellPadding: 1.2, lineColor: [0, 0, 0], lineWidth: 0.2, textColor: 0, valign: 'top', halign: 'center' },
    headStyles: { fillColor: [191, 191, 191], textColor: 0, fontStyle: 'bold', fontSize: 6.5, valign: 'middle', halign: 'center' },
    columnStyles: { 0: { cellWidth: colNum }, 1: { cellWidth: colText, halign: 'left' }, 2: { cellWidth: colResp }, 3: { cellWidth: colTematica }, 4: { cellWidth: colFecha }, 5: { cellWidth: colLim }, 6: { cellWidth: colEst } },
    head: [['NUM', 'TEMA', 'Responsable', 'Temática', 'Fecha\napertura', 'Fecha\nlímite', 'Estado']],
    body: puntos.length
      ? puntos.map(p => [nuevoNumSeguimiento(p.num), '', p.responsable || '', p.tematica || '', fmtDate(p.fechaAlta), fmtLimiteSeg(p.fechaLimite), ESTADOS_SEG_INFO[p.estado]?.label || ''])
      : [['', { content: 'Sin puntos registrados', styles: { halign: 'left' } }, '', '', '', '', '']],
    didParseCell: d => {
      if (d.section !== 'body' || !puntos.length) return;
      const p = puntos[d.row.index]; if (!p) return;
      if (d.column.index === 1) {
        const layout = layoutPuntoSeg(doc, p, colText);
        layouts[d.row.index] = layout;
        d.cell.text = [];
        d.cell.styles.minCellHeight = layout.alturaTotal;
      }
      if (d.column.index === 5 && vencidoSeg(p)) { d.cell.styles.fontStyle = 'bold'; d.cell.styles.textColor = [179, 38, 30]; }
      if (d.column.index === 6) {
        const info = ESTADOS_SEG_INFO[p.estado];
        if (info) { d.cell.styles.fillColor = hexToRgb(info.bg); d.cell.styles.textColor = hexToRgb(info.color); }
      }
    },
    didDrawCell: d => {
      if (d.section !== 'body' || d.column.index !== 1 || !puntos.length) return;
      const layout = layouts[d.row.index]; if (!layout) return;
      dibujarContenidoPuntoSeg(doc, layout, d.cell.x + 1.2, d.cell.y + 1, colText);
    },
  });

  const totalPaginas = doc.getNumberOfPages();
  for (let i = 1; i <= totalPaginas; i++) {
    doc.setPage(i);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(6.5); doc.setTextColor(0);
    doc.text('Plaat Arquitectura Técnica', M + 2, H - 9);
    doc.text('Barcelona-Madrid', W / 2, H - 9, { align: 'center' });
    doc.text(`Página ${i} de ${totalPaginas}`, W - M - 2, H - 11, { align: 'right' });
    doc.text('www.plaat.es', W - M - 2, H - 8, { align: 'right' });
    try { doc.link(W - M - 2 - doc.getTextWidth('www.plaat.es'), H - 10.5, doc.getTextWidth('www.plaat.es'), 3, { url: 'https://www.plaat.es' }); } catch (e) {}
  }

  const pdfBlob = doc.output('blob');
  const url = URL.createObjectURL(pdfBlob);
  window.open(url, '_blank');
  setTimeout(() => URL.revokeObjectURL(url), 10 * 60 * 1000);
}

// ─── MÓDULO: Notas y tareas ───────────────────────────────────────────────────

const CATEGORIAS_APT = ['Estructuras','Instalaciones','Obra civil','Acabados','Costes','Documentación','Otros'];

// Tags que es conserven en netejar l'HTML del text ric d'una nota/tarea — tot el que
// no hi sigui es desempaqueta (es manté el text, es descarta el tag) i tots els atributs
// (style, class...) es descarten sempre, encara que el tag estigui permès.
const TAGS_RICS_PERMESES = new Set(['B', 'STRONG', 'I', 'EM', 'U', 'BR', 'DIV', 'P', 'SPAN']);
// Aquests es descarten sencers (contingut inclòs) en lloc de desempaquetar-los: el seu
// "text" no és contingut real sinó codi, a diferència d'un <a> o <font> que sí val la pena conservar com a text
const TAGS_RICS_A_ELIMINAR = new Set(['SCRIPT', 'STYLE', 'IFRAME', 'OBJECT', 'EMBED', 'NOSCRIPT']);
function sanitizarHtmlRic(html) {
  const tpl = document.createElement('template');
  tpl.innerHTML = html || '';
  (function neteja(node) {
    [...node.childNodes].forEach(child => {
      if (child.nodeType === 1) {
        if (TAGS_RICS_A_ELIMINAR.has(child.tagName)) { child.remove(); return; }
        neteja(child);
        if (!TAGS_RICS_PERMESES.has(child.tagName)) {
          while (child.firstChild) child.parentNode.insertBefore(child.firstChild, child);
          child.remove();
        } else {
          [...child.attributes].forEach(a => child.removeAttribute(a.name));
        }
      } else if (child.nodeType !== 3) {
        child.remove(); // comentaris, etc.
      }
    });
  })(tpl.content);
  return tpl.innerHTML;
}
// Un <div contentEditable> buit sol deixar-se "<br>" o "<div><br></div>" — cal mirar el text, no l'HTML brut
function esHtmlBuit(html) {
  if (!html) return true;
  return html.replace(/<[^>]*>/g, '').replace(/&nbsp;/g, ' ').trim().length === 0;
}
// Puja una nota/tarea antiga (text pla, sense marques) a l'editor ric sense perdre ni
// interpretar per error caràcters com "<" que l'usuari hagués escrit (p. ex. "< 24h")
function textoPlaAHtml(text) {
  const div = document.createElement('div');
  div.textContent = text || '';
  return div.innerHTML;
}
// Algunes notes antigues (anteriors a l'editor ric, p. ex. pegades des d'un correu) es van
// desar amb `formato` buit però amb etiquetes HTML real dins del text pla — es detecten
// perquè no es mostrin les etiquetes en brut ("<div>...</div>") a l'usuari
const TAGS_DETECCIO_HTML = /<\/?(div|br|span|p|b|i|u|strong|em|a|font)\b[^>]*>/i;
function apunteEsHtml(item) {
  return item.formato === 'html' || TAGS_DETECCIO_HTML.test(item.texto || '');
}
// Treu les etiquetes per mostrar un resum d'una sola línia (p. ex. a la vista d'Alertas)
function textoApuntePla(item) {
  if (!apunteEsHtml(item)) return item.texto || '';
  const div = document.createElement('div');
  div.innerHTML = item.texto || '';
  return (div.textContent || '').replace(/\s+/g, ' ').trim();
}

// Editor de text ric real (com un Word, no marques de text): barra B/I/S que aplica
// negrita/cursiva/subrayado de veritat sobre la selecció mitjançant execCommand, i una
// capa contentEditable que es renderitza a si mateixa — sense passar l'HTML per l'estat
// de React a cada tecla (per no perdre el cursor ni la mida que l'usuari hagi deixat).
function RichTextBox({ html, onChange, placeholder, autoFocus }) {
  const ref = useRef(null);
  useEffect(() => {
    if (ref.current && ref.current.innerHTML !== (html || '')) ref.current.innerHTML = html || '';
    if (autoFocus && ref.current) ref.current.focus();
    // Només en muntar: mentre s'edita, el DOM és la font de veritat, no l'estat de React
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);
  function format(cmd) {
    ref.current?.focus();
    document.execCommand(cmd, false, null);
    onChange(ref.current.innerHTML);
  }
  const BTN = { width: 26, height: 26, borderRadius: 6, border: '1px solid #E0DFD9', background: '#fff', color: '#52524E', fontSize: 12, cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center' };
  return (
    <div>
      <div style={{ display: 'flex', gap: 4, marginBottom: 6 }}>
        {/* onMouseDown amb preventDefault: evita que el clic al botó faci perdre la
            selecció de text del contentEditable abans d'aplicar el format */}
        <button type="button" onMouseDown={e => e.preventDefault()} onClick={() => format('bold')} title="Negrita" style={{ ...BTN, fontWeight: 700 }}>B</button>
        <button type="button" onMouseDown={e => e.preventDefault()} onClick={() => format('italic')} title="Cursiva" style={{ ...BTN, fontStyle: 'italic' }}>I</button>
        <button type="button" onMouseDown={e => e.preventDefault()} onClick={() => format('underline')} title="Subrayado" style={{ ...BTN, textDecoration: 'underline' }}>S</button>
      </div>
      <div ref={ref} className="rich-apunte" contentEditable suppressContentEditableWarning
        data-placeholder={placeholder} onInput={e => onChange(e.currentTarget.innerHTML)} />
    </div>
  );
}

function ModuloApuntes({ obra, onSave }) {
  const apuntesBase = obra.apuntes || [];
  const [filtro,   setFiltro]   = useState('todo');
  const [orden,    setOrden]    = useState('desc'); // 'desc' = más nuevas primero, 'asc' = más antiguas primero
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState({ tipo: 'tarea', categoria: 'Otros', fechaLimite: '' });
  const [texto, setTexto, clearTexto] = useDraftState(`apunteNou:${obra.id}`, '');
  const [confirmacion, setConfirmacion] = useState(null);
  const upd = (k, v) => setForm(f => ({ ...f, [k]: v }));

  function guardar() {
    if (esHtmlBuit(texto)) return;
    const item = {
      id: uid(), tipo: form.tipo,
      texto: sanitizarHtmlRic(texto),
      formato: 'html',
      categoria: form.categoria,
      fechaLimite: form.tipo === 'tarea' ? form.fechaLimite : '',
      hecha: false,
      creadaEn: now(),
    };
    onSave({ ...obra, apuntes: [item, ...apuntesBase] });
    setForm({ tipo: 'tarea', categoria: 'Otros', fechaLimite: '' });
    // Cal netejar també l'estat en memòria, no només l'esborrany de localStorage: el
    // RichTextBox es tornarà a muntar en obrir el formulari altra vegada i agafarà
    // aquest valor com a inicial — si no, hi reapareix el text de l'apunt anterior.
    setTexto('');
    clearTexto();
    setShowForm(false);
  }

  function toggleHecha(id) {
    onSave({ ...obra, apuntes: apuntesBase.map(a => a.id === id ? { ...a, hecha: !a.hecha } : a) });
  }

  async function eliminar(id) {
    onSave({ ...obra, apuntes: apuntesBase.filter(a => a.id !== id) });
    try { await window.db.deleteModulo('notas', id); } catch(e) { console.error('Error borrando nota:', e); }
  }
  function editarApunte(id, cambios) {
    onSave({ ...obra, apuntes: apuntesBase.map(a => a.id === id ? { ...a, ...cambios } : a) });
  }
  function addComentario(id, texto) {
    if (!texto.trim()) return;
    onSave({ ...obra, apuntes: apuntesBase.map(a => a.id === id ? { ...a, comentarios: [...(a.comentarios || []), { id: uid(), texto: texto.trim(), creadaEn: now() }] } : a) });
  }
  function delComentario(id, comId) {
    onSave({ ...obra, apuntes: apuntesBase.map(a => a.id === id ? { ...a, comentarios: (a.comentarios || []).filter(c => c.id !== comId) } : a) });
  }

  // Llista per a mostrar, ordenada per data de creació segons el filtre d'ordre triat
  const apuntes = [...apuntesBase].sort((a, b) => {
    const diff = new Date(a.creadaEn) - new Date(b.creadaEn);
    return orden === 'asc' ? diff : -diff;
  });

  const tareasPend  = apuntes.filter(a => a.tipo === 'tarea' && !a.hecha);
  const tareasHecha = apuntes.filter(a => a.tipo === 'tarea' && a.hecha);
  const notas       = apuntes.filter(a => a.tipo === 'nota');

  const mostrados = filtro === 'todo'    ? apuntes
    : filtro === 'pendientes'            ? tareasPend
    : filtro === 'hechas'                ? tareasHecha
    : notas;

  function isVencida(item) {
    if (!item.fechaLimite || item.hecha) return false;
    return new Date(item.fechaLimite) < new Date(today());
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>

      {/* Stats rápidas */}
      {tareasPend.length > 0 && (
        <div style={{ background: apuntes.some(isVencida) ? '#FFF0F0' : '#FEF3DB', border: `1px solid ${apuntes.some(isVencida) ? '#FDCECE' : '#F5D98B'}`, borderRadius: 10, padding: '9px 14px', display: 'flex', alignItems: 'center', gap: 8 }}>
          <Icon name={apuntes.some(isVencida) ? 'warning' : 'clipboard'} size={16} style={{ color: apuntes.some(isVencida) ? '#8A1F1F' : '#7C4A00' }} />
          <span style={{ fontSize: 13, fontWeight: 500 }}>
            {tareasPend.length} tarea{tareasPend.length > 1 ? 's' : ''} pendiente{tareasPend.length > 1 ? 's' : ''}
            {apuntes.some(isVencida) && <span style={{ color: '#8A1F1F' }}> · {apuntes.filter(isVencida).length} vencida{apuntes.filter(isVencida).length > 1 ? 's' : ''}</span>}
          </span>
        </div>
      )}

      {/* Filtros + botón nuevo */}
      <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
        <div style={{ display: 'flex', gap: 4, flex: 1, flexWrap: 'wrap' }}>
          {[
            ['todo',       'Todo',              apuntes.length],
            ['pendientes', 'Tareas pendientes', tareasPend.length],
            ['hechas',     'Tareas hechas',     tareasHecha.length],
            ['notas',      'Notas',             notas.length],
          ].map(([id, label, count]) => (
            <button key={id} onClick={() => setFiltro(id)} style={{ padding: '5px 12px', borderRadius: 20, border: `1px solid ${filtro === id ? '#18180F' : '#E0DFD9'}`, background: filtro === id ? '#18180F' : 'transparent', color: filtro === id ? '#fff' : '#6B6B66', fontSize: 12, cursor: 'pointer', fontWeight: filtro === id ? 500 : 400, transition: 'all .15s' }}>
              {label}{count > 0 ? ` (${count})` : ''}
            </button>
          ))}
        </div>
        <button onClick={() => setOrden(o => o === 'desc' ? 'asc' : 'desc')}
          title={orden === 'desc' ? 'Más nuevas primero — clic para ordenar de más antiguas a más nuevas' : 'Más antiguas primero — clic para ordenar de más nuevas a más antiguas'}
          style={{ display: 'flex', alignItems: 'center', gap: 5, padding: '5px 10px', borderRadius: 20, border: '1px solid #E0DFD9', background: 'transparent', color: '#6B6B66', fontSize: 12, cursor: 'pointer' }}>
          <Icon name="sort" size={13} />
          {orden === 'desc' ? 'Más nuevas' : 'Más antiguas'}
        </button>
        <Btn primary onClick={() => setShowForm(v => !v)}>
          {showForm ? '✕ Cancelar' : '+ Nuevo apunte'}
        </Btn>
      </div>

      {/* Formulario nuevo apunte */}
      {showForm && (
        <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '14px 16px' }}>
          {/* Tipo toggle */}
          <div style={{ display: 'flex', gap: 6, marginBottom: 12 }}>
            {[['tarea','checkSquare','Tarea'],['nota','note','Nota']].map(([t, icono, l]) => (
              <button key={t} onClick={() => upd('tipo', t)} style={{ padding: '6px 14px', borderRadius: 20, border: `1.5px solid ${form.tipo === t ? '#18180F' : '#E0DFD9'}`, background: form.tipo === t ? '#18180F' : 'transparent', color: form.tipo === t ? '#fff' : '#6B6B66', fontSize: 12, cursor: 'pointer', fontWeight: form.tipo === t ? 600 : 400, transition: 'all .15s', display: 'inline-flex', alignItems: 'center', gap: 6 }}>
                <Icon name={icono} size={12} /> {l}
              </button>
            ))}
          </div>

          <div style={{ marginBottom: 10 }}>
            <RichTextBox autoFocus html={texto} onChange={setTexto} placeholder={form.tipo === 'tarea' ? 'Descripción de la tarea...' : 'Escribe tu nota...'} />
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: form.tipo === 'tarea' ? '1fr 1fr' : '1fr', gap: 10, marginBottom: 12 }}>
            <div>
              <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 4 }}>Categoría</label>
              <select value={form.categoria} onChange={e => upd('categoria', e.target.value)}>
                {CATEGORIAS_APT.map(c => <option key={c}>{c}</option>)}
              </select>
            </div>
            {form.tipo === 'tarea' && (
              <div>
                <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 4 }}>Fecha límite</label>
                <input type="date" value={form.fechaLimite} onChange={e => upd('fechaLimite', e.target.value)} />
              </div>
            )}
          </div>

          <div style={{ display: 'flex', gap: 8 }}>
            <Btn onClick={() => setShowForm(false)} full>Cancelar</Btn>
            <Btn primary onClick={guardar} disabled={esHtmlBuit(texto)} full>
              {form.tipo === 'tarea' ? 'Añadir tarea' : 'Añadir nota'}
            </Btn>
          </div>
        </div>
      )}

      {/* Lista */}
      {mostrados.length === 0 ? (
        <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '40px 20px', textAlign: 'center', color: '#A5A5A0' }}>
          <div style={{ marginBottom: 10 }}>
            <Icon name={filtro === 'hechas' ? 'done' : filtro === 'notas' ? 'note' : 'clipboard'} size={30} style={{ color: '#C5C4BE' }} />
          </div>
          <div style={{ fontSize: 13 }}>
            {filtro === 'todo' ? 'Sin apuntes todavía' : filtro === 'pendientes' ? 'Sin tareas pendientes' : filtro === 'hechas' ? 'Sin tareas completadas' : 'Sin notas'}
          </div>
          {filtro === 'todo' && !showForm && <div style={{ marginTop: 12 }}><Btn onClick={() => setShowForm(true)}>+ Nuevo apunte</Btn></div>}
        </div>
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
          {mostrados.map(item => (
            <ApunteItem key={item.id} item={item} vencida={isVencida(item)}
              onToggleHecha={() => toggleHecha(item.id)}
              onEditar={cambios => editarApunte(item.id, cambios)}
              onAddComentario={txt => addComentario(item.id, txt)}
              onConfirmar={setConfirmacion}
              onDelComentario={comId => delComentario(item.id, comId)}
              onEliminar={() => eliminar(item.id)} />
          ))}
        </div>
      )}
      {confirmacion && <ConfirmMini titulo={confirmacion.titulo} texto={confirmacion.texto} onSi={confirmacion.onSi} onNo={() => setConfirmacion(null)} />}
    </div>
  );
}

// Tarjeta de tarea/nota con edición de texto y comentarios de seguimiento
function ApunteItem({ item, vencida, onToggleHecha, onEditar, onAddComentario, onConfirmar, onDelComentario, onEliminar }) {
  const [abierto, setAbierto] = useState(false);
  const [editando, setEditando] = useState(false);
  const [txt, setTxt, clearTxt] = useDraftState(`apunteEdit:${item.id}`, apunteEsHtml(item) ? item.texto : textoPlaAHtml(item.texto));
  const [categoriaEd, setCategoriaEd] = useState(item.categoria);
  const [fechaLimiteEd, setFechaLimiteEd] = useState(item.fechaLimite || '');
  const [coment, setComent, clearComent] = useDraftState(`apunteComent:${item.id}`, '');
  const comentarios = item.comentarios || [];

  function empezarEdicion() {
    setCategoriaEd(item.categoria);
    setFechaLimiteEd(item.fechaLimite || '');
    setEditando(true);
  }
  function guardarEdicion() {
    onEditar({ texto: sanitizarHtmlRic(txt), formato: 'html', categoria: categoriaEd, ...(item.tipo === 'tarea' ? { fechaLimite: fechaLimiteEd } : {}) });
    clearTxt();
    setEditando(false);
  }

  return (
    <div style={{ background: '#fff', border: `1px solid ${vencida ? '#F4ABAB' : '#E8E7E1'}`, borderLeft: vencida ? '3px solid #E24B4A' : '1px solid #E8E7E1', borderRadius: 10, padding: '10px 13px' }}>
      <div style={{ display: 'flex', alignItems: 'flex-start', gap: 10 }}>
        {/* Checkbox (solo tareas) */}
        {item.tipo === 'tarea' && (
          <button onClick={onToggleHecha} style={{ width: 20, height: 20, borderRadius: 5, border: `2px solid ${item.hecha ? '#52A124' : '#D4D3CE'}`, background: item.hecha ? '#52A124' : 'transparent', cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0, marginTop: 1, fontSize: 11, color: '#fff', transition: 'all .15s' }}>
            {item.hecha ? '✓' : ''}
          </button>
        )}
        {item.tipo === 'nota' && <Icon name="note" size={14} style={{ flexShrink: 0, marginTop: 1, color: '#9B9B97' }} />}

        {/* Contenido */}
        <div style={{ flex: 1, minWidth: 0 }}>
          {editando ? (
            <div style={{ marginBottom: 6 }}>
              <RichTextBox autoFocus html={txt} onChange={setTxt} />
              <div style={{ display: 'flex', gap: 8, margin: '8px 0' }}>
                <select value={categoriaEd} onChange={e => setCategoriaEd(e.target.value)} style={{ fontSize: 12 }}>
                  {CATEGORIAS_APT.map(c => <option key={c}>{c}</option>)}
                </select>
                {item.tipo === 'tarea' && (
                  <input type="date" value={fechaLimiteEd} onChange={e => setFechaLimiteEd(e.target.value)} style={{ fontSize: 12 }} />
                )}
              </div>
              <div style={{ display: 'flex', gap: 6 }}>
                <Btn sm primary disabled={esHtmlBuit(txt)} onClick={guardarEdicion}>Guardar</Btn>
                <Btn sm onClick={() => { setTxt(apunteEsHtml(item) ? item.texto : textoPlaAHtml(item.texto)); setEditando(false); }}>✕</Btn>
              </div>
            </div>
          ) : (
            <div style={{ display: 'flex', alignItems: 'flex-start', gap: 6, marginBottom: 5 }}>
              <div style={{ flex: 1, fontSize: 13, color: item.hecha ? '#A5A5A0' : '#18180F', textDecoration: item.hecha ? 'line-through' : 'none', lineHeight: 1.4, whiteSpace: 'pre-wrap' }}>
                {apunteEsHtml(item) ? <span dangerouslySetInnerHTML={{ __html: sanitizarHtmlRic(item.texto) }} /> : item.texto}
              </div>
              <button onClick={empezarEdicion} title="Editar" style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#C4C3BE', padding: '0 2px', flexShrink: 0, marginTop: 1, display: 'inline-flex' }}>✏️</button>
            </div>
          )}
          <div style={{ display: 'flex', gap: 6, alignItems: 'center', flexWrap: 'wrap' }}>
            <span style={{ fontSize: 11, padding: '1px 7px', borderRadius: 20, background: '#F0EFEA', color: '#6B6B66' }}>{item.categoria}</span>
            {item.tipo === 'tarea' && item.fechaLimite && (
              <span style={{ fontSize: 11, color: vencida ? '#8A1F1F' : '#A5A5A0', fontWeight: vencida ? 500 : 400, display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                <Icon name={vencida ? 'warning' : 'calendar'} size={10} />{vencida ? ' Vencida · ' : ' '}{fmtDate(item.fechaLimite)}
              </span>
            )}
            {item.tipo === 'nota' && <span style={{ fontSize: 11, color: '#A5A5A0' }}>{fmtShort(item.creadaEn)}</span>}
            <button onClick={() => setAbierto(v => !v)} style={{ marginLeft: 'auto', background: 'none', border: 'none', cursor: 'pointer', fontSize: 11, color: '#6B6B66', display: 'flex', alignItems: 'center', gap: 3 }}>
              <Icon name="comment" size={11} /> {comentarios.length > 0 ? comentarios.length : ''} {abierto ? '▲' : '▼'}
            </button>
          </div>
        </div>

        {/* Eliminar */}
        <button onClick={() => onConfirmar({ titulo: item.tipo === 'tarea' ? 'Eliminar tarea' : 'Eliminar nota', texto: 'Esta acción no se puede deshacer.', onSi: () => { onEliminar(); onConfirmar(null); } })} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 16, padding: '0 2px', lineHeight: 1, flexShrink: 0 }}>×</button>
      </div>

      {/* Comentarios de seguimiento */}
      {abierto && (
        <div className="fade" style={{ marginTop: 10, paddingTop: 10, borderTop: '1px solid #F2F1ED' }}>
          {comentarios.map(c => (
            <div key={c.id} style={{ display: 'flex', gap: 8, alignItems: 'flex-start', padding: '6px 0', borderBottom: '1px solid #F5F4F0' }}>
              <span style={{ fontSize: 11, color: '#A5A5A0', whiteSpace: 'nowrap', paddingTop: 1, minWidth: 40 }}>{fmtShort(c.creadaEn)}</span>
              <span style={{ flex: 1, fontSize: 13, color: '#18180F', lineHeight: 1.45 }}>{c.texto}</span>
              <button onClick={() => onConfirmar({ titulo: 'Eliminar comentario', texto: 'Vas a eliminar este comentario de seguimiento.', onSi: () => { onDelComentario(c.id); onConfirmar(null); } })} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 14, lineHeight: 1 }}>×</button>
            </div>
          ))}
          <div style={{ display: 'flex', gap: 6, marginTop: 8 }}>
            <input placeholder="Añadir seguimiento..." value={coment} onChange={e => setComent(e.target.value)} onKeyDown={e => { if (e.key === 'Enter' && coment.trim()) { onAddComentario(coment); clearComent(); } }} style={{ flex: 1, fontSize: 12 }} />
            <Btn sm primary disabled={!coment.trim()} onClick={() => { onAddComentario(coment); clearComent(); }}>Añadir</Btn>
          </div>
        </div>
      )}
    </div>
  );
}

// ─── MÓDULO: Ensayos (importación desde Presto) ───────────────────────────────

// Lee el Excel de Presto y agrupa partidas por capítulo, extrayendo líneas de medición
function parseExcelEnsayos(uint8) {
  const wb = XLSX.read(uint8, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

  const capitulos = [];
  let capActual = null;
  let ensActual = null;

  for (const row of rows) {
    const cod     = row[0];   // A · Código
    const nat     = row[1];   // B · Naturaleza
    const ud      = row[2];   // C · Unidad
    const resumen = row[3];   // D · Resumen
    const coment  = row[4];   // E · Comentario (línea de medición)
    const cantLin = row[9];   // J · Cantidad de la línea
    const canPres = row[10];  // K · CanPres (total partida)

    if (nat === 'Capítulo') {
      ensActual = null;
      if (resumen && String(resumen).trim().toUpperCase() !== 'NOTA') {
        capActual = { codigo: String(cod || ''), nombre: String(resumen).trim(), ensayos: [] };
        capitulos.push(capActual);
      } else capActual = null;
    } else if (nat === 'Partida' && capActual) {
      if (resumen && String(resumen).trim().toUpperCase() !== 'NOTA') {
        ensActual = {
          id: uid(),
          codigo: String(cod || ''),
          nombre: String(resumen).trim(),
          unidad: ud ? String(ud).trim() : '',
          cantidad: Number(canPres) || 0,
          _lineas: [],
        };
        capActual.ensayos.push(ensActual);
      } else ensActual = null;
    } else if (ensActual) {
      const esTotal = (resumen && String(resumen).startsWith('Total')) || (row[9] && String(row[9]).startsWith('Total'));
      if (coment && String(coment).trim() && !esTotal) {
        ensActual._lineas.push({ nombre: String(coment).trim(), cantidad: Number(cantLin) || 0 });
      }
    }
  }

  // Post-proceso: decidir unidades con nombre vs criterio único
  for (const cap of capitulos) {
    for (const ens of cap.ensayos) {
      const lineas = ens._lineas || [];
      const conCantidad = lineas.filter(l => l.cantidad >= 1);
      const notas       = lineas.filter(l => l.cantidad < 1);

      if (conCantidad.length >= 2) {
        // Unidades con nombre: se desglosa cada línea según su cantidad
        ens.unidades = [];
        conCantidad.forEach(l => {
          const n = Math.max(1, Math.round(l.cantidad));
          if (n === 1) {
            ens.unidades.push({ id: uid(), nombre: l.nombre, marca: null });
          } else {
            for (let i = 1; i <= n; i++) {
              ens.unidades.push({ id: uid(), nombre: `${l.nombre} (${i}/${n})`, marca: null });
            }
          }
        });
        ens.criterio = notas.map(n => n.nombre).join(' · ');
        ens.registros = [];
      } else {
        // Criterio único: contador de ejecutadas + actas adjuntas
        ens.unidades = [];
        ens.criterio = lineas.map(l => l.nombre).join(' · ');
        ens.ejecutadas = 0;
        ens.registros = [];
      }
      delete ens._lineas;
    }
  }
  return capitulos.filter(c => c.ensayos.length > 0);
}

// Progreso de un ensayo según su modo
function ensayoProgreso(ens) {
  if (ens.unidades && ens.unidades.length > 0) {
    return { modo: 'named', hechas: ens.unidades.filter(u => u.marca).length, total: ens.unidades.length };
  }
  return { modo: 'criterio', hechas: ens.ejecutadas || 0, total: ens.cantidad };
}

// Abre selector y lee el Excel como arrayBuffer
function importarExcel(cb) {
  const inp = document.createElement('input');
  inp.type = 'file'; inp.accept = '.xlsx,.xls';
  inp.style.position = 'fixed'; inp.style.left = '-9999px';
  document.body.appendChild(inp);
  inp.onchange = e => {
    const f = e.target.files[0];
    if (!f) return;
    const r = new FileReader();
    r.onload = ev => {
      try {
        const data = new Uint8Array(ev.target.result);
        const caps = parseExcelEnsayos(data);
        if (caps.length === 0) { alert('No se encontraron ensayos en el Excel. ¿Es un export de presupuesto de Presto?'); }
        else cb(caps, f.name);
      } catch (err) {
        alert('No se pudo leer el Excel: ' + err.message);
      }
      setTimeout(() => { if (inp.parentNode) document.body.removeChild(inp); }, 100);
    };
    r.readAsArrayBuffer(f);
  };
  inp.click();
}

const RESULTADOS = {
  apto:    { label: 'Apto',     bg: '#E8F5E0', color: '#2D5E10' },
  no_apto: { label: 'No apto',  bg: '#FDECEC', color: '#8A1F1F' },
  info:    { label: 'Sin valoración', bg: '#EEEDE7', color: '#52524E' },
};

function ModuloEnsayos({ obra, onSave }) {
  const datos = obra.ensayos || null;
  const [expandido, setExpandido] = useState(null);   // capítulo abierto
  const [ensayoActivo, setEnsayoActivo] = useState(null); // ensayo abierto para registros
  const [preview, setPreview] = useState(null);
  const [pendiente, setPendiente] = useState(null);   // import a confirmar { capitulos, nombre }

  function onImportar(capitulos, nombre) {
    if (datos) {
      // Ya hay datos: pedir confirmación con modal propio (window.confirm no funciona en iframe)
      setPendiente({ capitulos, nombre });
    } else {
      guardarImport(capitulos, nombre);
    }
  }

  function guardarImport(capitulos, nombre) {
    onSave({ ...obra, ensayos: { archivoNombre: nombre, importadoEn: now(), capitulos } });
    setExpandido(null); setEnsayoActivo(null); setPendiente(null);
  }

  function actualizarEnsayo(capIdx, ensId, mut) {
    const capitulos = datos.capitulos.map((c, i) => {
      if (i !== capIdx) return c;
      return { ...c, ensayos: c.ensayos.map(e => e.id === ensId ? mut(e) : e) };
    });
    onSave({ ...obra, ensayos: { ...datos, capitulos } });
  }

  // Estado vacío — importar
  if (!datos) {
    return (
      <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '48px 24px', textAlign: 'center', display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 14 }}>
        <div style={{ width: 56, height: 56, borderRadius: 16, background: '#1C1C1A', display: 'flex', alignItems: 'center', justifyContent: 'center' }}><Icon name="flask" size={26} style={{ color: '#F2F1ED' }} /></div>
        <div>
          <div style={{ fontSize: 16, fontWeight: 600, marginBottom: 6 }}>Importar ensayos desde Presto</div>
          <div style={{ fontSize: 13, color: '#9B9B97', maxWidth: 420, lineHeight: 1.5 }}>
            Carga el Excel exportado del presupuesto de Presto. La app reconocerá los capítulos y creará la lista de ensayos automáticamente.
          </div>
        </div>
        <Btn primary onClick={() => importarExcel(onImportar)}><Icon name="folder" size={13} /> Cargar Excel de Presto</Btn>
      </div>
    );
  }

  const totalEnsayos = datos.capitulos.reduce((s, c) => s + c.ensayos.length, 0);
  const totalEjecutados = datos.capitulos.reduce((s, c) => s + c.ensayos.filter(e => ensayoProgreso(e).hechas > 0).length, 0);
  const ensayoAbierto = (() => {
    for (let ci = 0; ci < datos.capitulos.length; ci++) {
      const e = datos.capitulos[ci].ensayos.find(x => x.id === ensayoActivo);
      if (e) return { capIdx: ci, ensayo: e };
    }
    return null;
  })();

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>

      {/* Cabecera */}
      <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
        <div style={{ flex: 1, minWidth: 200 }}>
          <div style={{ fontSize: 13, fontWeight: 500 }}>{totalEjecutados}/{totalEnsayos} ensayos iniciados</div>
          <div style={{ fontSize: 11, color: '#9B9B97', marginTop: 1, display: 'flex', alignItems: 'center', gap: 4 }}><Icon name="doc" size={11} /> {datos.archivoNombre} · importado {fmtShort(datos.importadoEn)}</div>
        </div>
        <button onClick={() => importarExcel(onImportar)} style={{ fontSize: 12, color: '#6B6B66', background: '#fff', border: '1px solid #E0DFD9', borderRadius: 8, padding: '6px 11px', cursor: 'pointer' }}>Reimportar</button>
      </div>

      {/* Detalle de ensayo abierto */}
      {ensayoAbierto ? (
        <DetalleEnsayo
          ensayo={ensayoAbierto.ensayo}
          onClose={() => setEnsayoActivo(null)}
          onPreview={setPreview}
          onUpdate={(mut) => actualizarEnsayo(ensayoAbierto.capIdx, ensayoAbierto.ensayo.id, mut)}
        />
      ) : (
        /* Lista de capítulos */
        <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
          {datos.capitulos.map((cap, capIdx) => {
            const ejec = cap.ensayos.filter(e => ensayoProgreso(e).hechas > 0).length;
            const abierto = expandido === cap.codigo;
            return (
              <div key={cap.codigo} style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 11, overflow: 'hidden' }}>
                {/* Cabecera capítulo */}
                <div onClick={() => setExpandido(abierto ? null : cap.codigo)} style={{ padding: '12px 15px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: 10 }}>
                  <span style={{ fontSize: 11, fontWeight: 600, color: '#A5A5A0', minWidth: 24 }}>{cap.codigo}</span>
                  <div style={{ flex: 1, fontSize: 14, fontWeight: 600, color: '#141412' }}>{cap.nombre}</div>
                  <span style={{ fontSize: 11, padding: '2px 9px', borderRadius: 20, background: ejec === cap.ensayos.length ? '#E8F5E0' : '#F0EFEA', color: ejec === cap.ensayos.length ? '#2D5E10' : '#6B6B66', fontWeight: 500 }}>
                    {ejec}/{cap.ensayos.length}
                  </span>
                  <span style={{ fontSize: 11, color: '#A5A5A0' }}>{abierto ? '▲' : '▼'}</span>
                </div>

                {/* Ensayos del capítulo */}
                {abierto && (
                  <div style={{ borderTop: '1px solid #F2F1ED' }}>
                    {cap.ensayos.map(ens => {
                      const p = ensayoProgreso(ens);
                      const completo = p.total > 0 && p.hechas >= p.total;
                      const etiqueta = p.modo === 'named'
                        ? (p.hechas > 0 ? `${p.hechas}/${p.total} ud.` : `${p.total} ud. · Pendiente`)
                        : (p.hechas > 0 ? `${p.hechas}/${p.total}` : 'Pendiente');
                      return (
                        <div key={ens.id} onClick={() => setEnsayoActivo(ens.id)} className="hov-row" style={{ padding: '10px 15px', borderTop: '1px solid #F7F6F2', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: 10 }}>
                          <div style={{ flex: 1, minWidth: 0 }}>
                            <div style={{ fontSize: 13, color: '#141412', lineHeight: 1.35 }}>{ens.nombre}</div>
                            <div style={{ fontSize: 11, color: '#A5A5A0', marginTop: 2 }}>{ens.codigo} · {ens.cantidad} {ens.unidad}{p.modo === 'named' ? ' · por unidades' : ''}</div>
                          </div>
                          <span style={{ fontSize: 11, padding: '2px 9px', borderRadius: 20, whiteSpace: 'nowrap', background: completo ? '#E8F5E0' : p.hechas > 0 ? '#FEF3DB' : '#F0EFEA', color: completo ? '#2D5E10' : p.hechas > 0 ? '#7C4A00' : '#9B9B97', fontWeight: 500 }}>
                            {etiqueta}
                          </span>
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}

      {/* Lightbox */}
      {preview && (
        <div onClick={() => setPreview(null)} style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.85)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 2000, padding: 30, cursor: 'zoom-out' }}>
          <img src={fotoSrc(preview)} alt={preview.nombre} style={{ maxWidth: '100%', maxHeight: '100%', objectFit: 'contain', borderRadius: 6 }} />
          <button onClick={() => setPreview(null)} style={{ position: 'absolute', top: 20, right: 24, background: 'rgba(255,255,255,0.15)', border: 'none', color: '#fff', fontSize: 24, width: 40, height: 40, borderRadius: '50%', cursor: 'pointer', lineHeight: 1 }}>×</button>
        </div>
      )}

      {/* Confirmación de reimportación */}
      {pendiente && (
        <div style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.2)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000, backdropFilter: 'blur(3px)' }} onClick={e => { if (e.target === e.currentTarget) setPendiente(null); }}>
          <div className="fade" style={{ background: '#fff', borderRadius: 14, width: 420, maxWidth: '95vw', border: '1px solid #E0DFD9', boxShadow: '0 24px 64px rgba(0,0,0,.14)', padding: '20px' }}>
            <div style={{ fontSize: 15, fontWeight: 600, marginBottom: 8 }}>Reemplazar ensayos</div>
            <div style={{ fontSize: 13, color: '#52524E', lineHeight: 1.5, marginBottom: 18 }}>
              Ya hay ensayos importados. Al cargar <strong>{pendiente.nombre}</strong> se reemplazará la lista actual y se perderán los registros y unidades marcadas. ¿Continuar?
            </div>
            <div style={{ display: 'flex', gap: 8 }}>
              <Btn onClick={() => setPendiente(null)} full>Cancelar</Btn>
              <Btn danger full onClick={() => guardarImport(pendiente.capitulos, pendiente.nombre)}>Reemplazar</Btn>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
function DetalleEnsayo({ ensayo, onClose, onUpdate, onPreview }) {
  const esNamed = (ensayo.unidades || []).length > 0;
  const p = ensayoProgreso(ensayo);

  return (
    <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, overflow: 'hidden' }}>
      {/* Header */}
      <div style={{ padding: '13px 16px', borderBottom: '1px solid #ECEAE4', display: 'flex', alignItems: 'flex-start', gap: 10 }}>
        <button onClick={onClose} style={{ background: 'none', border: 'none', cursor: 'pointer', fontSize: 13, color: '#6B6B66', padding: 0, whiteSpace: 'nowrap' }}>← Volver</button>
        <div style={{ flex: 1 }}>
          <div style={{ fontSize: 14, fontWeight: 600 }}>{ensayo.nombre}</div>
          <div style={{ fontSize: 12, color: '#9B9B97', marginTop: 2 }}>
            {ensayo.codigo} · {ensayo.cantidad} {ensayo.unidad}
            {esNamed ? ` · ${p.hechas}/${p.total} unidades ejecutadas` : ` · ${p.hechas}/${p.total} ejecutadas`}
          </div>
        </div>
      </div>

      <div style={{ padding: '14px 16px' }}>
        {/* Criterio de medición */}
        {ensayo.criterio && (
          <div style={{ background: '#F0F4FA', border: '1px solid #D3E2F5', borderRadius: 9, padding: '9px 12px', marginBottom: 14, display: 'flex', gap: 8 }}>
            <Icon name="ruler" size={13} style={{ color: '#0C447C', flexShrink: 0 }} />
            <div>
              <div style={{ fontSize: 10, color: '#0C447C', textTransform: 'uppercase', letterSpacing: '0.06em', fontWeight: 600, marginBottom: 2 }}>Criterio de medición</div>
              <div style={{ fontSize: 12, color: '#1A3A5C', lineHeight: 1.45 }}>{ensayo.criterio}</div>
            </div>
          </div>
        )}

        {esNamed
          ? <UnidadesNombradas ensayo={ensayo} onUpdate={onUpdate} onPreview={onPreview} />
          : <RegistrosLibres ensayo={ensayo} onUpdate={onUpdate} onPreview={onPreview} />
        }
      </div>
    </div>
  );
}

// ── Modo A: unidades con nombre (marcar cada una) ─────────────────────────────
function UnidadesNombradas({ ensayo, onUpdate, onPreview }) {
  const [editId,     setEditId]     = useState(null);
  const [resultado,  setResultado]  = useState('apto');
  const [comentario, setComentario] = useState('');
  const [adjuntos,   setAdjuntos]   = useState([]);

  function abrir(u) {
    setEditId(u.id);
    setResultado(u.marca?.resultado || 'apto');
    const draft = llegirEsborrany(`ensUnitComent:${u.id}`);
    setComentario(draft !== null ? draft : (u.marca?.comentario || ''));
    setAdjuntos(u.marca?.adjuntos || []);
  }
  function canviarComentari(v) {
    setComentario(v);
    desarEsborrany(`ensUnitComent:${editId}`, v);
  }
  function guardar() {
    const marca = { resultado, comentario: comentario.trim(), adjuntos, fecha: now() };
    onUpdate(e => ({ ...e, unidades: e.unidades.map(u => u.id === editId ? { ...u, marca } : u) }));
    esborrarEsborrany(`ensUnitComent:${editId}`);
    setEditId(null);
  }
  function quitar(id) {
    onUpdate(e => ({ ...e, unidades: e.unidades.map(u => u.id === id ? { ...u, marca: null } : u) }));
    setEditId(null);
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 7 }}>
      {ensayo.unidades.map(u => {
        const res = u.marca ? (RESULTADOS[u.marca.resultado] || RESULTADOS.info) : null;
        const editando = editId === u.id;
        return (
          <div key={u.id} style={{ border: `1px solid ${editando ? '#C5C4BE' : '#E8E7E1'}`, borderRadius: 9, overflow: 'hidden' }}>
            {/* Fila unidad */}
            <div onClick={() => editando ? setEditId(null) : abrir(u)} style={{ padding: '10px 12px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: 10, background: u.marca ? '#FAFCF9' : '#fff' }}>
              <div style={{ width: 24, height: 24, borderRadius: 6, flexShrink: 0, display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 12, fontWeight: 700, background: u.marca ? (u.marca.resultado === 'no_apto' ? '#FDECEC' : u.marca.resultado === 'apto' ? '#E8F5E0' : '#EEEDE7') : '#F0EFEA', color: u.marca ? (u.marca.resultado === 'no_apto' ? '#8A1F1F' : u.marca.resultado === 'apto' ? '#2D5E10' : '#52524E') : '#C5C4BE' }}>
                {u.marca ? (u.marca.resultado === 'no_apto' ? '✕' : '✓') : '○'}
              </div>
              <span style={{ flex: 1, fontSize: 13, fontWeight: 500, color: '#141412' }}>{u.nombre}</span>
              {u.marca && <Pill label={res.label} bg={res.bg} color={res.color} />}
              {u.marca?.adjuntos?.length > 0 && <span style={{ fontSize: 11, color: '#A5A5A0', display: 'inline-flex', alignItems: 'center', gap: 3 }}><Icon name="attach" size={10} /> {u.marca.adjuntos.length}</span>}
            </div>

            {/* Editor inline */}
            {editando && (
              <div className="fade" style={{ padding: '12px', borderTop: '1px solid #ECEAE4', background: '#F9F8F5' }}>
                <div style={{ display: 'flex', gap: 6, marginBottom: 10 }}>
                  {Object.entries(RESULTADOS).map(([k, v]) => (
                    <button key={k} onClick={() => setResultado(k)} style={{ padding: '6px 12px', borderRadius: 20, border: `1.5px solid ${resultado === k ? v.color : '#E0DFD9'}`, background: resultado === k ? v.bg : 'transparent', color: resultado === k ? v.color : '#6B6B66', fontSize: 12, cursor: 'pointer', fontWeight: resultado === k ? 600 : 400 }}>{v.label}</button>
                  ))}
                </div>
                <TA placeholder="Comentario, nº de acta, observaciones..." value={comentario} onChange={e => canviarComentari(e.target.value)} style={{ marginBottom: 8, minHeight: 48 }} />
                {adjuntos.length > 0 && (
                  <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginBottom: 8 }}>
                    {adjuntos.map(a => (
                      <div key={a.id} style={{ position: 'relative' }}>
                        {a.tipo === 'imagen'
                          ? <img src={fotoSrc(a)} alt="" onClick={() => onPreview(a)} style={{ width: 60, height: 48, objectFit: 'cover', borderRadius: 6, border: '1px solid #E0DFD9', cursor: 'zoom-in' }} />
                          : <div style={{ fontSize: 11, padding: '4px 8px', background: '#fff', border: '1px solid #E0DFD9', borderRadius: 6, display: 'inline-flex', alignItems: 'center', gap: 5 }}><Icon name="doc" size={12} /> {a.nombre}</div>}
                        <button onClick={() => setAdjuntos(p => p.filter(x => x.id !== a.id))} style={{ position: 'absolute', top: -4, right: -4, width: 14, height: 14, borderRadius: '50%', background: '#8A1F1F', color: '#fff', border: 'none', cursor: 'pointer', fontSize: 9 }}>×</button>
                      </div>
                    ))}
                  </div>
                )}
                <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
                  <button onClick={() => pickFiles('image/*,.pdf,.doc,.docx', f => setAdjuntos(p => [...p, f]), obraId)} style={{ padding: '7px 12px', borderRadius: 8, border: '1px solid #E0DFD9', background: '#fff', cursor: 'pointer', fontSize: 13, whiteSpace: 'nowrap', display: 'inline-flex', alignItems: 'center', gap: 5 }}><Icon name="attach" size={13} /> Adjuntar</button>
                  {u.marca && <Btn danger onClick={() => quitar(u.id)}>Desmarcar</Btn>}
                  <div style={{ flex: 1 }} />
                  <Btn onClick={() => setEditId(null)}>Cancelar</Btn>
                  <Btn primary onClick={guardar}>Guardar</Btn>
                </div>
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}

// ── Modo B: criterio único (contador + actas, p.ej. probetas) ─────────────────
function RegistrosLibres({ ensayo, onUpdate, onPreview }) {
  const [show, setShow]               = useState(false);
  const [resultado, setResultado]     = useState('apto');
  const [comentario, setComentario, clearComentario] = useDraftState(`ensRegistreNou:${ensayo.id}`, '');
  const [adjuntos, setAdjuntos]       = useState([]);
  const [confirmacion, setConfirmacion] = useState(null);
  const registros = ensayo.registros || [];
  const ejecutadas = ensayo.ejecutadas || 0;
  const cantidad = ensayo.cantidad || 0;

  function setEjec(v) {
    const n = Math.max(0, Math.min(cantidad || 99999, v));
    onUpdate(e => ({ ...e, ejecutadas: n }));
  }

  function guardar() {
    const reg = { id: uid(), fecha: now(), resultado, comentario: comentario.trim(), adjuntos };
    onUpdate(e => ({ ...e, registros: [...(e.registros || []), reg] }));
    setResultado('apto'); clearComentario(); setAdjuntos([]); setShow(false);
  }
  function borrar(rid) {
    onUpdate(e => ({ ...e, registros: (e.registros || []).filter(r => r.id !== rid) }));
  }

  const pct = cantidad > 0 ? Math.round(ejecutadas / cantidad * 100) : 0;

  return (
    <div>
      {/* Contador de ejecutadas */}
      <div style={{ background: '#F9F8F5', borderRadius: 10, padding: '14px', marginBottom: 14 }}>
        <div style={{ fontSize: 11, color: '#A5A5A0', textTransform: 'uppercase', letterSpacing: '0.08em', marginBottom: 10 }}>Ensayos ejecutados</div>
        <div style={{ display: 'flex', alignItems: 'center', gap: 12 }}>
          <button onClick={() => setEjec(ejecutadas - 1)} style={{ width: 36, height: 36, borderRadius: 9, border: '1.5px solid #E0DFD9', background: '#fff', cursor: 'pointer', fontSize: 18, color: '#52524E', flexShrink: 0 }}>−</button>
          <div style={{ display: 'flex', alignItems: 'baseline', gap: 5 }}>
            <input type="number" value={ejecutadas} onChange={e => setEjec(parseInt(e.target.value) || 0)} style={{ width: 70, textAlign: 'center', fontSize: 22, fontWeight: 700, padding: '4px', border: '1px solid #E0DFD9' }} />
            <span style={{ fontSize: 15, color: '#9B9B97' }}>/ {cantidad}</span>
          </div>
          <button onClick={() => setEjec(ejecutadas + 1)} style={{ width: 36, height: 36, borderRadius: 9, border: '1.5px solid #E0DFD9', background: '#fff', cursor: 'pointer', fontSize: 18, color: '#52524E', flexShrink: 0 }}>+</button>
          <div style={{ flex: 1, marginLeft: 6 }}>
            <div style={{ height: 6, background: '#ECEAE4', borderRadius: 3 }}>
              <div style={{ width: pct + '%', height: 6, borderRadius: 3, background: pct >= 100 ? '#52A124' : '#D48A0C', transition: 'width .3s' }} />
            </div>
            <div style={{ fontSize: 11, color: '#A5A5A0', marginTop: 4, textAlign: 'right' }}>{pct}%</div>
          </div>
        </div>
      </div>

      {/* Actas adjuntas */}
      <div style={{ fontSize: 11, textTransform: 'uppercase', letterSpacing: '0.08em', color: '#A5A5A0', marginBottom: 10 }}>
        Actas y registros {registros.length > 0 && `(${registros.length})`}
      </div>

      {registros.length > 0 && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 8, marginBottom: 12 }}>
          {registros.slice().reverse().map(r => {
            const res = RESULTADOS[r.resultado] || RESULTADOS.info;
            return (
              <div key={r.id} style={{ background: '#FAFAF8', border: '1px solid #E8E7E1', borderRadius: 9, padding: '10px 12px' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: r.comentario || r.adjuntos?.length ? 7 : 0 }}>
                  <span style={{ fontSize: 11, color: '#A5A5A0' }}>{fmtDate(r.fecha)}</span>
                  <Pill label={res.label} bg={res.bg} color={res.color} />
                  <button onClick={() => setConfirmacion({ titulo: 'Eliminar registro', texto: 'Vas a eliminar este registro de ensayo. Esta acción no se puede deshacer.', onSi: () => { borrar(r.id); setConfirmacion(null); } })} style={{ marginLeft: 'auto', background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 15, lineHeight: 1 }}>×</button>
                </div>
                {r.comentario && <div style={{ fontSize: 13, lineHeight: 1.5, marginBottom: r.adjuntos?.length ? 8 : 0 }}>{r.comentario}</div>}
                {r.adjuntos?.length > 0 && (
                  <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                    {r.adjuntos.map(a => a.tipo === 'imagen'
                      ? <img key={a.id} src={fotoSrc(a)} alt={a.nombre} onClick={() => onPreview(a)} style={{ width: 120, height: 92, objectFit: 'cover', borderRadius: 8, border: '1px solid #E0DFD9', cursor: 'zoom-in' }} />
                      : <a key={a.id} href={fotoSrc(a)} download={a.nombre} style={{ display: 'inline-flex', alignItems: 'center', gap: 4, fontSize: 12, padding: '4px 9px', borderRadius: 7, background: '#F5F4F0', border: '1px solid #E0DFD9', color: '#18180F', textDecoration: 'none' }}><Icon name="doc" size={12} /> {a.nombre}</a>
                    )}
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}

      {show ? (
        <div style={{ background: '#F9F8F5', borderRadius: 10, padding: '12px 14px' }}>
          <div style={{ fontSize: 11, color: '#A5A5A0', textTransform: 'uppercase', letterSpacing: '0.08em', marginBottom: 8 }}>Nueva acta / registro</div>
          <div style={{ display: 'flex', gap: 6, marginBottom: 10 }}>
            {Object.entries(RESULTADOS).map(([k, v]) => (
              <button key={k} onClick={() => setResultado(k)} style={{ padding: '6px 12px', borderRadius: 20, border: `1.5px solid ${resultado === k ? v.color : '#E0DFD9'}`, background: resultado === k ? v.bg : 'transparent', color: resultado === k ? v.color : '#6B6B66', fontSize: 12, cursor: 'pointer', fontWeight: resultado === k ? 600 : 400 }}>{v.label}</button>
            ))}
          </div>
          <TA placeholder="Nº de acta, laboratorio, observaciones..." value={comentario} onChange={e => setComentario(e.target.value)} style={{ marginBottom: 8, minHeight: 56 }} />
          {adjuntos.length > 0 && (
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginBottom: 8 }}>
              {adjuntos.map(a => (
                <div key={a.id} style={{ position: 'relative' }}>
                  {a.tipo === 'imagen'
                    ? <img src={fotoSrc(a)} alt="" onClick={() => onPreview(a)} style={{ width: 60, height: 48, objectFit: 'cover', borderRadius: 6, border: '1px solid #E0DFD9', cursor: 'zoom-in' }} />
                    : <div style={{ fontSize: 11, padding: '4px 8px', background: '#fff', border: '1px solid #E0DFD9', borderRadius: 6, display: 'inline-flex', alignItems: 'center', gap: 5 }}><Icon name="doc" size={12} /> {a.nombre}</div>}
                  <button onClick={() => setAdjuntos(p => p.filter(x => x.id !== a.id))} style={{ position: 'absolute', top: -4, right: -4, width: 14, height: 14, borderRadius: '50%', background: '#8A1F1F', color: '#fff', border: 'none', cursor: 'pointer', fontSize: 9 }}>×</button>
                </div>
              ))}
            </div>
          )}
          <div style={{ display: 'flex', gap: 8 }}>
            <button onClick={() => pickFiles('image/*,.pdf,.doc,.docx', f => setAdjuntos(p => [...p, f]), obraId)} style={{ padding: '7px 12px', borderRadius: 8, border: '1px solid #E0DFD9', background: '#fff', cursor: 'pointer', fontSize: 13, whiteSpace: 'nowrap', display: 'inline-flex', alignItems: 'center', gap: 5 }}><Icon name="attach" size={13} /> Adjuntar acta</button>
            <Btn onClick={() => setShow(false)} full>Cancelar</Btn>
            <Btn primary full onClick={guardar}>Guardar</Btn>
          </div>
        </div>
      ) : (
        <Btn onClick={() => setShow(true)} full>+ Adjuntar acta / registro</Btn>
      )}
      {confirmacion && <ConfirmMini titulo={confirmacion.titulo} texto={confirmacion.texto} onSi={confirmacion.onSi} onNo={() => setConfirmacion(null)} />}
    </div>
  );
}

// ─── MÓDULO: Control de calidad ───────────────────────────────────────────────// ─── MÓDULO: Control de calidad ───────────────────────────────────────────────// ─── MÓDULO: Control de calidad ───────────────────────────────────────────────

// Tabla de lotificación — Código Estructural (oct 2025), control estadístico Modalidad 1
const TIPOS_ELEMENTO = {
  cim_grande: {
    label: 'Cimentaciones > 200 m³',
    desc: 'Volumen vertido de forma continua',
    volumen: null, superficie: null, tiempo: 1, formulaN: true,
  },
  cim_superficial: {
    label: 'Cimentaciones superficiales < 200 m³',
    desc: 'Zapatas, losas de cimentación',
    volumen: 100, superficie: null, tiempo: 1, formulaN: false,
  },
  flexion: {
    label: 'Vigas, forjados, soleras (flexión)',
    desc: 'Elementos trabajando a flexión',
    volumen: 100, superficie: 1000, tiempo: 2, formulaN: false,
  },
  pilares: {
    label: 'Pilares y muros portantes',
    desc: 'Elementos comprimidos de edificación',
    volumen: 100, superficie: 500, tiempo: 2, formulaN: false,
  },
};

// El fck ya va codificado en la designación (p.ej. "HA-25/B/20/XC2" → fck 25),
// así que no hace falta volver a escribirlo: se deriva automáticamente.
function fckDesdeDesignacion(designacion) {
  const m = (designacion || '').match(/H[AM]-(\d{2,3})/i);
  return m ? m[1] : '';
}

// N mínim d'amassades per lot — Taula 86.5.4.2 EHE-08 (el Código Estructural manté
// aquesta mateixa metodologia de control estadístic Modalitat 1). Tres trams segons
// fck, no dos: entre 35 i 50 N/mm² el mínim sense distintiu és 4, no 3. El tall normatiu
// és fck > 50 (estricte), no fck >= 50.
function nMinimoAmasadas(fck, conDOR) {
  const f = parseFloat(fck) || 0;
  if (f > 50)  return conDOR ? 2 : 6;
  if (f >= 35) return conDOR ? 1 : 4;
  return conDOR ? 1 : 3;
}

// Calcula la lotificación completa de un elemento según el CE
function calcularLotificacion(tipo, volumen, superficie, conDOR, fck) {
  const t = TIPOS_ELEMENTO[tipo];
  const V = parseFloat(volumen) || 0;
  const S = parseFloat(superficie) || 0;
  const N0 = nMinimoAmasadas(fck, conDOR);

  // Cimentaciones grandes: 1 lote, N por fórmula sobre volumen (N0 actúa de piso mínimo)
  if (t.formulaN) {
    const N = conDOR ? Math.max(Math.ceil(V / 105), N0) : Math.max(Math.ceil(V / 35), N0);
    return {
      numLotes: 1,
      seriesPorLote: N,
      totalSeries: N,
      motivo: `Volumen continuo · N ${conDOR ? '≥ V/105' : '≥ V/35'}`,
    };
  }

  // Resto: nº de lotes = límite más restrictivo entre volumen y superficie
  const lotesVol = t.volumen ? Math.ceil(V / t.volumen) : 1;
  const lotesSup = t.superficie ? Math.ceil(S / t.superficie) : 1;
  const numLotes = Math.max(lotesVol, lotesSup, 1);
  const N = N0;

  let motivo;
  if (t.superficie && lotesSup >= lotesVol) motivo = `Manda superficie (${lotesSup} lote${lotesSup > 1 ? 's' : ''} por ${t.superficie} m²)`;
  else motivo = `Manda volumen (${lotesVol} lote${lotesVol > 1 ? 's' : ''} por ${t.volumen} m³)`;
  if (N > (conDOR ? 1 : 3)) motivo += ` · N≥${N} según fck/distintivo`;

  return { numLotes, seriesPorLote: N, totalSeries: numLotes * N, motivo };
}

// ── Control de hormigón dividido por edificios (bloques) ──────────────────────
// Per defecte una obra es tracta com una sola estructura (`hormigonModo: 'unico'`,
// el comportament de sempre). En obres grans amb blocs independents es pot passar a
// `'bloques'`: cada bloc (edifici) té numeració LC pròpia des de 1 i el seu informe
// PDF complet. Els dos camps viuen a nivell d'OBRA (`hormigonModo`, `hormigonBloques`)
// i cada element de `obra.lotes` guarda el seu `bloqueId`.
const CODIS_BLOQUE = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';

function esModoBloques(obra) {
  return obra?.hormigonModo === 'bloques';
}

function bloquesObra(obra) {
  return Array.isArray(obra?.hormigonBloques) ? obra.hormigonBloques : [];
}

function bloquePorId(obra, bloqueId) {
  return bloqueId ? bloquesObra(obra).find(b => b.id === bloqueId) || null : null;
}

// Primer codi curt lliure (A, B, C…; si s'esgota l'abecedari, A2, B2…)
function codiBloqueLibre(bloques) {
  const usados = new Set((bloques || []).map(b => (b.codi || '').toUpperCase()));
  for (const c of CODIS_BLOQUE) if (!usados.has(c)) return c;
  for (let n = 2; n < 100; n++) for (const c of CODIS_BLOQUE) if (!usados.has(c + n)) return c + n;
  return 'X';
}

// Referència visible de l'element: "LC3" en mode únic, "A·LC3" dividit per edificis.
// `fallbackNum` cobreix elements antics creats abans que existís `numLC`.
function refElemento(obra, el, fallbackNum) {
  const num = el?.numLC || fallbackNum || '';
  const b = esModoBloques(obra) ? bloquePorId(obra, el?.bloqueId) : null;
  return b ? `${b.codi || '?'}·LC${num}` : `LC${num}`;
}

// Numeració LC: global en mode únic (bloqueId === undefined), reiniciada dins de cada
// bloc en mode dividit. Es manté el Math.max amb la llargada per no repetir número si
// algun element antic no té `numLC` guardat (es quedaria a 0).
function siguienteNumLC(elementos, bloqueId) {
  const ambito = bloqueId === undefined ? elementos : elementos.filter(e => (e.bloqueId || null) === (bloqueId || null));
  return Math.max(ambito.length, ambito.reduce((max, e) => Math.max(max, e.numLC || 0), 0)) + 1;
}

// Agrupa els elements per bloc per pintar-los/exportar-los: en mode únic torna un sol
// grup sense bloc; en mode dividit, un grup per edifici (en l'ordre dels blocs) i, si
// cal, un últim grup "Sin asignar" amb els que encara no s'han repartit.
function agruparPorBloque(obra, elementos) {
  if (!esModoBloques(obra)) return [{ bloque: null, elementos }];
  const grupos = bloquesObra(obra).map(b => ({ bloque: b, elementos: elementos.filter(e => e.bloqueId === b.id) }));
  const huerfanos = elementos.filter(e => !bloquePorId(obra, e.bloqueId));
  if (huerfanos.length) grupos.push({ bloque: null, elementos: huerfanos });
  return grupos;
}

function ModuloCalidad({ obra, onSave }) {
  const [sub, setSub] = useState('hormigon'); // hormigon | materiales | ensayos

  const subTabs = [
    { id: 'hormigon',   label: 'Control de hormigón' },
    { id: 'materiales', label: 'Materiales' },
    { id: 'ensayos',    label: 'Ensayos' },
  ];

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
      {/* Sub-navegación de calidad */}
      <div style={{ display: 'flex', gap: 4, background: '#fff', border: '1px solid #E8E7E1', borderRadius: 10, padding: 4, width: 'fit-content' }}>
        {subTabs.map(t => (
          <button key={t.id} onClick={() => setSub(t.id)} style={{ padding: '6px 14px', borderRadius: 7, border: 'none', background: sub === t.id ? ACCENT : 'transparent', color: sub === t.id ? '#F2F1ED' : '#6B6B66', fontSize: 13, cursor: 'pointer', fontWeight: sub === t.id ? 500 : 400, transition: 'all .15s' }}>
            {t.label}
          </button>
        ))}
      </div>

      {sub === 'hormigon'   && <ControlHormigon obra={obra} onSave={onSave} />}
      {sub === 'materiales' && <ModuloMateriales obra={obra} onSave={onSave} />}
      {sub === 'ensayos'    && <ModuloEnsayos obra={obra} onSave={onSave} />}
    </div>
  );
}

// ─── Materiales: contenedor con sub-apartados ─────────────────────────────────
function ModuloMateriales({ obra, onSave }) {
  const [sub, setSub] = useState('pendientes'); // pendientes | seguimiento | detalle
  const subTabs = [
    { id: 'pendientes',  label: 'Materiales pendientes' },
    { id: 'seguimiento', label: 'Seguimiento CQ' },
    { id: 'detalle',     label: 'Materiales CQ' },
  ];
  return (
    <div>
      <div style={{ display: 'flex', gap: 4, marginBottom: 14, borderBottom: '1px solid #E8E7E1' }}>
        {subTabs.map(t => (
          <button key={t.id} onClick={() => setSub(t.id)} style={{ padding: '7px 14px', border: 'none', borderBottom: `2px solid ${sub === t.id ? ACCENT : 'transparent'}`, background: 'transparent', color: sub === t.id ? ACCENT : '#9B9B97', fontSize: 13, cursor: 'pointer', fontWeight: sub === t.id ? 600 : 400, marginBottom: -1 }}>
            {t.label}
          </button>
        ))}
      </div>
      {sub === 'pendientes'  && <MaterialesPendientes obra={obra} onSave={onSave} />}
      {sub === 'seguimiento' && <SeguimientoCQ obra={obra} onSave={onSave} />}
      {sub === 'detalle'     && <MaterialesCQDetalle obra={obra} onSave={onSave} />}
    </div>
  );
}

// ─── Materiales pendientes (sin documentación de CQ) ──────────────────────────
function MaterialesPendientes({ obra, onSave }) {
  const materiales = obra.materiales || [];
  const [nombre, setNombre]   = useState('');
  const [filtro, setFiltro]   = useState('todos'); // todos | falta | pedido | recibido
  const [confirmacion, setConfirmacion] = useState(null);

  function guardar(lista) { onSave({ ...obra, materiales: lista }); }
  function add() {
    if (!nombre.trim()) return;
    guardar([{ id: uid(), nombre: nombre.trim(), pedido: false, recibido: false, nota: '', creadaEn: now() }, ...materiales]);
    setNombre('');
  }
  function toggle(id, campo) {
    guardar(materiales.map(m => {
      if (m.id !== id) return m;
      const v = !m[campo];
      // Si se marca recibido, también queda pedido
      if (campo === 'recibido' && v) return { ...m, recibido: true, pedido: true };
      // Si se desmarca pedido, también deja de estar recibido
      if (campo === 'pedido' && !v) return { ...m, pedido: false, recibido: false };
      return { ...m, [campo]: v };
    }));
  }
  function updNota(id, nota) { guardar(materiales.map(m => m.id === id ? { ...m, nota } : m)); }
  function eliminar(id) { guardar(materiales.filter(m => m.id !== id)); setConfirmacion(null); }

  const filtrados = materiales.filter(m =>
    filtro === 'todos'    ? true :
    filtro === 'falta'    ? !m.pedido :
    filtro === 'pedido'   ? (m.pedido && !m.recibido) :
    filtro === 'recibido' ? m.recibido : true
  );
  const stats = {
    total:    materiales.length,
    falta:    materiales.filter(m => !m.pedido).length,
    pedido:   materiales.filter(m => m.pedido && !m.recibido).length,
    recibido: materiales.filter(m => m.recibido).length,
  };

  const Check = ({ on, onClick, label, color }) => (
    <button onClick={onClick} style={{ display: 'flex', alignItems: 'center', gap: 6, padding: '5px 10px', borderRadius: 8, border: `1.5px solid ${on ? color : '#E0DFD9'}`, background: on ? color + '18' : 'transparent', cursor: 'pointer', fontSize: 12, fontWeight: 500, color: on ? color : '#9B9B97' }}>
      <span style={{ width: 16, height: 16, borderRadius: 5, border: `1.5px solid ${on ? color : '#C5C4BE'}`, background: on ? color : 'transparent', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#fff', fontSize: 11 }}>{on ? '✓' : ''}</span>
      {label}
    </button>
  );

  return (
    <div>
      <p style={{ fontSize: 13, color: '#6B6B66', lineHeight: 1.5, marginBottom: 12 }}>
        Apunta los materiales que ves en obra y de los que falta documentación de control de calidad. Marca si se ha <strong>pedido</strong> y si se ha <strong>recibido</strong>.
      </p>

      {/* Añadir material */}
      <div style={{ display: 'flex', gap: 8, marginBottom: 14 }}>
        <input placeholder="Ej. Acero corrugado B500S, mortero cola C2..." value={nombre} onChange={e => setNombre(e.target.value)} onKeyDown={e => { if (e.key === 'Enter') add(); }} style={{ flex: 1 }} />
        <Btn primary disabled={!nombre.trim()} onClick={add}>+ Añadir</Btn>
      </div>

      {/* Resumen + filtros */}
      {materiales.length > 0 && (
        <div style={{ display: 'flex', gap: 6, marginBottom: 12, flexWrap: 'wrap' }}>
          {[['todos', `Todos (${stats.total})`], ['falta', `Sin pedir (${stats.falta})`], ['pedido', `Pedidos (${stats.pedido})`], ['recibido', `Recibidos (${stats.recibido})`]].map(([id, label]) => (
            <button key={id} onClick={() => setFiltro(id)} style={{ padding: '4px 12px', borderRadius: 20, border: `1px solid ${filtro === id ? '#1C1C1A' : '#E0DFD9'}`, background: filtro === id ? '#1C1C1A' : 'transparent', color: filtro === id ? '#F2F1ED' : '#6B6B66', fontSize: 12, cursor: 'pointer', fontWeight: filtro === id ? 500 : 400 }}>
              {label}
            </button>
          ))}
        </div>
      )}

      {/* Lista */}
      {materiales.length === 0 ? (
        <div style={{ textAlign: 'center', padding: '40px 20px', color: '#A5A5A0' }}>
          <div style={{ fontSize: 13 }}>Sin materiales apuntados todavía.</div>
        </div>
      ) : filtrados.length === 0 ? (
        <div style={{ textAlign: 'center', padding: '30px', color: '#A5A5A0', fontSize: 13 }}>Ningún material con este filtro.</div>
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
          {filtrados.map(m => {
            const accent = m.recibido ? '#2D5E10' : m.pedido ? '#C47610' : '#8A1F1F';
            return (
              <div key={m.id} style={{ background: '#fff', border: '1px solid #E8E7E1', borderLeft: `3px solid ${accent}`, borderRadius: 10, padding: '12px 14px' }}>
                <div style={{ display: 'flex', alignItems: 'flex-start', gap: 8, marginBottom: 10 }}>
                  <div style={{ flex: 1, fontSize: 14, fontWeight: 500, color: '#18180F', lineHeight: 1.4 }}>{m.nombre}</div>
                  <button onClick={() => setConfirmacion({ titulo: 'Eliminar material', texto: `Vas a eliminar "${m.nombre}".`, onSi: () => eliminar(m.id) })} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 17, lineHeight: 1, padding: '0 2px', flexShrink: 0 }}>×</button>
                </div>
                <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginBottom: 9 }}>
                  <Check on={m.pedido} onClick={() => toggle(m.id, 'pedido')} label="Pedido" color="#C47610" />
                  <Check on={m.recibido} onClick={() => toggle(m.id, 'recibido')} label="Recibido" color="#2D5E10" />
                </div>
                <input placeholder="Nota (proveedor, fecha, referencia...)" value={m.nota || ''} onChange={e => updNota(m.id, e.target.value)} style={{ fontSize: 12 }} />
              </div>
            );
          })}
        </div>
      )}

      {confirmacion && <ConfirmMini titulo={confirmacion.titulo} texto={confirmacion.texto} onSi={confirmacion.onSi} onNo={() => setConfirmacion(null)} />}
    </div>
  );
}

// ─── Seguimiento de paquetes de documentación de CQ ───────────────────────────
const ESTADOS_CQ = {
  pendiente: { label: 'Pendiente', bg: '#FDECEC', color: '#8A1F1F', dot: '#E24B4A' },
  parcial:   { label: 'Parcial',   bg: '#FEF3DB', color: '#7C4A00', dot: '#D48A0C' },
  completo:  { label: 'Completo',  bg: '#E8F5E0', color: '#2D5E10', dot: '#52A124' },
};

function getDefaultSeguimientoCQ() {
  const it = (codigo, nombre) => ({ id: uid(), codigo, nombre, estado: 'pendiente', nota: '' });
  const cap = (codigo, titulo, items) => ({ id: uid(), codigo, titulo, items });
  return [
    cap('04', 'CIMENTACIÓN Y CONTENCIÓN', [ it('', 'Cimentación y contención') ]),
    cap('05', 'SISTEMA ESTRUCTURAL', [ it('05.01', 'Estructura de hormigón'), it('05.02', 'Estructura metálica') ]),
    cap('06', 'FACHADAS Y CERRAMIENTOS', [ it('06.02', 'Acabados y revestimientos'), it('06.03', 'Carpintería de aluminio') ]),
    cap('08', 'IMPERMEABILIZACIONES', [ it('08.02', 'Impermeabilizaciones bajo rasante'), it('08.03', 'Impermeabilizaciones sobre rasante') ]),
    cap('09', 'ALBAÑILERÍA Y OBRA SECA', [ it('09.01', 'Albañilería'), it('09.02', 'Obra seca') ]),
    cap('12', 'FALSOS TECHOS', [ it('12', 'Falsos techos (12.06 a 12.11)') ]),
    cap('13', 'PAVIMENTOS Y REVESTIMIENTOS', [ it('13', 'Pavimentos y revestimientos (13.02 y 13.03)') ]),
    cap('14', 'CARPINTERÍA INTERIOR / MADERA', [ it('14.01', 'Puertas de madera y registros'), it('14.02', 'Mostradores'), it('14.03', 'Panelados') ]),
    cap('15', 'CERRAJERÍA Y PUERTAS METÁLICAS', [ it('15', 'Cerrajería y puertas metálicas (15.15 a 15.18)') ]),
    cap('16', 'METALISTERÍA, VIDRIOS Y VARIOS', [ it('16.02', 'Barandillas'), it('16.03', 'Sombreretes cubierta y registros'), it('16.04', 'Rejas y divisorias'), it('16.05', 'Mamparas y divisorias') ]),
    cap('17', 'APARATOS SANITARIOS Y GRIFERÍA', [ it('17', 'Aparatos sanitarios y grifería (17.11 a 17.14)') ]),
    cap('18', 'SEÑALIZACIÓN Y EQUIPAMIENTO', [ it('18.01', 'Señalización de incendios y pictogramas'), it('18.02', 'Equipamientos') ]),
    cap('21', 'JARDINERÍA Y CUBIERTAS VERDES', [ it('21', 'Jardinería y cubiertas verdes (21.07 a 21.11)') ]),
    cap('22', 'PROVISIONALES', [ it('22.01', 'Provisionales de obra') ]),
    cap('23', 'CONTROL DE CALIDAD', [ it('23.01', 'Control de calidad') ]),
    cap('24', 'SEGURIDAD E HIGIENE', [ it('24.01', 'Seguridad e higiene') ]),
    cap('25', 'ACOMETIDAS', [ it('25.01', 'Acometidas de fontanería y contraincendios'), it('25.02', 'Acometida de red de fecales'), it('25.03', 'Acometida de red de pluviales') ]),
  ];
}

function SeguimientoCQ({ obra, onSave }) {
  const isMobile = useIsMobile();
  const NUM = { fontVariantNumeric: 'tabular-nums', letterSpacing: '0.01em' };
  const capitulos = (obra.seguimientoCQ && obra.seguimientoCQ.length) ? obra.seguimientoCQ : null;
  const [abierto, setAbierto] = useState({});
  const [confirmacion, setConfirmacion] = useState(null);
  const [editItem, setEditItem] = useState(null);  // id item en edición
  const [editCap, setEditCap]   = useState(null);  // id capítulo en edición

  function guardar(caps) { onSave({ ...obra, seguimientoCQ: caps }); }
  function inicializar() { guardar(getDefaultSeguimientoCQ()); }

  if (!capitulos) {
    return (
      <div style={{ textAlign: 'center', padding: '36px 20px' }}>
        <p style={{ fontSize: 13, color: '#6B6B66', lineHeight: 1.5, marginBottom: 16, maxWidth: 420, margin: '0 auto 16px' }}>
          Seguimiento general de los paquetes de documentación de control de calidad de la obra. Carga la estructura de paquetes por defecto y ve marcando el estado de cada uno.
        </p>
        <Btn primary onClick={inicializar}>Cargar paquetes de documentación</Btn>
      </div>
    );
  }

  // Stats globales
  const allItems = capitulos.flatMap(c => c.items);
  const total = allItems.length;
  const completos = allItems.filter(i => i.estado === 'completo').length;
  const parciales = allItems.filter(i => i.estado === 'parcial').length;
  const pct = total ? Math.round(completos / total * 100) : 0;

  function setEstado(capId, itemId, estado) {
    guardar(capitulos.map(c => c.id !== capId ? c : { ...c, items: c.items.map(i => i.id === itemId ? { ...i, estado } : i) }));
  }
  function setNota(capId, itemId, nota) {
    guardar(capitulos.map(c => c.id !== capId ? c : { ...c, items: c.items.map(i => i.id === itemId ? { ...i, nota } : i) }));
  }
  function setNombre(capId, itemId, nombre) {
    guardar(capitulos.map(c => c.id !== capId ? c : { ...c, items: c.items.map(i => i.id === itemId ? { ...i, nombre } : i) }));
  }
  function setTitulo(capId, titulo) {
    guardar(capitulos.map(c => c.id === capId ? { ...c, titulo } : c));
  }
  function addItem(capId) {
    guardar(capitulos.map(c => c.id !== capId ? c : { ...c, items: [...c.items, { id: uid(), codigo: '', nombre: 'Nuevo elemento', estado: 'pendiente', nota: '' }] }));
  }
  function delItem(capId, itemId) {
    guardar(capitulos.map(c => c.id !== capId ? c : { ...c, items: c.items.filter(i => i.id !== itemId) }));
    setConfirmacion(null);
  }
  function addCap() {
    const nuevo = { id: uid(), codigo: '', titulo: 'NUEVO CAPÍTULO', items: [{ id: uid(), codigo: '', nombre: 'Nuevo elemento', estado: 'pendiente', nota: '' }] };
    guardar([...capitulos, nuevo]);
    setAbierto(a => ({ ...a, [nuevo.id]: true }));
    setEditCap(nuevo.id);
  }
  function delCap(capId) {
    guardar(capitulos.filter(c => c.id !== capId));
    setConfirmacion(null);
  }

  // Estado agregado del capítulo
  function estadoCap(c) {
    if (!c.items.length) return 'pendiente';
    if (c.items.every(i => i.estado === 'completo')) return 'completo';
    if (c.items.some(i => i.estado !== 'pendiente')) return 'parcial';
    return 'pendiente';
  }

  const Seg = ({ estado, onChange }) => (
    <div style={{ display: 'flex', gap: 0, border: '1px solid #E0DFD9', borderRadius: 7, overflow: 'hidden', flexShrink: 0 }}>
      {Object.entries(ESTADOS_CQ).map(([k, v]) => (
        <button key={k} onClick={() => onChange(k)} style={{ padding: '4px 9px', border: 'none', borderRight: k !== 'completo' ? '1px solid #E0DFD9' : 'none', background: estado === k ? v.dot : 'transparent', color: estado === k ? '#fff' : '#9B9B97', fontSize: 11, cursor: 'pointer', fontWeight: estado === k ? 600 : 400, whiteSpace: 'nowrap' }}>
          {v.label}
        </button>
      ))}
    </div>
  );

  return (
    <div>
      {/* Resumen global */}
      <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '14px 16px', marginBottom: 14 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10, marginBottom: 10 }}>
          <span style={{ fontSize: 13, fontWeight: 600, color: '#141412', flex: 1 }}>Estado general de la documentación</span>
          <span style={{ fontSize: 20, fontWeight: 700, color: pct === 100 ? '#2D5E10' : '#141412' }}>{pct}%</span>
        </div>
        <div style={{ height: 6, background: '#ECEAE4', borderRadius: 3, overflow: 'hidden', marginBottom: 8 }}>
          <div className="bar-fill" style={{ width: pct + '%', height: 6, background: '#52A124', borderRadius: 3 }} />
        </div>
        <div style={{ display: 'flex', gap: 14, fontSize: 12, color: '#6B6B66' }}>
          <span><strong style={{ color: '#2D5E10' }}>{completos}</strong> completos</span>
          <span><strong style={{ color: '#7C4A00' }}>{parciales}</strong> parciales</span>
          <span><strong style={{ color: '#8A1F1F' }}>{total - completos - parciales}</strong> pendientes</span>
        </div>
      </div>

      {/* Capítulos */}
      <div style={{ display: 'flex', flexDirection: 'column', gap: 7 }}>
        {capitulos.map(c => {
          const est = ESTADOS_CQ[estadoCap(c)];
          const open = abierto[c.id];
          const doneItems = c.items.filter(i => i.estado === 'completo').length;
          return (
            <div key={c.id} style={{ background: '#fff', border: `1px solid ${open ? '#D8D7D1' : '#EDECE7'}`, borderRadius: 10, overflow: 'hidden', transition: 'border-color .15s' }}>
              {/* ── Capçalera capítol ─────────────────────────────── */}
              <div style={{ padding: isMobile ? '10px 12px' : '10px 14px' }}>

                {/* Línia 1 — codi, títol, activitat, estat */}
                <div style={{ display: 'flex', alignItems: 'center', gap: 9 }}>
                  {c.codigo && <span onClick={() => setAbierto(a => ({ ...a, [c.id]: !a[c.id] }))}
                    style={{ ...NUM, fontSize: 11.5, fontWeight: 700, color: '#8A8A85', flexShrink: 0, minWidth: 22, cursor: 'pointer' }}>{c.codigo}</span>}

                  {editCap === c.id
                    ? <input autoFocus value={c.titulo} onChange={e => setTitulo(c.id, e.target.value)} onBlur={() => setEditCap(null)}
                        style={{ flex: 1, fontSize: 13, fontWeight: 600, padding: '4px 8px' }} />
                    : <span onClick={() => setAbierto(a => ({ ...a, [c.id]: !a[c.id] }))}
                        style={{ flex: 1, fontSize: 13.5, fontWeight: 600, color: '#141412', cursor: 'pointer', lineHeight: 1.35, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{c.titulo}</span>}

                  {/* Activitat — recompte discret + punts d'estat sòlids */}
                  {c.items.length > 0 && (
                    <span onClick={() => setAbierto(a => ({ ...a, [c.id]: !a[c.id] }))}
                      style={{ display: 'flex', alignItems: 'center', gap: 5, flexShrink: 0, cursor: 'pointer' }}>
                      <span style={{ ...NUM, fontSize: 10, fontWeight: 600, color: '#BFBEB9' }}>{doneItems}/{c.items.length}</span>
                      <span style={{ display: 'flex', alignItems: 'center', gap: 2.5 }}>
                        {c.items.slice(0, isMobile ? 4 : 7).map(i => (
                          <span key={i.id} style={{ width: 5.5, height: 5.5, borderRadius: '50%', background: ESTADOS_CQ[i.estado].dot, flexShrink: 0 }} />
                        ))}
                        {c.items.length > (isMobile ? 4 : 7) &&
                          <span style={{ ...NUM, fontSize: 9, color: '#C5C4BE', marginLeft: 1 }}>+{c.items.length - (isMobile ? 4 : 7)}</span>}
                      </span>
                    </span>
                  )}

                  <Pill label={est.label} bg={est.bg} color={est.color} />

                  <button onClick={e => { e.stopPropagation(); setEditCap(c.id); }} title="Editar nombre"
                    style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#C5C4BE', fontSize: 12, lineHeight: 1, padding: '0 2px', flexShrink: 0 }}>✎</button>
                  <button onClick={e => { e.stopPropagation(); setConfirmacion({ titulo: 'Eliminar capítulo', texto: `Vas a eliminar "${c.titulo}" y todos sus elementos.`, onSi: () => delCap(c.id) }); }}
                    style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 16, lineHeight: 1, padding: '0 2px', flexShrink: 0 }}>×</button>
                  <Icon name="chevronRight" size={11} onClick={() => setAbierto(a => ({ ...a, [c.id]: !a[c.id] }))}
                    style={{ color: '#C4C3BE', cursor: 'pointer', flexShrink: 0, transition: 'transform .2s', transform: open ? 'rotate(90deg)' : 'none' }} />
                </div>

                {/* Línia 2 — què queda pendent */}
                {!open && (() => {
                  const pend = c.items.filter(i => i.estado !== 'completo');
                  if (!pend.length) return null;
                  return (
                    <div onClick={() => setAbierto(a => ({ ...a, [c.id]: !a[c.id] }))}
                      style={{ paddingLeft: c.codigo ? 31 : 0, marginTop: 3, fontSize: 12, color: '#9B9B97', lineHeight: 1.4, cursor: 'pointer', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                      Falta: {pend.map(i => i.nombre).join(' · ')}
                    </div>
                  );
                })()}
              </div>

              {/* ── Elements del capítol ──────────────────────────── */}
              {open && (
                <div className="fade" style={{ padding: isMobile ? '2px 12px 12px' : '2px 14px 12px', borderTop: '1px solid #F2F1ED' }}>
                  {c.items.map(i => {
                    const ei = ESTADOS_CQ[i.estado];
                    return (
                      <div key={i.id} style={{ display: 'flex', gap: 10, paddingTop: 11, marginBottom: 3 }}>
                        {/* Rail d'estat */}
                        <div style={{ width: 3, borderRadius: 2, background: ei.dot, flexShrink: 0 }} />

                        <div style={{ flex: 1, minWidth: 0 }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: 7, marginBottom: 6 }}>
                            {i.codigo && <span style={{ ...NUM, fontSize: 10.5, fontWeight: 700, color: '#BFBEB9', flexShrink: 0 }}>{i.codigo}</span>}
                            {editItem === i.id
                              ? <input autoFocus value={i.nombre} onChange={e => setNombre(c.id, i.id, e.target.value)} onBlur={() => setEditItem(null)}
                                  style={{ flex: 1, fontSize: 13, padding: '4px 8px' }} />
                              : <span style={{ flex: 1, fontSize: 13, color: '#18180F', lineHeight: 1.4 }}>{i.nombre}</span>}
                            <span style={{ display: 'flex', gap: 2, flexShrink: 0 }}>
                              <button onClick={() => setEditItem(i.id)} title="Editar nombre"
                                style={{ background:'none', border:'none', cursor:'pointer', color:'#C4C3BE', padding:'2px 4px', display: 'inline-flex' }}>✏️</button>
                              <button onClick={() => setConfirmacion({ titulo: 'Eliminar element', texto: `Vas a eliminar "${i.nombre}".`, onSi: () => delItem(c.id, i.id) })}
                                style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 15, lineHeight: 1, padding: '0 3px' }}>×</button>
                            </span>
                          </div>
                          <div style={{ display: 'flex', gap: 7, alignItems: 'center', flexWrap: 'wrap' }}>
                            <Seg estado={i.estado} onChange={e => setEstado(c.id, i.id, e)} />
                            <input placeholder="Nota — qué falta, referencia…" value={i.nota || ''} onChange={e => setNota(c.id, i.id, e.target.value)}
                              style={{ flex: 1, minWidth: isMobile ? '100%' : 160, fontSize: 12 }} />
                          </div>
                        </div>
                      </div>
                    );
                  })}
                  <button onClick={() => addItem(c.id)}
                    style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 6, width: '100%', padding: '8px', marginTop: 11, borderRadius: 8, border: '1.5px dashed #E5E4DF', background: '#FAFAF8', cursor: 'pointer', fontSize: 12.5, color: '#8A8A85' }}>
                    <span style={{ fontSize: 14, lineHeight: 1, color: '#C5C4BE' }}>+</span> Añadir elemento
                  </button>
                </div>
              )}
            </div>
          );
        })}
      </div>

      {/* Afegir capítol */}
      <button onClick={addCap}
        style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 6, width: '100%', padding: '10px', borderRadius: 9, border: '1.5px dashed #E0DFD9', background: 'transparent', cursor: 'pointer', fontSize: 12.5, color: '#8A8A85', fontWeight: 500, marginTop: 8 }}>
        <span style={{ fontSize: 14, lineHeight: 1, color: '#C5C4BE' }}>+</span> Añadir capítulo
      </button>

      {confirmacion && <ConfirmMini titulo={confirmacion.titulo} texto={confirmacion.texto} onSi={confirmacion.onSi} onNo={() => setConfirmacion(null)} />}
    </div>
  );
}

// ─── Materiales CQ detallado: capítulo → PR_XXXX → material → documentos ─────
// Modelo basado en el Excel _Seguiment_CQ.xlsm (columnas D-R). Vive en obra.materialesCQ,
// dentro del mismo módulo 'calidad' que materiales/seguimientoCQ (sin tabla nueva en Supabase).
const DOCS_CQ = [
  { key: 'D', label: 'Cambio de material (aprobación DF)' },
  { key: 'E', label: 'Carta de trazabilidad' },
  { key: 'F', label: 'Certificado de garantía del fabricante' },
  { key: 'G', label: 'Ficha técnica' },
  { key: 'H', label: 'Declaración de prestaciones (DdP) / conformidad' },
  { key: 'I', label: 'Marcado CE' },
  { key: 'J', label: 'Control de producción en fábrica (CPF)' },
  { key: 'K', label: 'DIT / DAU' },
  { key: 'L', label: 'Sello / marca de conformidad' },
  { key: 'M', label: 'CCRR (reacción al fuego)' },
  { key: 'N', label: 'Homologación' },
  { key: 'O', label: 'AENOR' },
  { key: 'P', label: 'Certificado de origen / especificaciones técnicas' },
  { key: 'Q', label: 'LEED' },
  { key: 'R', label: 'Ensayos' },
];

const ESTADOS_DOC_CQ = {
  '': { label: 'No aplica',               bg: '#F2F1ED', color: '#A5A5A0', dot: '#D8D7D1' },
  F:  { label: 'Falta',                   bg: '#FDECEC', color: '#8A1F1F', dot: '#E24B4A' },
  P:  { label: 'Recibido, pte. validar',  bg: '#FEF3DB', color: '#7C4A00', dot: '#D48A0C' },
  X:  { label: 'Aprobado',                bg: '#E8F5E0', color: '#2D5E10', dot: '#52A124' },
  C:  { label: 'Caducado',                bg: '#F3E6F7', color: '#5B2A73', dot: '#9B5FBD' },
  V:  { label: 'Voluntario',              bg: '#EDEDEC', color: '#5A5A56', dot: '#9B9B97' },
};

// Perfil de documentos exigibles por proceso (PR_XXXX), derivado una vez de Excels reales
// ya rellenados (ver scripts/derivar-perfiles-cq.mjs) — no es IA, es estadística sobre datos
// históricos: qué columnas se marcan casi siempre para cada proceso, para no empezar las 15
// casillas en blanco en cada material nuevo. `getDefaultSeguimientoCQ` es anterior y distinto.
const PERFILES_PROCESO_CQ = perfilesProcesoCQData?.perfiles || {};

function nuevoMaterialCQ(numero, codigoProceso) {
  const docs = {};
  const perfil = codigoProceso ? PERFILES_PROCESO_CQ[codigoProceso]?.docs : null;
  DOCS_CQ.forEach(d => { docs[d.key] = perfil?.[d.key] || ''; });
  return { id: uid(), numero: numero || '', nombre: 'Nuevo material', docs, comentarios: '', pctCertificado: null };
}
function nuevoPrCQ() {
  return { id: uid(), codigo: '', titulo: 'Nuevo proceso', materiales: [nuevoMaterialCQ()] };
}
function nuevoCapituloCQ() {
  return { id: uid(), codigo: '', titulo: 'NUEVO CAPÍTULO', prs: [nuevoPrCQ()] };
}
function resumenMaterialCQ(m) {
  const vals = DOCS_CQ.map(d => m.docs?.[d.key] || '');
  return {
    f: vals.filter(v => v === 'F').length,
    p: vals.filter(v => v === 'P').length,
    c: vals.filter(v => v === 'C').length,
    x: vals.filter(v => v === 'X').length,
  };
}
function resumenCapituloCQ(c) {
  const mats = c.prs.flatMap(p => p.materiales);
  const r = { total: mats.length, f: 0, p: 0, c: 0, x: 0 };
  mats.forEach(m => { const rm = resumenMaterialCQ(m); r.f += rm.f; r.p += rm.p; r.c += rm.c; r.x += rm.x; });
  return r;
}

// ── Importación del Excel real _Seguiment_CQ.xlsm ─────────────────────────────
// Estructura verificada contra un archivo real (2224N MONTESA): una pestaña por capítulo
// ("17. SANEAMIENTO"...), datos desde la fila 7, cabeceras de proceso "PR_XXXX: TÍTULO" en
// la columna A, materiales "XXXX.n" en A + nombre en B, documentos D-R (15 columnas, mismo
// orden que DOCS_CQ) y comentarios en S. Las filas de cabecera de proyecto (merge en A, resto
// null) nunca tienen nombre en B, así que quedan descartadas solas.
function parseExcelCQ(uint8) {
  const wb = XLSX.read(uint8, { type: 'array' });
  const sheetsCapitulo = wb.SheetNames.filter(n => /^\d{2}\.\s*.+/.test(n));
  const capitulos = [];
  const noReconocidas = []; // filas con contenido en A que no son ni cabecera de proyecto conocida,
  // ni "PR_XXXX", ni un código de material — para avisar si un Excel tiene un formato distinto
  // y evitar perder materiales en silencio (visto en el revisor: numeración con otro patrón).
  const CABECERAS_CONOCIDAS = /^(nº|portada|proyecto|direcci[oó]n|promotor|control de recepci[oó]n)\s*:?/i;
  for (const sheetName of sheetsCapitulo) {
    const mSheet = sheetName.match(/^(\d{2})\.\s*(.+)$/);
    const cap = { id: uid(), codigo: mSheet ? mSheet[1] : '', titulo: (mSheet ? mSheet[2] : sheetName).trim(), prs: [] };
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: null });
    let prActual = null;
    for (const row of rows) {
      const a = row[0] != null ? String(row[0]).trim() : '';
      const b = row[1] != null ? String(row[1]).trim() : '';
      if (!a) continue;
      const mPr = a.match(/^PR_([0-9A-Za-z]+)\s*:?\s*(.*)$/i);
      if (mPr) {
        prActual = { id: uid(), codigo: mPr[1], titulo: (mPr[2] || '').trim() || mPr[1], materiales: [] };
        cap.prs.push(prActual);
        continue;
      }
      if (!/^[0-9A-Za-z]{2,6}\.\d{1,3}$/.test(a)) {
        if (!CABECERAS_CONOCIDAS.test(a)) noReconocidas.push(`${sheetName}: "${a}"${b ? ' / "' + b + '"' : ''}`);
        continue;
      }
      if (!prActual) { prActual = { id: uid(), codigo: '', titulo: 'Sin proceso', materiales: [] }; cap.prs.push(prActual); }
      const docs = {};
      DOCS_CQ.forEach((d, idx) => {
        const v = row[3 + idx];
        const estado = v != null ? String(v).trim().toUpperCase().slice(0, 1) : '';
        docs[d.key] = ESTADOS_DOC_CQ[estado] ? estado : '';
      });
      const comentarios = row[18] != null ? String(row[18]).trim() : '';
      // Algunas filas tienen el código reservado pero sin nombre todavía (material pendiente
      // de definir en el Excel original) — se importan igual, vacías, para no perder la línea.
      prActual.materiales.push({ id: uid(), numero: a, nombre: b || '', docs, comentarios, pctCertificado: null });
    }
    if (cap.prs.some(p => p.materiales.length)) capitulos.push(cap);
  }
  return { capitulos, noReconocidas };
}

// ── Certificación económica mensual (SURIS/CERTIS...) — cruce con materialesCQ ───────────────
// Vive en obra.certificacionesCQ[]. Avisa de qué MATERIALES concretos de materialesCQ ya se
// pueden reclamar documentalmente porque su partida ya refleja actividad en la certificación
// económica de este mes (aunque sea parcial) — igual que Jan lo hace a mano: si este mes se
// certifica la partida del vidrio 6+6 y no tiene la documentación de ese material, ya puede
// reclamarla. El cruce es por PARTIDA concreta emparejada con el MATERIAL más parecido, nunca
// por capítulo entero (un capítulo puede tener decenas de materiales en estados muy distintos).
// Esto es una pista para saber qué reclamar — no sustituye ni se mezcla con la revisión
// económica de la certificación (si cuadra con lo ejecutado), que es un control aparte.
// Formato soportado: la hoja mensual (la que no se llama "RESUMEN") con columnas agrupadas
// CONTRATO / CERTIFICACIÓN A ORIGEN / ... ANTERIOR ACUMULADA / ... MES ACTUAL / ... PENDIENTE y
// filas Nat="Partida", verificado contra la certificación real de SURIS (obra CT14, nov-2026).
// Otros formatos (p.ej. el de CERTIS, con columnas ORIGEN/MES/ANTERIOR/PTE sin esta estructura)
// no están soportados todavía — se amplía cuando aparezca un ejemplo real.
function parseExcelCertificacionCQ(uint8) {
  const wb = XLSX.read(uint8, { type: 'array' });
  const norm = s => (s == null ? '' : String(s)).trim();
  const sheetName = wb.SheetNames.find(n => !/^resumen$/i.test(norm(n))) || wb.SheetNames[0];
  // raw:false para leer los % ya formateados como texto ("9.91%") en vez de la fracción cruda
  // (0.0991) que da Excel para celdas con formato porcentaje — así num() los trata igual que
  // los importes, sin necesitar una conversión aparte.
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, raw: false, defval: null });
  const headerRowIdx = rows.findIndex(r => r.some(c => /^c[oó]digo$/i.test(norm(c))));
  if (headerRowIdx < 1) return { partidas: [], sheetName, error: 'No se reconoce el formato: falta la fila de cabeceras ("Código").' };
  const headerRow = rows[headerRowIdx];
  // La fila con los nombres de grupo (CONTRATO / CERTIFICACIÓN...) no está siempre pegada a la
  // de cabeceras — puede haber una fila intermedia con los números de fórmula (1,2,3...) — así
  // que se busca hacia arriba en vez de asumir un desplazamiento fijo.
  let groupRow = [];
  for (let gi = headerRowIdx - 1; gi >= Math.max(0, headerRowIdx - 5); gi--) {
    if ((rows[gi] || []).some(c => /certificaci[oó]n/i.test(norm(c)))) { groupRow = rows[gi]; break; }
  }
  const colCodigo = headerRow.findIndex(c => /^c[oó]digo$/i.test(norm(c)));
  const colNat = headerRow.findIndex(c => /^nat$/i.test(norm(c)));
  const colTitulo = headerRow.findIndex(c => /cap[ií]tulo/i.test(norm(c)));
  const colGrupo = regex => groupRow.findIndex(c => regex.test(norm(c)));
  const colAOrigenInicio = colGrupo(/certificaci[oó]n\s+a\s+origen/i);
  const colMesInicio = colGrupo(/certificaci[oó]n\s+mes\s+actual/i);
  if (colCodigo < 0 || colTitulo < 0 || colMesInicio < 0) {
    return { partidas: [], sheetName, error: 'No se reconoce el formato de esta certificación (faltan columnas esperadas).' };
  }
  // Cada grupo son 3 columnas: Medición, Importe, % — así que el importe está en +1 y el % en +2.
  const colPctAOrigen = colAOrigenInicio >= 0 ? colAOrigenInicio + 2 : -1;
  const colImporteMes = colMesInicio + 1;
  const colPctMes = colMesInicio + 2;
  const num = v => {
    if (v == null) return 0;
    const n = parseFloat(norm(v).replace(/[€\s%]/g, '').replace(/,/g, ''));
    return Number.isFinite(n) ? n : 0;
  };
  const partidas = [];
  for (let i = headerRowIdx + 1; i < rows.length; i++) {
    const row = rows[i];
    if (!row) continue;
    const codigo = norm(row[colCodigo]);
    const nat = colNat >= 0 ? norm(row[colNat]) : '';
    const titulo = norm(row[colTitulo]);
    if (nat.toLowerCase() !== 'partida' || !codigo || !titulo) continue;
    const importeMes = num(row[colImporteMes]);
    if (importeMes <= 0) continue; // solo partidas con actividad NUEVA este mes — es la señal para reclamar
    partidas.push({
      codigo, titulo, importeMes,
      pctMes: num(row[colPctMes]),
      pctAOrigen: colPctAOrigen >= 0 ? num(row[colPctAOrigen]) : null,
    });
  }
  return { partidas, sheetName };
}

function nuevaCertificacionCQ(partidas, fuente, sheetName) {
  return { id: uid(), fuente: (fuente || '').trim(), mes: sheetName || '', importadoEn: new Date().toISOString(), partidas };
}

// Emparejamiento por texto entre el título de una partida certificada y el nombre del material
// más parecido de materialesCQ — normaliza acentos/mayúsculas y compara por solapamiento de
// palabras significativas (sin stopwords cortas). Heurística simple a propósito: el modal de
// importación siempre enseña qué se ha emparejado y deja descartar cada uno antes de guardar.
function normalizarTextoCert(s) {
  return (s || '').toString().toLowerCase()
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z0-9\s]/g, ' ');
}
const STOPWORDS_CERT = new Set(['de', 'y', 'e', 'la', 'el', 'los', 'las', 'con', 'en', 'del', 'a', 'al', 'para', 'por']);
function palabrasClaveCert(s) {
  return normalizarTextoCert(s).split(/\s+/).filter(w => w.length > 2 && !STOPWORDS_CERT.has(w));
}
function materialesPlanosCQ(capitulos) {
  const out = [];
  for (const c of capitulos) for (const p of c.prs) for (const m of p.materiales) {
    out.push({ capId: c.id, prId: p.id, matId: m.id, capTitulo: c.titulo, nombre: m.nombre, numero: m.numero });
  }
  return out;
}
function sugerirMaterialCQParaPartida(tituloPartida, materialesPlanos) {
  const palabrasPartida = new Set(palabrasClaveCert(tituloPartida));
  if (!palabrasPartida.size) return null;
  let mejor = null, mejorScore = 0, mejorComunes = 0;
  for (const mat of materialesPlanos) {
    const palabrasMat = palabrasClaveCert(mat.nombre);
    if (!palabrasMat.length) continue;
    const comunes = palabrasMat.filter(w => palabrasPartida.has(w)).length;
    // Coeficiente de solapamiento (comunes / el más corto de los dos), no Jaccard — el título de
    // una partida de presupuesto suele ser mucho más largo y técnico que el nombre del material
    // en materialesCQ ("Cable tipo RZ1-K 1000, Cu, 5x16 mm2" vs "Cable eléctrico RZ1-K"), así que
    // dividir por el conjunto más grande castigaba de más coincidencias razonables.
    const score = comunes / Math.min(palabrasPartida.size, palabrasMat.length);
    if (score > mejorScore) { mejorScore = score; mejor = mat; mejorComunes = comunes; }
  }
  // Exige al menos 2 palabras en común además del umbral de solapamiento, para que un nombre de
  // material muy corto (1 palabra clave) no case por pura coincidencia de un término genérico.
  return mejorScore >= 0.4 && mejorComunes >= 2 ? { material: mejor, score: mejorScore } : null;
}

function importarExcelCQ(cb) {
  const inp = document.createElement('input');
  inp.type = 'file'; inp.accept = '.xlsm,.xlsx,.xls';
  inp.style.position = 'fixed'; inp.style.left = '-9999px';
  document.body.appendChild(inp);
  inp.onchange = e => {
    const f = e.target.files[0];
    if (!f) return;
    const r = new FileReader();
    r.onload = ev => {
      try {
        const data = new Uint8Array(ev.target.result);
        const { capitulos, noReconocidas } = parseExcelCQ(data);
        if (capitulos.length === 0) alert('No se encontraron materiales. ¿Es el Excel de seguimiento de CQ (una pestaña por capítulo)?');
        else cb(capitulos, f.name, noReconocidas);
      } catch (err) {
        alert('No se pudo leer el Excel: ' + err.message);
      }
      setTimeout(() => { if (inp.parentNode) document.body.removeChild(inp); }, 100);
    };
    r.readAsArrayBuffer(f);
  };
  inp.click();
}

function importarCertificacionCQ(cb) {
  const inp = document.createElement('input');
  inp.type = 'file'; inp.accept = '.xlsx,.xls';
  inp.style.position = 'fixed'; inp.style.left = '-9999px';
  document.body.appendChild(inp);
  inp.onchange = e => {
    const f = e.target.files[0];
    if (!f) return;
    const r = new FileReader();
    r.onload = ev => {
      try {
        const data = new Uint8Array(ev.target.result);
        const { partidas, sheetName, error } = parseExcelCertificacionCQ(data);
        if (error) alert('No se pudo leer la certificación: ' + error);
        else if (partidas.length === 0) alert('No se encontraron partidas con actividad nueva este mes en esta certificación.');
        else cb(partidas, sheetName, f.name);
      } catch (err) {
        alert('No se pudo leer el Excel: ' + err.message);
      }
      setTimeout(() => { if (inp.parentNode) document.body.removeChild(inp); }, 100);
    };
    r.readAsArrayBuffer(f);
  };
  inp.click();
}

// Última actividad de certificación conocida para un MATERIAL de materialesCQ, a partir de los
// vínculos guardados en m.certCodigos ([{fuente, mes, codigo, titulo, pctMes}], uno por fuente,
// snapshot de la partida emparejada en el momento de importar). Si hay varias fuentes
// vinculadas (p.ej. CERTIS + SURIS), se queda con la de mayor % este mes.
function actividadCertMaterialCQ(material) {
  const vinculos = material.certCodigos || [];
  if (!vinculos.length) return null;
  return vinculos.reduce((mejor, v) => (!mejor || v.pctMes > mejor.pctMes) ? v : mejor, null);
}

// ── Correo de reclamación ──────────────────────────────────────────────────────────────────
// Candidatos a reclamar: materiales con actividad de certificación (ya se certificó su partida
// alguna vez) Y al menos un documento en estado "Falta" — exactamente la señal que usa Jan a
// mano ("si se ha certificado esto y no tengo la doc, la reclamo"). Se agrupan por capítulo
// porque así está organizado materialesCQ; el destinatario (a qué subcontratista, qué email) lo
// decide Jan al enviar, no se guarda ningún directorio de contactos para esto.
function materialesReclamablesCQ(capitulos) {
  const out = [];
  for (const c of capitulos) for (const p of c.prs) for (const m of p.materiales) {
    const act = actividadCertMaterialCQ(m);
    if (!act) continue;
    const faltantes = DOCS_CQ.filter(d => (m.docs?.[d.key] || '') === 'F').map(d => d.label);
    if (!faltantes.length) continue;
    out.push({ capId: c.id, prId: p.id, matId: m.id, capTitulo: c.titulo, numero: m.numero, nombre: m.nombre, act, faltantes });
  }
  return out;
}
function agruparPorCapituloCQ(candidatos) {
  const porCapitulo = new Map();
  for (const c of candidatos) {
    if (!porCapitulo.has(c.capTitulo)) porCapitulo.set(c.capTitulo, []);
    porCapitulo.get(c.capTitulo).push(c);
  }
  return porCapitulo;
}
function generarCorreoReclamacionCQ(candidatos) {
  const porCapitulo = agruparPorCapituloCQ(candidatos);
  const lineas = [];
  for (const [capTitulo, mats] of porCapitulo) {
    lineas.push(capTitulo.toUpperCase());
    for (const m of mats) {
      lineas.push(`- ${m.numero ? m.numero + ' ' : ''}${m.nombre}: falta ${m.faltantes.join(', ')}`);
    }
    lineas.push('');
  }
  const cuerpo = `Hola,\n\nOs escribimos para reclamar la documentación de calidad pendiente de los siguientes materiales, ya certificados en obra:\n\n${lineas.join('\n')}\nGracias.`;
  const asunto = `Reclamación documentación CQ — ${candidatos.length} material(es) pendientes`;
  return { asunto, cuerpo };
}

function SegDocCQ({ value, onChange }) {
  const entries = Object.entries(ESTADOS_DOC_CQ);
  return (
    <div style={{ display: 'flex', border: '1px solid #E0DFD9', borderRadius: 7, overflow: 'hidden', flexShrink: 0 }}>
      {entries.map(([k, v], idx) => (
        <button key={k || 'na'} type="button" title={v.label} onClick={() => onChange(k)}
          style={{ padding: '4px 8px', minWidth: 22, border: 'none', borderRight: idx !== entries.length - 1 ? '1px solid #E0DFD9' : 'none',
            background: value === k ? v.dot : 'transparent', color: value === k ? '#fff' : '#9B9B97',
            fontSize: 11, cursor: 'pointer', fontWeight: value === k ? 700 : 400 }}>
          {k || '–'}
        </button>
      ))}
    </div>
  );
}

function ResumenBadgesCQ({ r }) {
  if (!r.f && !r.p && !r.c && !r.x) return <span style={{ fontSize: 11, color: '#C5C4BE' }}>Sin marcar</span>;
  return (
    <span style={{ display: 'flex', gap: 5, flexShrink: 0 }}>
      {r.f > 0 && <Pill label={`F·${r.f}`} bg={ESTADOS_DOC_CQ.F.bg} color={ESTADOS_DOC_CQ.F.color} />}
      {r.p > 0 && <Pill label={`P·${r.p}`} bg={ESTADOS_DOC_CQ.P.bg} color={ESTADOS_DOC_CQ.P.color} />}
      {r.c > 0 && <Pill label={`C·${r.c}`} bg={ESTADOS_DOC_CQ.C.bg} color={ESTADOS_DOC_CQ.C.color} />}
      {!r.f && !r.p && !r.c && r.x > 0 && <Pill label="Completo" bg={ESTADOS_DOC_CQ.X.bg} color={ESTADOS_DOC_CQ.X.color} />}
    </span>
  );
}

// Catálogo "qué comprobar / normativa aplicable" por proceso, sintetizado una sola vez a
// partir del texto real del PCQ (ver src/data/catalogoNormativaCQ.json) — no es una llamada
// de IA en vivo, es texto fijo. Orientativo: no sustituye leer el Plec de Condicions ni el PCQ.
const CATALOGO_NORMATIVA_CQ = catalogoNormativaCQData?.fichas || {};

function ModalMaterialCQ({ material, codigoProceso, onChange, onClose, onDelete }) {
  const [m, setM] = useState(material);
  const [confirmando, setConfirmando] = useState(false);
  function set(patch) { const nuevo = { ...m, ...patch }; setM(nuevo); onChange(nuevo); }
  function setDoc(key, estado) { set({ docs: { ...m.docs, [key]: estado } }); }
  const normativa = codigoProceso ? CATALOGO_NORMATIVA_CQ[codigoProceso] : null;
  return (
    <Modal title="Material CQ" onClose={onClose} wide
      footer={<>
        <Btn danger onClick={() => setConfirmando(true)}>Eliminar material</Btn>
        <Btn primary onClick={onClose}>Hecho</Btn>
      </>}>
      <div style={{ display: 'flex', gap: 8, marginBottom: 12 }}>
        <input placeholder="Nº (ej. 1711.1)" value={m.numero} onChange={e => set({ numero: e.target.value })} style={{ width: 110, fontSize: 13 }} />
        <input placeholder="Material o sistema" value={m.nombre} onChange={e => set({ nombre: e.target.value })} style={{ flex: 1, fontSize: 13 }} />
        <input type="number" min="0" max="100" placeholder="% orig." value={m.pctCertificado ?? ''}
          onChange={e => set({ pctCertificado: e.target.value === '' ? null : Number(e.target.value) })}
          title="% certificado a origen" style={{ width: 72, fontSize: 13 }} />
      </div>
      {normativa && (
        <div style={{ background: '#FBF9F3', border: '1px solid #ECE6D2', borderRadius: 9, padding: '10px 12px', marginBottom: 12 }}>
          <div style={{ fontSize: 11.5, fontWeight: 700, color: '#8A6D1F', marginBottom: 4 }}>
            Qué comprobar — {normativa.titulo} <span style={{ fontWeight: 400, color: '#A5A5A0' }}>(del PCQ, orientativo)</span>
          </div>
          <div style={{ fontSize: 12.5, color: '#4A4A46', lineHeight: 1.5 }}>{normativa.resumen}</div>
        </div>
      )}
      <div style={{ display: 'flex', flexDirection: 'column' }}>
        {DOCS_CQ.map(d => (
          <div key={d.key} style={{ display: 'flex', alignItems: 'center', gap: 10, padding: '7px 0', borderBottom: '1px solid #F5F4F0' }}>
            <span style={{ ...{ fontVariantNumeric: 'tabular-nums' }, fontSize: 10.5, fontWeight: 700, color: '#BFBEB9', width: 14, flexShrink: 0 }}>{d.key}</span>
            <span style={{ flex: 1, fontSize: 12.5, color: '#3A3A36', lineHeight: 1.3 }}>{d.label}</span>
            <SegDocCQ value={m.docs[d.key] || ''} onChange={v => setDoc(d.key, v)} />
          </div>
        ))}
      </div>
      <textarea placeholder="Comentarios…" value={m.comentarios} onChange={e => set({ comentarios: e.target.value })}
        rows={2} style={{ width: '100%', fontSize: 12.5, marginTop: 12, resize: 'vertical' }} />
      {confirmando && (
        <ConfirmMini titulo="Eliminar material" texto={`Vas a eliminar "${m.nombre || m.numero || 'este material'}".`}
          onSi={() => { onDelete(); onClose(); }} onNo={() => setConfirmando(false)} />
      )}
    </Modal>
  );
}

function MaterialesCQDetalle({ obra, onSave }) {
  const isMobile = useIsMobile();
  const NUM = { fontVariantNumeric: 'tabular-nums', letterSpacing: '0.01em' };
  const capitulos = obra.materialesCQ || [];
  const [abierto, setAbierto] = useState({});
  const [confirmacion, setConfirmacion] = useState(null);
  const [editCap, setEditCap] = useState(null);
  const [editandoMaterial, setEditandoMaterial] = useState(null); // { capId, prId, matId }
  const [importado, setImportado] = useState(null); // { capitulos, nombreArchivo }
  const [importadoCert, setImportadoCert] = useState(null); // { partidas, sheetName, nombreArchivo, fuente, emparejadas, sinEmparejar, excluidas: Set<codigo> }
  const [reclamacion, setReclamacion] = useState(null); // { candidatos, excluidos: Set<matId> }

  function lanzarReclamacion() {
    const candidatos = materialesReclamablesCQ(capitulos);
    if (candidatos.length === 0) { alert('No hay materiales certificados con documentación pendiente ahora mismo.'); return; }
    setReclamacion({ candidatos, excluidos: new Set() });
  }
  function toggleExcluidoReclamacion(matId) {
    setReclamacion(r => {
      const excluidos = new Set(r.excluidos);
      excluidos.has(matId) ? excluidos.delete(matId) : excluidos.add(matId);
      return { ...r, excluidos };
    });
  }
  function enviarReclamacion() {
    const incluidos = reclamacion.candidatos.filter(c => !reclamacion.excluidos.has(c.matId));
    const { asunto, cuerpo } = generarCorreoReclamacionCQ(incluidos);
    const mailto = `mailto:?subject=${encodeURIComponent(asunto)}&body=${encodeURIComponent(cuerpo)}`;
    // location.href (no window.open) — en PWA standalone iOS/Android, window.open con un
    // esquema mailto puede dejar una pestaña en blanco abierta en vez de lanzar el cliente.
    if (mailto.length > 1800) alert('El correo es largo: puede que tu cliente de correo recorte el texto. Revisa el cuerpo antes de enviarlo.');
    window.location.href = mailto;
    setReclamacion(null);
  }

  function guardar(caps) { onSave({ ...obra, materialesCQ: caps }); }

  function lanzarImportacion() {
    importarExcelCQ((caps, nombreArchivo, noReconocidas) => setImportado({ capitulos: caps, nombreArchivo, noReconocidas }));
  }
  function confirmarImportacion() {
    guardar(importado.capitulos);
    setImportado(null);
  }

  function lanzarImportacionCert() {
    importarCertificacionCQ((partidas, sheetName, nombreArchivo) => {
      const planos = materialesPlanosCQ(capitulos);
      const emparejadas = [];
      const sinEmparejar = [];
      for (const p of partidas) {
        const sug = sugerirMaterialCQParaPartida(p.titulo, planos);
        if (sug) emparejadas.push({ partida: p, material: sug.material, score: sug.score });
        else sinEmparejar.push(p);
      }
      setImportadoCert({ partidas, sheetName, nombreArchivo, fuente: '', emparejadas, sinEmparejar, excluidas: new Set(), altas: {} });
    });
  }
  function confirmarImportacionCert() {
    const { partidas, sheetName, fuente, emparejadas, excluidas, altas } = importadoCert;
    if (!fuente.trim()) return; // el botón ya está deshabilitado sin fuente — por si acaso
    const nuevaCert = nuevaCertificacionCQ(partidas, fuente, sheetName);
    // Si varias partidas casan con el mismo material, se queda con la de mayor % este mes.
    const porMaterial = new Map();
    for (const e of emparejadas) {
      if (excluidas.has(e.partida.codigo)) continue;
      const actual = porMaterial.get(e.material.matId);
      if (!actual || e.partida.pctMes > actual.partida.pctMes) porMaterial.set(e.material.matId, e);
    }
    let capitulosActualizados = capitulos.map(c => ({
      ...c,
      prs: c.prs.map(p => ({
        ...p,
        materiales: p.materiales.map(m => {
          const e = porMaterial.get(m.id);
          if (!e) return m;
          const sinEstaFuente = (m.certCodigos || []).filter(v => v.fuente !== fuente);
          return { ...m, certCodigos: [...sinEstaFuente, { fuente, mes: sheetName, codigo: e.partida.codigo, titulo: e.partida.titulo, pctMes: e.partida.pctMes }] };
        }),
      })),
    }));
    // Altas nuevas: partidas certificadas sin material equivalente que Jan ha marcado para dar
    // de alta — se crean dentro de un proceso "Sin proceso" del capítulo elegido (se crea si no
    // existe), ya con el aviso de certificación puesto, porque nacen precisamente de esa partida.
    for (const [codigoPartida, capId] of Object.entries(altas)) {
      const partida = partidas.find(p => p.codigo === codigoPartida);
      if (!partida) continue;
      const nuevoMat = {
        ...nuevoMaterialCQ(),
        nombre: partida.titulo,
        certCodigos: [{ fuente, mes: sheetName, codigo: partida.codigo, titulo: partida.titulo, pctMes: partida.pctMes }],
      };
      capitulosActualizados = capitulosActualizados.map(c => {
        if (c.id !== capId) return c;
        const prSinProceso = c.prs.find(p => !p.codigo && p.titulo === 'Sin proceso');
        if (prSinProceso) {
          return { ...c, prs: c.prs.map(p => p.id !== prSinProceso.id ? p : { ...p, materiales: [...p.materiales, nuevoMat] }) };
        }
        return { ...c, prs: [...c.prs, { id: uid(), codigo: '', titulo: 'Sin proceso', materiales: [nuevoMat] }] };
      });
    }
    onSave({ ...obra, materialesCQ: capitulosActualizados, certificacionesCQ: [...(obra.certificacionesCQ || []), nuevaCert] });
    setImportadoCert(null);
  }
  function toggleExcluidaCert(codigo) {
    setImportadoCert(ic => {
      const excluidas = new Set(ic.excluidas);
      excluidas.has(codigo) ? excluidas.delete(codigo) : excluidas.add(codigo);
      return { ...ic, excluidas };
    });
  }
  function setAltaCert(codigo, capId) {
    setImportadoCert(ic => {
      const altas = { ...ic.altas };
      if (capId) altas[codigo] = capId; else delete altas[codigo];
      return { ...ic, altas };
    });
  }

  function addCapitulo() {
    const nuevo = nuevoCapituloCQ();
    guardar([...capitulos, nuevo]);
    setAbierto(a => ({ ...a, [nuevo.id]: true }));
    setEditCap(nuevo.id);
  }
  function delCapitulo(capId) { guardar(capitulos.filter(c => c.id !== capId)); setConfirmacion(null); }
  function setTituloCap(capId, titulo) { guardar(capitulos.map(c => c.id === capId ? { ...c, titulo } : c)); }
  function setCodigoCap(capId, codigo) { guardar(capitulos.map(c => c.id === capId ? { ...c, codigo } : c)); }

  function addPr(capId) {
    guardar(capitulos.map(c => c.id !== capId ? c : { ...c, prs: [...c.prs, nuevoPrCQ()] }));
  }
  function delPr(capId, prId) {
    guardar(capitulos.map(c => c.id !== capId ? c : { ...c, prs: c.prs.filter(p => p.id !== prId) }));
    setConfirmacion(null);
  }
  function setPr(capId, prId, patch) {
    guardar(capitulos.map(c => c.id !== capId ? c : { ...c, prs: c.prs.map(p => p.id === prId ? { ...p, ...patch } : p) }));
  }

  function addMaterial(capId, prId, pr) {
    const numero = pr.codigo ? `${pr.codigo}.${pr.materiales.length + 1}` : '';
    guardar(capitulos.map(c => c.id !== capId ? c : {
      ...c, prs: c.prs.map(p => p.id !== prId ? p : { ...p, materiales: [...p.materiales, nuevoMaterialCQ(numero, pr.codigo)] }),
    }));
  }
  function delMaterial(capId, prId, matId) {
    guardar(capitulos.map(c => c.id !== capId ? c : {
      ...c, prs: c.prs.map(p => p.id !== prId ? p : { ...p, materiales: p.materiales.filter(m => m.id !== matId) }),
    }));
    setConfirmacion(null);
  }
  function setMaterial(capId, prId, matId, nuevoMat) {
    guardar(capitulos.map(c => c.id !== capId ? c : {
      ...c, prs: c.prs.map(p => p.id !== prId ? p : { ...p, materiales: p.materiales.map(m => m.id === matId ? nuevoMat : m) }),
    }));
  }
  function quitarCertMaterial(capId, prId, matId, fuente) {
    guardar(capitulos.map(c => c.id !== capId ? c : {
      ...c, prs: c.prs.map(p => p.id !== prId ? p : {
        ...p, materiales: p.materiales.map(m => m.id !== matId ? m : { ...m, certCodigos: (m.certCodigos || []).filter(v => v.fuente !== fuente) }),
      }),
    }));
  }

  const matEditando = editandoMaterial
    ? capitulos.find(c => c.id === editandoMaterial.capId)?.prs.find(p => p.id === editandoMaterial.prId)?.materiales.find(m => m.id === editandoMaterial.matId)
    : null;

  return (
    <div>
      <p style={{ fontSize: 13, color: '#6B6B66', lineHeight: 1.5, marginBottom: 14 }}>
        Documentación de control de calidad por material: capítulo → proceso (PR_XXXX) → material, con el estado de cada documento (trazabilidad, DdP, CE, CCRR…). Equivale al Excel <em>_Seguiment_CQ</em>.
      </p>

      <div style={{ marginBottom: 14, display: 'flex', gap: 8, flexWrap: 'wrap' }}>
        <Btn onClick={lanzarImportacion}>⇪ Importar desde Excel (_Seguiment_CQ.xlsm)</Btn>
        <Btn onClick={lanzarImportacionCert}>📋 Importar certificación mensual</Btn>
        <Btn onClick={lanzarReclamacion}>✉ Generar correo de reclamación</Btn>
      </div>

      {capitulos.length === 0 ? (
        <div style={{ textAlign: 'center', padding: '30px 20px' }}>
          <p style={{ fontSize: 13, color: '#9B9B97', marginBottom: 14 }}>Sin capítulos todavía.</p>
          <Btn primary onClick={addCapitulo}>+ Añadir capítulo</Btn>
        </div>
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 7 }}>
          {capitulos.map(c => {
            const open = abierto[c.id];
            const r = resumenCapituloCQ(c);
            return (
              <div key={c.id} style={{ background: '#fff', border: `1px solid ${open ? '#D8D7D1' : '#EDECE7'}`, borderRadius: 10, overflow: 'hidden' }}>
                <div style={{ padding: isMobile ? '10px 12px' : '10px 14px', display: 'flex', alignItems: 'center', gap: 9 }}>
                  {editCap === c.id
                    ? <input autoFocus placeholder="00" value={c.codigo} onChange={e => setCodigoCap(c.id, e.target.value)}
                        style={{ ...NUM, width: 36, fontSize: 12, padding: '4px 6px', flexShrink: 0 }} />
                    : c.codigo && <span onClick={() => setAbierto(a => ({ ...a, [c.id]: !a[c.id] }))}
                        style={{ ...NUM, fontSize: 11.5, fontWeight: 700, color: '#8A8A85', flexShrink: 0, minWidth: 22, cursor: 'pointer' }}>{c.codigo}</span>}

                  {editCap === c.id
                    ? <input autoFocus={!c.codigo} value={c.titulo} onChange={e => setTituloCap(c.id, e.target.value)} onBlur={() => setEditCap(null)}
                        style={{ flex: 1, fontSize: 13, fontWeight: 600, padding: '4px 8px' }} />
                    : <span onClick={() => setAbierto(a => ({ ...a, [c.id]: !a[c.id] }))}
                        style={{ flex: 1, fontSize: 13.5, fontWeight: 600, color: '#141412', cursor: 'pointer', lineHeight: 1.35, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{c.titulo}</span>}

                  <span onClick={() => setAbierto(a => ({ ...a, [c.id]: !a[c.id] }))} style={{ ...NUM, fontSize: 10, fontWeight: 600, color: '#BFBEB9', flexShrink: 0, cursor: 'pointer' }}>
                    {r.total} mat.
                  </span>
                  {r.f > 0 && <Pill label={`F·${r.f}`} bg={ESTADOS_DOC_CQ.F.bg} color={ESTADOS_DOC_CQ.F.color} />}

                  <button onClick={e => { e.stopPropagation(); setEditCap(editCap === c.id ? null : c.id); }} title="Editar"
                    style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#C5C4BE', fontSize: 12, lineHeight: 1, padding: '0 2px', flexShrink: 0 }}>✎</button>
                  <button onClick={e => { e.stopPropagation(); setConfirmacion({ titulo: 'Eliminar capítulo', texto: `Vas a eliminar "${c.titulo}" y todos sus procesos y materiales.`, onSi: () => delCapitulo(c.id) }); }}
                    style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 16, lineHeight: 1, padding: '0 2px', flexShrink: 0 }}>×</button>
                  <Icon name="chevronRight" size={11} onClick={() => setAbierto(a => ({ ...a, [c.id]: !a[c.id] }))}
                    style={{ color: '#C4C3BE', cursor: 'pointer', flexShrink: 0, transition: 'transform .2s', transform: open ? 'rotate(90deg)' : 'none' }} />
                </div>

                {open && (
                  <div className="fade" style={{ padding: isMobile ? '2px 12px 12px' : '2px 14px 12px', borderTop: '1px solid #F2F1ED' }}>
                    {c.prs.map(pr => (
                      <div key={pr.id} style={{ marginTop: 11, paddingTop: 11, borderTop: '1px solid #F5F4F0' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 7 }}>
                          <input placeholder="Código (ej. 1711)" value={pr.codigo} onChange={e => setPr(c.id, pr.id, { codigo: e.target.value })}
                            style={{ ...NUM, width: 80, fontSize: 11.5, fontWeight: 600, padding: '4px 7px', color: '#6B6B66' }} />
                          <input placeholder="Nombre del proceso" value={pr.titulo} onChange={e => setPr(c.id, pr.id, { titulo: e.target.value })}
                            style={{ flex: 1, fontSize: 12.5, fontWeight: 600, padding: '4px 8px' }} />
                          {PERFILES_PROCESO_CQ[pr.codigo] && (
                            <span title={`Los materiales nuevos de este proceso parten con las F/V de ${PERFILES_PROCESO_CQ[pr.codigo].muestras} materiales ya vistos en obras anteriores`}
                              style={{ fontSize: 10.5, color: '#8A8A85', background: '#F2F1ED', borderRadius: 12, padding: '2px 8px', flexShrink: 0, whiteSpace: 'nowrap' }}>
                              perfil ({PERFILES_PROCESO_CQ[pr.codigo].muestras})
                            </span>
                          )}
                          <button onClick={() => setConfirmacion({ titulo: 'Eliminar proceso', texto: `Vas a eliminar "${pr.titulo}" y sus materiales.`, onSi: () => delPr(c.id, pr.id) })}
                            style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 15, lineHeight: 1, padding: '0 3px', flexShrink: 0 }}>×</button>
                        </div>

                        {pr.materiales.map(m => {
                          const r2 = resumenMaterialCQ(m);
                          const accent = r2.f > 0 ? ESTADOS_DOC_CQ.F.dot : (r2.p > 0 || r2.c > 0) ? ESTADOS_DOC_CQ.P.dot : r2.x > 0 ? ESTADOS_DOC_CQ.X.dot : '#E5E4DF';
                          return (
                            <div key={m.id} style={{ display: 'flex', gap: 9, alignItems: 'center', padding: '7px 0 7px 10px' }}>
                              <div style={{ width: 3, alignSelf: 'stretch', borderRadius: 2, background: accent, flexShrink: 0 }} />
                              <div onClick={() => setEditandoMaterial({ capId: c.id, prId: pr.id, matId: m.id, codigoProceso: pr.codigo })}
                                style={{ flex: 1, minWidth: 0, display: 'flex', alignItems: 'center', gap: 8, cursor: 'pointer' }}>
                                {m.numero && <span style={{ ...NUM, fontSize: 10.5, fontWeight: 700, color: '#BFBEB9', flexShrink: 0 }}>{m.numero}</span>}
                                <span style={{ flex: 1, fontSize: 13, color: '#18180F', lineHeight: 1.4, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{m.nombre}</span>
                                {(() => {
                                  const act = actividadCertMaterialCQ(m);
                                  if (!act) return null;
                                  return (
                                    <span onClick={e => { e.stopPropagation(); quitarCertMaterial(c.id, pr.id, m.id, act.fuente); }}
                                      title={`Certificado en "${act.titulo}" (${act.mes}, ${act.fuente}) — ${act.pctMes}% este mes. Clic para quitar el aviso.`}
                                      style={{ fontSize: 10.5, padding: '2px 8px', borderRadius: 20, fontWeight: 600, whiteSpace: 'nowrap', flexShrink: 0, cursor: 'pointer', background: '#E7F0FB', color: '#1F4E8A' }}>
                                      📋 {act.pctMes}%
                                    </span>
                                  );
                                })()}
                                <ResumenBadgesCQ r={r2} />
                              </div>
                              <button onClick={() => setConfirmacion({ titulo: 'Eliminar material', texto: `Vas a eliminar "${m.nombre}".`, onSi: () => delMaterial(c.id, pr.id, m.id) })}
                                style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 15, lineHeight: 1, padding: '0 3px', flexShrink: 0 }}>×</button>
                            </div>
                          );
                        })}
                        <button onClick={() => addMaterial(c.id, pr.id, pr)}
                          style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 6, width: '100%', padding: '6px', marginTop: 4, borderRadius: 7, border: '1.5px dashed #E5E4DF', background: '#FAFAF8', cursor: 'pointer', fontSize: 12, color: '#8A8A85' }}>
                          + Añadir material
                        </button>
                      </div>
                    ))}
                    <button onClick={() => addPr(c.id)}
                      style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 6, width: '100%', padding: '7px', marginTop: 11, borderRadius: 8, border: '1.5px dashed #E0DFD9', background: 'transparent', cursor: 'pointer', fontSize: 12.5, color: '#8A8A85' }}>
                      + Añadir proceso (PR_XXXX)
                    </button>
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}

      {capitulos.length > 0 && (
        <button onClick={addCapitulo}
          style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 6, width: '100%', padding: '10px', borderRadius: 9, border: '1.5px dashed #E0DFD9', background: 'transparent', cursor: 'pointer', fontSize: 12.5, color: '#8A8A85', fontWeight: 500, marginTop: 8 }}>
          + Añadir capítulo
        </button>
      )}

      {matEditando && (
        <ModalMaterialCQ
          material={matEditando}
          codigoProceso={editandoMaterial.codigoProceso}
          onChange={nuevoMat => setMaterial(editandoMaterial.capId, editandoMaterial.prId, editandoMaterial.matId, nuevoMat)}
          onDelete={() => delMaterial(editandoMaterial.capId, editandoMaterial.prId, editandoMaterial.matId)}
          onClose={() => setEditandoMaterial(null)}
        />
      )}

      {importado && (() => {
        const totalPrs = importado.capitulos.reduce((s, c) => s + c.prs.length, 0);
        const totalMats = importado.capitulos.reduce((s, c) => s + c.prs.reduce((s2, p) => s2 + p.materiales.length, 0), 0);
        return (
          <Modal title="Importar desde Excel" onClose={() => setImportado(null)}
            footer={<>
              <Btn onClick={() => setImportado(null)}>Cancelar</Btn>
              <Btn primary onClick={confirmarImportacion}>Importar y sustituir</Btn>
            </>}>
            <p style={{ fontSize: 13, color: '#3A3A36', lineHeight: 1.5, marginBottom: 10 }}>
              Se ha leído <strong>{importado.nombreArchivo}</strong>:
            </p>
            <ul style={{ fontSize: 13, color: '#3A3A36', lineHeight: 1.8, paddingLeft: 20, marginBottom: 12 }}>
              <li><strong>{importado.capitulos.length}</strong> capítulos</li>
              <li><strong>{totalPrs}</strong> procesos (PR_XXXX)</li>
              <li><strong>{totalMats}</strong> materiales</li>
            </ul>
            {capitulos.length > 0 && (
              <p style={{ fontSize: 12.5, color: '#8A1F1F', background: '#FDECEC', border: '1px solid #F9CACA', borderRadius: 8, padding: '8px 10px', lineHeight: 1.5, marginBottom: 10 }}>
                Ya hay {capitulos.length} capítulo(s) cargados en esta obra: se sustituirán por completo por lo importado.
              </p>
            )}
            {importado.noReconocidas?.length > 0 && (
              <div style={{ fontSize: 12.5, color: '#7C4A00', background: '#FEF3DB', border: '1px solid #F5DFA8', borderRadius: 8, padding: '8px 10px', lineHeight: 1.5 }}>
                {importado.noReconocidas.length} fila(s) con contenido que no se han reconocido ni como proceso (PR_XXXX) ni como material — puede que falte algo. Revísalas en el Excel original:
                <ul style={{ margin: '6px 0 0', paddingLeft: 18 }}>
                  {importado.noReconocidas.slice(0, 8).map((t, i) => <li key={i}>{t}</li>)}
                  {importado.noReconocidas.length > 8 && <li>… y {importado.noReconocidas.length - 8} más</li>}
                </ul>
              </div>
            )}
          </Modal>
        );
      })()}

      {importadoCert && (
        <Modal title="Importar certificación mensual" onClose={() => setImportadoCert(null)} wide
          footer={<>
            <Btn onClick={() => setImportadoCert(null)}>Cancelar</Btn>
            <Btn primary disabled={!importadoCert.fuente.trim()} onClick={confirmarImportacionCert}>
              Importar{(() => {
                const nMarcar = importadoCert.emparejadas.length - importadoCert.excluidas.size;
                const nAltas = Object.keys(importadoCert.altas).length;
                const partes = [];
                if (nMarcar) partes.push(`marca ${nMarcar}`);
                if (nAltas) partes.push(`da de alta ${nAltas}`);
                return partes.length ? ` (${partes.join(' · ')})` : '';
              })()}
            </Btn>
          </>}>
          <p style={{ fontSize: 13, color: '#3A3A36', lineHeight: 1.5, marginBottom: 10 }}>
            Se ha leído <strong>{importadoCert.nombreArchivo}</strong> (hoja "{importadoCert.sheetName}"): <strong>{importadoCert.partidas.length}</strong> partida(s) con actividad nueva este mes. Indica a qué subcontratista pertenece.
          </p>
          <input placeholder="Subcontratista / fuente (ej. SURIS, CERTIS) — obligatorio" value={importadoCert.fuente}
            onChange={e => setImportadoCert(ic => ({ ...ic, fuente: e.target.value }))}
            style={{ width: '100%', fontSize: 13, marginBottom: 4 }} />
          <p style={{ fontSize: 11, color: '#9B9B97', margin: '0 0 10px' }}>
            Necesario para no mezclar la actividad de distintos subcontratistas en el mismo material.
          </p>

          <div style={{ fontSize: 11.5, fontWeight: 700, color: '#8A8A85', marginBottom: 6, textTransform: 'uppercase', letterSpacing: '.03em' }}>
            Emparejadas con un material ({importadoCert.emparejadas.length})
          </div>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 5, marginBottom: 14 }}>
            {importadoCert.emparejadas.length === 0 && <p style={{ fontSize: 12.5, color: '#9B9B97' }}>Ninguna partida se pareció lo bastante a un material ya dado de alta.</p>}
            {importadoCert.emparejadas.map(e => {
              const excluida = importadoCert.excluidas.has(e.partida.codigo);
              return (
                <label key={e.partida.codigo} style={{ display: 'flex', alignItems: 'center', gap: 9, padding: '7px 9px', borderRadius: 8, background: excluida ? '#F7F6F3' : '#EDF5E8', border: `1px solid ${excluida ? '#EDECE7' : '#D7EBCB'}`, cursor: 'pointer', opacity: excluida ? 0.55 : 1 }}>
                  <input type="checkbox" checked={!excluida} onChange={() => toggleExcluidaCert(e.partida.codigo)} style={{ flexShrink: 0 }} />
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontSize: 12.5, fontWeight: 600, color: '#18180F', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                      {e.material.nombre} <span style={{ fontWeight: 400, color: '#9B9B97' }}>({e.material.capTitulo})</span>
                    </div>
                    <div style={{ fontSize: 11, color: '#6B6B66', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>← "{e.partida.titulo}" · {e.partida.pctMes}% este mes</div>
                  </div>
                </label>
              );
            })}
          </div>

          {importadoCert.sinEmparejar.length > 0 && (
            <>
              <div style={{ fontSize: 11.5, fontWeight: 700, color: '#8A8A85', marginBottom: 6, textTransform: 'uppercase', letterSpacing: '.03em' }}>
                Certificadas sin material identificado ({importadoCert.sinEmparejar.length})
              </div>
              <p style={{ fontSize: 11.5, color: '#9B9B97', lineHeight: 1.5, marginTop: 0, marginBottom: 8 }}>
                No todas necesitan un material en Materiales CQ (muchas partidas de obra civil no llevan documentación aparte) — da de alta solo las que reconozcas como un material que sí hay que seguir.
              </p>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 4, marginBottom: 6 }}>
                {importadoCert.sinEmparejar.slice(0, 40).map((p, i) => {
                  const alta = importadoCert.altas[p.codigo];
                  return (
                    <div key={i} style={{ display: 'flex', alignItems: 'center', gap: 8, padding: '5px 9px', borderRadius: 7, background: alta ? '#EDF5E8' : 'transparent' }}>
                      <span style={{ flex: 1, fontSize: 12, color: '#6B6B66', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                        {p.titulo} <span style={{ color: '#BFBEB9' }}>({p.pctMes}%)</span>
                      </span>
                      <select value={alta || ''} onChange={e => setAltaCert(p.codigo, e.target.value)}
                        style={{ fontSize: 11, padding: '3px 5px', maxWidth: 170, flexShrink: 0, color: alta ? '#2D5E10' : '#9B9B97' }}>
                        <option value="">+ Dar de alta en…</option>
                        {capitulos.map(cap => <option key={cap.id} value={cap.id}>{cap.titulo}</option>)}
                      </select>
                    </div>
                  );
                })}
                {importadoCert.sinEmparejar.length > 40 && <p style={{ fontSize: 11.5, color: '#9B9B97', margin: '4px 0 0' }}>… y {importadoCert.sinEmparejar.length - 40} más (no mostradas aquí, pero quedan en el histórico de la certificación).</p>}
              </div>
            </>
          )}

          <p style={{ fontSize: 11.5, color: '#9B9B97', lineHeight: 1.5, marginTop: 12 }}>
            El emparejamiento es por similitud de texto, no siempre acierta: desmarca las que no correspondan. En cualquier material ya marcado, un clic en el aviso 📋 lo quita.
          </p>
        </Modal>
      )}

      {reclamacion && (() => {
        const porCapitulo = agruparPorCapituloCQ(reclamacion.candidatos);
        const nIncluidos = reclamacion.candidatos.length - reclamacion.excluidos.size;
        return (
          <Modal title="Correo de reclamación" onClose={() => setReclamacion(null)} wide
            footer={<>
              <Btn onClick={() => setReclamacion(null)}>Cancelar</Btn>
              <Btn primary disabled={nIncluidos === 0} onClick={enviarReclamacion}>✉ Abrir correo con {nIncluidos} material(es)</Btn>
            </>}>
            <p style={{ fontSize: 13, color: '#3A3A36', lineHeight: 1.5, marginBottom: 12 }}>
              Materiales ya certificados con documentación pendiente. Desmarca los que no quieras incluir — se abrirá tu cliente de correo con el asunto y el texto ya rellenados, para que elijas el destinatario y lo revises antes de enviar.
            </p>
            {[...porCapitulo.entries()].map(([capTitulo, mats]) => (
              <div key={capTitulo} style={{ marginBottom: 12 }}>
                <div style={{ fontSize: 11.5, fontWeight: 700, color: '#8A8A85', marginBottom: 5, textTransform: 'uppercase', letterSpacing: '.03em' }}>{capTitulo}</div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                  {mats.map(c => {
                    const excluido = reclamacion.excluidos.has(c.matId);
                    return (
                      <label key={c.matId} style={{ display: 'flex', alignItems: 'flex-start', gap: 9, padding: '7px 9px', borderRadius: 8, background: excluido ? '#F7F6F3' : '#FDECEC', border: `1px solid ${excluido ? '#EDECE7' : '#F9CACA'}`, cursor: 'pointer', opacity: excluido ? 0.55 : 1 }}>
                        <input type="checkbox" checked={!excluido} onChange={() => toggleExcluidoReclamacion(c.matId)} style={{ marginTop: 3, flexShrink: 0 }} />
                        <div style={{ flex: 1, minWidth: 0 }}>
                          <div style={{ fontSize: 12.5, fontWeight: 600, color: '#18180F' }}>{c.numero ? c.numero + ' ' : ''}{c.nombre}</div>
                          <div style={{ fontSize: 11, color: '#6B6B66' }}>Falta: {c.faltantes.join(', ')}</div>
                        </div>
                      </label>
                    );
                  })}
                </div>
              </div>
            ))}
          </Modal>
        );
      })()}

      {confirmacion && <ConfirmMini titulo={confirmacion.titulo} texto={confirmacion.texto} onSi={confirmacion.onSi} onNo={() => setConfirmacion(null)} />}
    </div>
  );
}

// ── Lectura automática de actas de probeta (PDF) ──────────────────────────────
// Heurística por expresiones regulares sobre el texto del PDF: cada laboratorio
// usa un formato distinto, así que esto es una primera estimación — todos los
// campos quedan editables en el modal de revisión antes de guardar.
function fileToBase64(file) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.onerror = rej;
    r.readAsDataURL(file);
  });
}

function blobToBase64(blob) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.onerror = rej;
    r.readAsDataURL(blob);
  });
}

async function pdfFileToTexto(file) {
  const lib = await loadPdfJs();
  const ab = await file.arrayBuffer();
  const pdf = await lib.getDocument({ data: new Uint8Array(ab) }).promise;
  let texto = '';
  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const content = await page.getTextContent();
    texto += content.items.map(it => it.str).join(' ') + '\n';
  }
  return texto;
}

function normalizarFechaActa(s) {
  const m = s.match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/);
  if (!m) return '';
  let [, d, mo, y] = m;
  if (y.length === 2) y = '20' + y;
  return `${y}-${mo.padStart(2, '0')}-${d.padStart(2, '0')}`;
}

// Suma días a una fecha ISO (yyyy-mm-dd). Trabaja en UTC de principio a fin — con hora
// local + toISOString() un usuario en España (UTC+1) se encontraba la fecha desplazada
// un día hacia atrás (medianoche local cae en el día anterior en UTC).
function sumarDiasISO(iso, dias) {
  if (!iso || !Number.isFinite(dias)) return '';
  const [y, m, d] = iso.split('-').map(Number);
  if (!y || !m || !d) return '';
  const dt = new Date(Date.UTC(y, m - 1, d));
  dt.setUTCDate(dt.getUTCDate() + dias);
  return dt.toISOString().slice(0, 10);
}

// Días naturales entre dos fechas ISO (yyyy-mm-dd), en UTC para evitar líos de horario de verano
function diasEntreISO(isoA, isoB) {
  const [ya, ma, da] = isoA.split('-').map(Number);
  const [yb, mb, db] = isoB.split('-').map(Number);
  const a = Date.UTC(ya, ma - 1, da);
  const b = Date.UTC(yb, mb - 1, db);
  return Math.round(Math.abs(b - a) / 86400000);
}

// Extrae la tabla "Probeta / Edad / Fecha de ensayo / Carga de rotura / Tensión de rotura"
// que llevan las actas de ruptura de probetas (normativa UNE EN 12390), y la reparte en las
// mismas columnas fijas que lleváis en el Excel: una resistencia a 7 días, dos probetas a
// 28 días (la edad determinante del cumplimiento) y una a 56 días. En vez de fiarnos de dónde
// cae en el texto el valor "Tensión media" ya impreso en el PDF, agrupamos por edad y
// calculamos nosotros mismos la media de cada grupo.
// Cada laboratorio ordena "edad" y "fecha de ensayo" de forma distinta (TPF: edad antes que
// fecha; LABOCAT: fecha antes que edad), así que probamos las dos combinaciones a la vez.
function extraerTablaRoturas(texto) {
  const idxNotas = texto.search(/notas/i);
  const zona = idxNotas >= 0 ? texto.slice(idxNotas) : texto;

  // Formato EPTISA: entre Edad y la Resistencia hay DOS columnas numéricas más —
  // "Curado (días)" y "Carga de rotura (kN)" — así que la regex genérica (que solo se salta
  // una) confunde la Carga de rotura con la Resistencia. Aquí anclamos por el final de fila
  // ("Dim. prob." tipo "15x15", que siempre sigue a la Resistencia) en vez de contar columnas.
  const filaEptisaRe = /(\d{1,2})\s+(\d{1,2}\/\d{1,2}\/\d{2,4})\s+(\d{1,3})\s+\d{1,3}\s+(?:\d{1,2}[.,]\d{1,2}\s+)?\d{1,4}[.,]\d{1,2}\s+(\d{1,3}[.,]\d{1,2})\s*(?:\d{1,3}[.,]\d{1,2})?\s+\d{1,2}[xX]\d{1,2}/g;
  const filasEptisa = [...zona.matchAll(filaEptisaRe)].map(m => ({
    edad: parseInt(m[3], 10),
    fecha: m[2],
    tension: parseFloat(m[4].replace(',', '.')),
  })).filter(f => Number.isFinite(f.edad) && Number.isFinite(f.tension));

  // El grupo final opcional (3-4 dígitos sin decimales) absorbe la columna "kp/cm²" que
  // algunos laboratorios imprimen justo después del N/mm² — si no se consume aquí, esos
  // dígitos sueltos confunden al motor de regex y rompe el reconocimiento de la fila siguiente.
  const filaRe = /(\d{1,2})\s+(?:(\d{1,3})\s+(\d{1,2}\/\d{1,2}\/\d{2,4})|(\d{1,2}\/\d{1,2}\/\d{2,4})\s+(\d{1,3}))\s+\d{1,4}(?:[.,]\d{1,2})?\s+(\d{1,3}[.,]\d{1,2})(?:\s+\d{3,4}(?![.,\d]))?/g;
  const filasGenerico = [...zona.matchAll(filaRe)].map(m => ({
    edad: parseInt(m[2] ?? m[5], 10),
    fecha: m[3] ?? m[4],
    tension: parseFloat(m[6].replace(',', '.')),
  })).filter(f => Number.isFinite(f.edad) && Number.isFinite(f.tension));

  // Formato SOCOTEC: fila más corta que las anteriores — "Edad  Data  Càrrega(kN)  Tensió(N/mm²)",
  // sin la columna extra que exigen filaRe/filaEptisaRe (por eso ninguna de las dos reconoce
  // sus filas). La càrrega se consume sin capturar: solo interesan edad, fecha y tensión.
  const filaSocotecRe = /(\d{1,2})\s+(\d{1,2}\/\d{1,2}\/\d{2,4})\s+\d{1,4}(?:[.,]\d{1,2})?\s+(\d{1,3}[.,]\d{1,2})/g;
  const filasSocotec = [...zona.matchAll(filaSocotecRe)].map(m => ({
    edad: parseInt(m[1], 10),
    fecha: m[2],
    tension: parseFloat(m[3].replace(',', '.')),
  })).filter(f => Number.isFinite(f.edad) && Number.isFinite(f.tension));

  const filas = filasEptisa.length ? filasEptisa : (filasGenerico.length ? filasGenerico : filasSocotec);
  if (!filas.length) return null;

  const grupos = {};
  filas.forEach(f => { (grupos[f.edad] = grupos[f.edad] || []).push(f); });
  const edades = Object.keys(grupos).map(Number).sort((a, b) => a - b);
  const media = arr => (arr.reduce((s, f) => s + f.tension, 0) / arr.length).toFixed(2);

  const edad28 = edades.includes(28) ? 28 : edades.find(e => e > 15 && e < 40);
  const grupo28 = edad28 ? grupos[edad28] : null;
  const restantes = edades.filter(e => e !== edad28);
  // Si hay varias edades tempranas (p.ej. 5 y 7 días), preferimos exactamente "7"
  const edad7 = restantes.includes(7) ? 7 : restantes.find(e => e <= 15);
  const edadLarga = restantes.filter(e => e > (edad28 || 28)).sort((a, b) => b - a)[0];

  const grupoBase = grupo28 || (edad7 && grupos[edad7]) || (edadLarga && grupos[edadLarga]);
  const edadBase = edad28 || edad7 || edadLarga;

  return {
    r7: edad7 ? media(grupos[edad7]) : '',
    r28a: grupo28?.[0] ? grupo28[0].tension.toFixed(2) : '',
    r28b: grupo28?.[1] ? grupo28[1].tension.toFixed(2) : '',
    r56: edadLarga ? media(grupos[edadLarga]) : '',
    fechaBase: grupoBase?.[0]?.fecha || '',
    edadBase,
  };
}

function extraerDatosActa(textoOriginal) {
  const t = textoOriginal.replace(/\s+/g, ' ');
  const datos = { numActa: '', refAlbaran: '', fechaHormigonado: '', resistencia7: '', resistencia28a: '', resistencia28b: '', resistencia56: '', designacion: '', localizacion: '' };

  // SOCOTEC mete un espacio entre "HA" y el guión del campo de designación ("HA -30/L/22/XC2+XA1")
  // porque el "HA" es texto fijo de la plantilla y el resto es lo que ha tecleado el laboratorio.
  const mDes = t.match(/HA\s*-\s*\d{2}\s*\/\s*[A-Z]\s*\/\s*\d{1,2}\s*\/\s*[A-Za-z0-9+]{1,6}/i)
            || t.match(/HA\s*-\s*\d{2}(?:\s*\/\s*[A-Za-z0-9+]{1,6}){0,3}/i);
  if (mDes) datos.designacion = mDes[0].toUpperCase().replace(/\s+/g, '');

  // Localización de la muestra: cada laboratorio la marca de forma distinta, así que
  // probamos tres anclas conocidas — TPF (el texto libre entre el código postal del
  // destinatario y el disclaimer "Los ensayos comprendidos"), LABOCAT (etiqueta explícita
  // "LOCALITZACIO:" hasta la línea de firma "Ciudad, a dd/mm/aaaa") y EPTISA.
  // EPTISA genera el PDF como formulario relleno (AcroForm): Peticionario/Dirección/Obra/
  // Localización salen como texto plano SEGUIDOS unos de otros, sin su etiqueta al lado (las
  // etiquetas quedan en otra parte del documento). Anclamos el final del bloque por el dominio
  // de correo del laboratorio (@eptisa.com, estable en todas las sedes) y, como Obra suele ser
  // una descripción larga del proyecto y Localización un apunte corto al final (a veces con un
  // nombre antiguo entre paréntesis, p.ej. "(Antiga Quirón) Pilares PAN 98..."), nos quedamos
  // con el último paréntesis en adelante si lo hay; si no, con el bloque entero.
  const mLocTpf = t.match(/\d{5}-[A-ZÀ-Úa-zà-ú]+\s+([A-ZÀ-ÚÑ0-9][^.]{4,160})\.\s*Los ensayos comprendidos/);
  const mLocLabocat = t.match(/LOCALITZACIO\s*:?\s*([^.]{4,160}?)\s+[A-ZÀ-Úa-zà-ú]+,\s*a\s*\d{1,2}\/\d{1,2}\/\d{2,4}/i);
  const mLocEptisa = t.match(/\d{5}\s+[A-ZÀ-Úa-zà-ú]+(?:\s+[A-ZÀ-Úa-zà-ú]+)*\s*\([A-ZÀ-Úa-zà-ú\s]+\)\s+([\s\S]{3,400}?)\s+\S+@eptisa\.com/i);
  // SOCOTEC: también es un AcroForm (etiquetas y valores desordenados, como EPTISA), pero sin
  // ancla de email. El campo "ELEMENT FORMIGONAT" aparece justo después del texto fijo "KG./M3"
  // del bloque de dosificación, y justo antes del valor de "Tipus de vehicle" (que siempre
  // empieza con mayúscula seguida de minúscula, p.ej. "Camión hormigonera" — a diferencia de la
  // localización, que el laboratorio escribe en mayúsculas).
  const mLocSocotec = t.match(/KG\.?\s*\/\s*M3\s+([A-ZÀ-ÚÑ0-9][A-ZÀ-ÚÑ0-9\s\-\/.,]{1,100}?)\s+[A-ZÀ-Ú][a-zà-ú]/);
  if (mLocTpf) datos.localizacion = mLocTpf[1].trim();
  else if (mLocLabocat) datos.localizacion = mLocLabocat[1].trim();
  else if (mLocEptisa) {
    const bloque = mLocEptisa[1].trim();
    const idxParen = bloque.lastIndexOf('(');
    datos.localizacion = (idxParen > bloque.length * 0.4 ? bloque.slice(idxParen) : bloque).trim();
  }
  else if (mLocSocotec) datos.localizacion = mLocSocotec[1].trim();

  // Cabecera "ALBARÁN Nº / MUESTRA Nº / ACTA OBRA Nº / ACTA Nº / FECHA ACTA" (formato TPF
  // Getinsa) — se reconoce por la FORMA de cada valor (no por estar junto a su etiqueta: en
  // el texto plano del PDF las etiquetas y los valores no siempre salen en el mismo orden
  // visual de la tabla).
  let fechaPresaDirecta = '';
  const mCab = t.match(/(\d{5,7})\s+([A-Z]{1,4}\.?\s?\d{4}\s?\/\s?\d+)\s+(\d{1,5})\s+(\d{4}\s?\/\s?\d+)\s+(\d{1,2}\/\d{1,2}\/\d{2,4})/);
  if (mCab) {
    datos.refAlbaran = mCab[1]; datos.numActa = mCab[3];
  } else {
    // Formato LABOCAT: "<albarán>-n ... ALBARA <fecha> DATA DE PRESA <acta> ACTA"
    const mLabocat = t.match(/(\d{3,7}-\d{1,3})[\s\S]{0,120}?ALBARA\s+(\d{1,2}\/\d{1,2}\/\d{2,4})\s+DATA DE PRESA\s+(\d{1,5})\s+ACTA/i);
    if (mLabocat) { datos.refAlbaran = mLabocat[1]; datos.numActa = mLabocat[3]; fechaPresaDirecta = mLabocat[2]; }
    else if (/eptisa/i.test(t)) {
      // Formato EPTISA: no hay "Nº de acta" en el documento — usamos el Nº de muestra (p.ej.
      // "IBHP187726") como referencia de albarán, que es el dato que de verdad identifica la
      // probeta en este formato. Aparece junto al Nº de trabajo y la Clave, en ese orden.
      const mEptisa = t.match(/\b([A-Z]{2,8}\d{5,10})\s+(\d{4,6})\s+([A-Z0-9]{6,20}-\d{1,6})\b/);
      if (mEptisa) datos.refAlbaran = mEptisa[1];
    } else {
      // Formato SOCOTEC: cabecera "DATA D'ACTA / Nº ACTA / ACTA OBRA Nº / Nº ALBARAN / Nº REGISTRE".
      // Al ser un AcroForm, la etiqueta "Nº ALBARAN" aparece intercalada DENTRO de la fila de
      // valores (entre la 3ª y la 4ª); el Nº d'acta se guarda sin el prefijo de año ("2025/60727"
      // → "60727", que es como lo nombra el propio laboratorio en el nombre del PDF).
      const mSocotec = t.match(/\d{1,2}\/\d{1,2}\/\d{4}\s+\d{4}\/(\d{1,6})\s+\d{1,3}\s+(?:N[ºo]\.?\s*ALBARAN\s+)?([A-Z]{1,6}\d{4,10})\s+[A-Z0-9.\/]+/i);
      if (mSocotec) { datos.numActa = mSocotec[1]; datos.refAlbaran = mSocotec[2]; }
    }
  }

  const tabla = extraerTablaRoturas(t);
  if (tabla) {
    datos.resistencia7 = tabla.r7;
    datos.resistencia28a = tabla.r28a;
    datos.resistencia28b = tabla.r28b;
    datos.resistencia56 = tabla.r56;
    if (fechaPresaDirecta) {
      datos.fechaHormigonado = normalizarFechaActa(fechaPresaDirecta);
    } else if (tabla.fechaBase && tabla.edadBase) {
      datos.fechaHormigonado = sumarDiasISO(normalizarFechaActa(tabla.fechaBase), -tabla.edadBase);
    }
  } else {
    // Formato no tabular reconocido — mejor esfuerzo: nº de acta y el último valor N/mm² del
    // documento (mejor que nada; el usuario revisa y completa el resto a mano).
    const mActa = t.match(/(?:n[ºo.]*\s*(?:de\s*)?acta|acta\s*n[ºo.]*|referencia)\s*[:\-]?\s*([A-Za-z0-9\-\/_.]{3,})/i);
    if (mActa && !datos.numActa) datos.numActa = mActa[1];

    const resistencias = [...t.matchAll(/(\d{1,3}[.,]\d{1,2})\s*N\s*\/\s*mm/gi)].map(m => m[1].replace(',', '.'));
    if (resistencias.length) datos.resistencia28a = resistencias[resistencias.length - 1];
  }

  return datos;
}

// Valor representativo de una amasada = media de sus probetas a 28 días.
function valorAmasada(acta) {
  if (!acta) return null;
  const v = [parseFloat(acta.resistencia28a), parseFloat(acta.resistencia28b)].filter(x => !isNaN(x));
  return v.length ? v.reduce((a, b) => a + b, 0) / v.length : null;
}

// Estado de una serie/amasada individual EN VIVO contra el fck actual del elemento — nunca
// contra lo que estuviera guardado en el momento de subir el acta, para que al editar la
// designación/fck en Lotificación, el estado de Seguimiento se actualice solo.
// IMPORTANTE: esto es un aviso informativo por amasada, NO el criterio de aceptación
// normativo (que se decide por LOTE completo, ver evaluarLote más abajo) — por eso las
// etiquetas son ">= fck" / "< fck" y no "Cumple" / "No cumple". Se usa ">=" y no "≥"
// porque esta etiqueta también se pinta en el informe PDF con jsPDF, que no soporta
// ese carácter con las fuentes estándar (igual que ya pasa con los emoji, ver línea ~8723).
function evaluarActa(acta, fck) {
  if (!acta) return { key: 'pendiente', label: 'Pendiente', bg: '#F5F4F0', color: '#9B9B97' };
  const media28 = valorAmasada(acta);
  if (media28 === null) return { key: 'pendiente28', label: 'Pendiente 28 días', bg: '#FEF3DB', color: '#C47610' };
  const fckNum = parseFloat(fck);
  if (isNaN(fckNum)) return { key: 'conActa', label: 'Con acta', bg: '#EEEDE7', color: '#52524E' };
  return media28 >= fckNum
    ? { key: 'cumple', label: '>= fck', bg: '#E8F5E0', color: '#2D5E10' }
    : { key: 'noCumple', label: '< fck', bg: '#FDECEC', color: '#8A1F1F' };
}

// El CE limita el recorrido relativo entre las probetas de una misma amasada (asegura que
// los ensayos son fiables): máximo 13% con 2 probetas. Si se supera, la amasada es sospechosa
// y conviene revisarla aunque su media cumpla.
function recorridoRelativoOk(acta) {
  const v = [parseFloat(acta?.resistencia28a), parseFloat(acta?.resistencia28b)].filter(x => !isNaN(x));
  if (v.length < 2) return null; // no evaluable con una sola probeta
  const max = Math.max(...v), min = Math.min(...v);
  return max ? (max - min) / max <= 0.13 : null;
}

// Coeficientes Kn — Código Estructural, Tabla 57.5.4.3.b (caso sin DCOR, hasta la 36ª amasada).
const KN_ACEPTACION = { 3: 0.89, 4: 0.91, 5: 0.93, 6: 0.94, 7: 0.95, 8: 0.96, 9: 0.97, 10: 0.98 };
function knPorAmasadas(n) { return n > 10 ? 1 : (KN_ACEPTACION[n] ?? null); }

// Criterio de aceptación NORMATIVO — se decide por LOTE completo (Código Estructural
// art. 57.5.4.3), no por cada amasada por separado:
//  · Con DCOR (caso 0): control de identificación, cada amasada debe cumplir xi ≥ fck.
//  · Sin DCOR, hasta la 36ª amasada (caso 3, el habitual): f(x1) = x1·Kn ≥ fck, donde x1 es
//    el valor MÍNIMO (no la media) de las amasadas del lote y Kn depende de N.
// Se calcula en vivo a partir de las actas de las series del lote, igual que evaluarActa.
function evaluarLote(lote, elemento) {
  const fck = parseFloat(elemento?.fck);
  const series = lote?.series || [];
  const valores = series.map(s => valorAmasada(s.acta)).filter(v => v !== null);
  const N = valores.length;

  if (!N) return { key: 'pendiente', label: 'Sin resultados', bg: '#F5F4F0', color: '#9B9B97' };
  if (N < series.length) return { key: 'incompleto', label: `Incompleto (${N}/${series.length})`, bg: '#FEF3DB', color: '#C47610' };
  if (isNaN(fck)) return { key: 'sinFck', label: 'Falta fck', bg: '#EEEDE7', color: '#52524E' };

  if (elemento.conDOR) {
    const fallan = valores.filter(v => v < fck).length;
    return fallan
      ? { key: 'noCumple', label: `No cumple (${fallan} amasada${fallan > 1 ? 's' : ''} < fck)`, bg: '#FDECEC', color: '#8A1F1F', N }
      : { key: 'cumple', label: 'Cumple', bg: '#E8F5E0', color: '#2D5E10', N };
  }

  const x1 = Math.min(...valores);
  const kn = knPorAmasadas(N);
  if (kn === null) return { key: 'insuficiente', label: `N=${N}: insuficiente`, bg: '#FEF3DB', color: '#C47610', N };

  const fest = x1 * kn;
  return fest >= fck
    ? { key: 'cumple', label: 'Cumple', bg: '#E8F5E0', color: '#2D5E10', fest, x1, kn, N }
    : { key: 'noCumple', label: `No cumple (fest ${fest.toFixed(1)} < fck ${fck})`, bg: '#FDECEC', color: '#8A1F1F', fest, x1, kn, N };
}

// Detecta si el PDF recién leído es en realidad una actualización de un acta que YA está
// subida en este elemento (el mismo albarán/acta, normalmente porque el laboratorio manda
// primero el resultado a 7 días y más tarde reenvía el mismo documento con el de 28 añadido).
// Se identifica por Ref. albarán (más fiable) o, si no hay, por Nº de acta.
function buscarActaExistente(elemento, datos) {
  for (const lote of elemento?.lotes || []) {
    for (const serie of lote.series || []) {
      const acta = serie.acta;
      if (!acta) continue;
      const mismoAlbaran = datos.refAlbaran && acta.refAlbaran && acta.refAlbaran === datos.refAlbaran;
      const mismaActa = !datos.refAlbaran && datos.numActa && acta.numActa && acta.numActa === datos.numActa;
      if (mismoAlbaran || mismaActa) return { loteId: lote.id, serieId: serie.id, acta };
    }
  }
  return null;
}

// Combina los datos ya guardados de una serie con los recién leídos del PDF nuevo — un campo
// vacío en la lectura nueva no borra lo que ya había (p.ej. la localización solo suele venir
// en la primera acta, no en la que añade el resultado a 28 días).
function fusionarDatos(viejo, nuevo) {
  const resultado = { ...viejo };
  Object.keys(nuevo).forEach(k => { if (nuevo[k]) resultado[k] = nuevo[k]; });
  return resultado;
}

async function loadJsZip() {
  if (window.JSZip) return window.JSZip;
  await new Promise((res, rej) => {
    const s = document.createElement('script');
    s.src = 'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js';
    s.onload = res; s.onerror = () => rej(new Error('No se pudo cargar JSZip'));
    document.head.appendChild(s);
  });
  return window.JSZip;
}

// Descarga en un único .zip todas las actas de un elemento, listas para copiar
// en la carpeta de la lotificación en el servidor de la empresa.
async function descargarActasElemento(elemento, ref) {
  const JSZip = await loadJsZip();
  const zip = new JSZip();
  const tareas = [];
  (elemento.lotes || []).forEach(lote => {
    (lote.series || []).forEach(serie => {
      const archivo = serie.acta?.archivo;
      if (!archivo) return;
      const src = fotoSrc(archivo);
      if (!src) return;
      const sufijo = serie.acta.numActa ? '-' + serie.acta.numActa.replace(/[^A-Za-z0-9-]/g, '_') : '';
      const nombre = `Lote${lote.num}-Serie${serie.num}${sufijo}.pdf`;
      const p = (src.startsWith('data:') ? Promise.resolve(src) : fetch(src).then(r => r.blob()).then(blobToBase64))
        .then(dataUri => zip.file(nombre, dataUri.split(',')[1], { base64: true }));
      tareas.push(p);
    });
  });
  if (!tareas.length) { alert('Este elemento todavía no tiene actas adjuntas.'); return; }
  await Promise.all(tareas);
  const blob = await zip.generateAsync({ type: 'blob' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const etiqueta = ref ? `${ref} · ${elemento.nombre}` : elemento.nombre;
  a.href = url; a.download = `${etiqueta}.zip`;
  document.body.appendChild(a); a.click();
  setTimeout(() => { if (a.parentNode) document.body.removeChild(a); URL.revokeObjectURL(url); }, 10 * 60 * 1000);
}

// ── Control estadístico de hormigón ───────────────────────────────────────────
function ControlHormigon({ obra, onSave }) {
  const elementosRaw = obra.lotes || [];
  // Filtra elementos con la estructura nueva (tienen nombre y lotes con series)
  const elementos = elementosRaw.filter(e => e && e.nombre && Array.isArray(e.lotes));
  const hayAntiguos = elementosRaw.length > elementos.length;
  const [sub, setSub] = useState('lotificacion'); // lotificacion | seguimiento
  const [showNuevo, setShowNuevo] = useState(false);
  const [editando, setEditando] = useState(null); // id de l'element en edició (null = formulari de creació)
  const [elSeleccionado, setElSeleccionado] = useState(null); // elemento activo en Seguimiento (estilo pestañas LC-x)
  const [form, setForm] = useState({ nombre: '', tipo: 'flexion', volumen: '', superficie: '', conDOR: false, designacion: '', fck: '', bloqueId: '' });
  const panelAbierto = showNuevo || !!editando;
  const [confirmacion, setConfirmacion] = useState(null);

  // ── Modo de control: una sola estructura o dividido por edificios ───────────
  const modoBloques = esModoBloques(obra);
  const bloques = bloquesObra(obra);
  const [bloqueSel, setBloqueSel] = useState(null);  // edificio activo (null = el primero)
  const [showBloques, setShowBloques] = useState(false);
  const [pickInforme, setPickInforme] = useState(false);
  const bloqueActivo = modoBloques ? (bloques.find(b => b.id === bloqueSel) || bloques[0] || null) : null;
  // Elementos del edificio activo (en modo único, todos). Los que quedaron sin repartir
  // al pasar de modo único a dividido se ven en su propia pestaña "Sin asignar".
  const sinAsignar = modoBloques ? elementos.filter(e => !bloquePorId(obra, e.bloqueId)) : [];
  const elementosAmbito = !modoBloques
    ? elementos
    : bloqueSel === '__sin__' ? sinAsignar : elementos.filter(e => e.bloqueId === bloqueActivo?.id);
  const upd = (k, v) => setForm(f => {
    const next = { ...f, [k]: v };
    if (k === 'designacion') { const fckAuto = fckDesdeDesignacion(v); if (fckAuto) next.fck = fckAuto; }
    return next;
  });

  // ── Bandeja de actas: arrastras/seleccionas el PDF sobre un elemento y la app
  // lo lee sola (texto del PDF → designación, nº de acta, fecha, resistencia).
  // Todo queda editable antes de guardar — cada laboratorio tiene su formato.
  const [dragOverId, setDragOverId] = useState(null);
  const [procesando, setProcesando] = useState(0);   // nº d'actes que s'estan llegint/pujant ara mateix
  const [guardandoActa, setGuardandoActa] = useState(false);
  const [revisarActa, setRevisarActa] = useState(null);
  const fileInputRef = useRef(null);
  const objetivoRef = useRef(null);

  const tipoForm = TIPOS_ELEMENTO[form.tipo];
  const preview  = calcularLotificacion(form.tipo, form.volumen, form.superficie, form.conDOR, form.fck);

  function actualizarElemento(elementoId, campo, valor) {
    onSave({
      ...obra,
      lotes: elementos.map(e => {
        if (e.id !== elementoId) return e;
        const next = { ...e, [campo]: valor };
        if (campo === 'designacion') { const fckAuto = fckDesdeDesignacion(valor); if (fckAuto) next.fck = fckAuto; }
        return next;
      }),
    });
  }

  // ── Edificios (bloques) ────────────────────────────────────────────────────
  // Canviar de mode no toca mai els elements ja creats: en passar a dividit es
  // queden a "Sin asignar" fins que l'usuari els reparteix, i en tornar a únic
  // simplement s'ignora el `bloqueId` (es recupera tal qual si torna a dividir).
  function cambiarModo(nuevo) {
    if (nuevo === obra.hormigonModo || (nuevo === 'unico' && !modoBloques)) return;
    const next = { ...obra, hormigonModo: nuevo };
    if (nuevo === 'bloques' && !bloques.length) {
      next.hormigonBloques = [{ id: uid(), codi: 'A', nombre: 'Edificio A', creadoEn: now() }];
    }
    onSave(next);
    setBloqueSel(null);
    setShowBloques(nuevo === 'bloques');
  }

  function crearBloque() {
    const codi = codiBloqueLibre(bloques);
    const nuevo = { id: uid(), codi, nombre: `Edificio ${codi}`, creadoEn: now() };
    onSave({ ...obra, hormigonModo: 'bloques', hormigonBloques: [...bloques, nuevo] });
    setBloqueSel(nuevo.id);
  }

  function actualizarBloque(bloqueId, campo, valor) {
    onSave({
      ...obra,
      hormigonBloques: bloques.map(b => b.id !== bloqueId ? b : { ...b, [campo]: campo === 'codi' ? valor.toUpperCase().slice(0, 4) : valor }),
    });
  }

  // En eliminar un edifici els seus elements NO es perden: passen a "Sin asignar"
  // conservant lots, series i actes, per poder reassignar-los a un altre edifici.
  function eliminarBloque(bloqueId) {
    onSave({
      ...obra,
      hormigonBloques: bloques.filter(b => b.id !== bloqueId),
      lotes: elementos.map(e => e.bloqueId === bloqueId ? { ...e, bloqueId: null } : e),
    });
    setBloqueSel(null);
  }

  // Mou un element a un altre edifici i li dona el següent LC lliure d'allà — la
  // numeració d'un edifici no depèn mai de la dels altres.
  function moverElementoABloque(elementoId, bloqueId) {
    const destino = bloqueId || null;
    const resto = elementos.filter(e => e.id !== elementoId);
    const numLC = siguienteNumLC(resto, destino);
    onSave({
      ...obra,
      lotes: elementos.map(e => e.id !== elementoId ? e : { ...e, bloqueId: destino, numLC }),
    });
  }

  function asignarActa(elementoId, loteId, serieId, acta) {
    onSave({
      ...obra,
      lotes: elementos.map(e => e.id !== elementoId ? e : {
        ...e,
        lotes: (e.lotes || []).map(l => l.id !== loteId ? l : {
          ...l,
          series: (l.series || []).map(s => s.id !== serieId ? s : { ...s, acta }),
        }),
      }),
    });
  }

  function eliminarActaDeSerie(elementoId, loteId, serieId) {
    const el = elementos.find(e => e.id === elementoId);
    const lote = el?.lotes.find(l => l.id === loteId);
    const serie = lote?.series.find(s => s.id === serieId);
    if (serie?.acta?.archivo?.path) window.db?.eliminarFoto?.(serie.acta.archivo.path).catch(() => {});

    // Si el lote es extra y se queda sin ninguna acta al borrar esta, el lote entero
    // desaparece — ya no hace falta, no es parte del mínimo normativo.
    const loteQuedaVacio = lote?.extra && (lote.series || []).every(s => s.id === serieId || !s.acta);
    if (loteQuedaVacio) {
      onSave({
        ...obra,
        lotes: elementos.map(e => e.id !== elementoId ? e : { ...e, lotes: (e.lotes || []).filter(l => l.id !== loteId) }),
      });
      return;
    }
    asignarActa(elementoId, loteId, serieId, null);
  }

  // Dentro de un mismo lote, las series deben hormigonarse en un intervalo de 15 días —
  // si la nueva acta llega más de 15 días después de la última asignada a ese lote, ya
  // no entra ahí: pasa a ocupar hueco en el siguiente lote, aunque el actual no esté lleno.
  // Si ningún lote existente tiene hueco que encaje (todos llenos, o por fechas no se puede
  // agrupar), se devuelve null: el llamante crea un lote nuevo en vez de forzarlo en uno viejo.
  function primeraSeriePendiente(elemento, fechaHormigonado) {
    const lotes = elemento.lotes || [];
    if (fechaHormigonado) {
      for (const lote of lotes) {
        const serieLibre = (lote.series || []).find(s => !s.acta);
        if (!serieLibre) continue;
        let fechaMasReciente = null;
        (lote.series || []).forEach(s => {
          const f = s.acta?.fechaHormigonado;
          if (f && (!fechaMasReciente || f > fechaMasReciente)) fechaMasReciente = f;
        });
        if (!fechaMasReciente || diasEntreISO(fechaMasReciente, fechaHormigonado) <= 15) {
          return { loteId: lote.id, serieId: serieLibre.id };
        }
      }
      return null;
    }
    // Sin fecha reconocida: no se puede aplicar la regla de los 15 días, así que se ocupa
    // el primer hueco en orden.
    for (const lote of lotes) {
      for (const serie of lote.series || []) {
        if (!serie.acta) return { loteId: lote.id, serieId: serie.id };
      }
    }
    return null;
  }

  // Lote añadido a mano porque han llegado más actas de las que cubre el mínimo normativo
  // calculado al crear el elemento — se marca `extra: true` para que quede reflejado en la UI.
  function nuevoLoteExtra(elemento) {
    const lotesActuales = elemento.lotes || [];
    const maxNum = lotesActuales.reduce((m, l) => Math.max(m, l.num || 0), 0);
    const nSeries = elemento.seriesPorLote || (lotesActuales[0]?.series || []).length || 1;
    return {
      id: uid(),
      num: maxNum + 1,
      extra: true,
      series: Array.from({ length: nSeries }, (_, j) => ({ id: uid(), num: j + 1, acta: null })),
    };
  }

  function abrirSelector(elementoId) {
    objetivoRef.current = elementoId;
    fileInputRef.current && (fileInputRef.current.value = '');
    fileInputRef.current?.click();
  }

  function abrirDetalleActa(elementoId, loteId, serieId) {
    const el = elementos.find(e => e.id === elementoId);
    const serie = el?.lotes.find(l => l.id === loteId)?.series.find(s => s.id === serieId);
    if (!serie?.acta) return;
    setRevisarActa({
      elementoId, loteId, serieId,
      esNuevo: false,
      actaId: serie.acta.id,
      archivoExistente: serie.acta.archivo || null,
      datos: {
        numActa: serie.acta.numActa || '',
        refAlbaran: serie.acta.refAlbaran || '',
        fechaHormigonado: serie.acta.fechaHormigonado || '',
        resistencia7: serie.acta.resistencia7 || '',
        resistencia28a: serie.acta.resistencia28a || '',
        resistencia28b: serie.acta.resistencia28b || '',
        resistencia56: serie.acta.resistencia56 || '',
        localizacion: serie.acta.localizacion || '',
      },
    });
  }

  function onFilesElegidos(e) {
    const todos = Array.from(e.target.files || []);
    const pdfs = todos.filter(f => f.type === 'application/pdf');
    if (todos.length - pdfs.length > 0) alert('Solo se procesan archivos PDF. Se han ignorado ' + (todos.length - pdfs.length) + ' archivo(s).');
    const elementoId = objetivoRef.current;
    objetivoRef.current = null;
    if (pdfs.length && elementoId) procesarArchivosEnLote(elementoId, pdfs);
  }

  function onDropElemento(e, elementoId) {
    e.preventDefault();
    setDragOverId(null);
    const pdfs = Array.from(e.dataTransfer.files || []).filter(f => f.type === 'application/pdf');
    if (!pdfs.length) { alert('Solo se aceptan archivos PDF.'); return; }
    procesarArchivosEnLote(elementoId, pdfs);
  }

  // Adjunta de golpe todas las actas que se sueltan o se seleccionan a la vez — sin pedir
  // confirmación una por una. Primero las ordena por fecha de hormigonado (de más antigua a
  // más nueva): la asignación a lotes/series depende de ese orden cronológico (regla de los
  // 15 días), no del orden en que se hayan soltado los archivos. Las que no traen fecha
  // reconocible se procesan al final, en el orden en que llegaron.
  async function procesarArchivosEnLote(elementoId, files) {
    setProcesando(n => n + files.length);
    const errores = [];
    try {
      const leidos = await Promise.all(files.map(async file => {
        const [texto, base64] = await Promise.all([
          pdfFileToTexto(file).catch(() => ''),
          fileToBase64(file),
        ]);
        return { file, base64, datos: extraerDatosActa(texto || '') };
      }));

      leidos.sort((a, b) => {
        const fa = a.datos.fechaHormigonado, fb = b.datos.fechaHormigonado;
        if (fa && fb) return fa < fb ? -1 : fa > fb ? 1 : 0;
        if (fa) return -1;
        if (fb) return 1;
        return 0;
      });

      const elementoBase = elementos.find(e => e.id === elementoId);
      if (!elementoBase) return;
      let lotesElemento = elementoBase.lotes || [];

      for (const { file, base64, datos } of leidos) {
        try {
          const elementoActual = { ...elementoBase, lotes: lotesElemento };
          const existente = buscarActaExistente(elementoActual, datos);
          const subido = await subirFotoStorage(obra.id, uid(), base64);
          const archivo = { ...subido, nombre: file.name };

          if (existente) {
            // Mismo albarán/acta que una serie ya subida en este mismo lote de archivos o en
            // uno anterior: se actualiza esa serie (añade el 28 días que faltaba, etc.) en vez
            // de crear una acta nueva, y el PDF anterior se sustituye por este.
            if (existente.acta.archivo?.path) window.db?.eliminarFoto?.(existente.acta.archivo.path).catch(() => {});
            const datosFusionados = fusionarDatos({
              numActa: existente.acta.numActa || '',
              refAlbaran: existente.acta.refAlbaran || '',
              fechaHormigonado: existente.acta.fechaHormigonado || '',
              resistencia7: existente.acta.resistencia7 || '',
              resistencia28a: existente.acta.resistencia28a || '',
              resistencia28b: existente.acta.resistencia28b || '',
              resistencia56: existente.acta.resistencia56 || '',
              localizacion: existente.acta.localizacion || '',
            }, datos);
            lotesElemento = lotesElemento.map(l => l.id !== existente.loteId ? l : {
              ...l,
              series: (l.series || []).map(s => s.id !== existente.serieId ? s : {
                ...s,
                acta: { ...s.acta, ...datosFusionados, archivo, subidoEn: now() },
              }),
            });
            continue;
          }

          // Ningún lote existente tiene hueco que encaje (todo lleno, o por fechas no se
          // puede agrupar): se crea un lote nuevo con sus series, marcado como extra.
          let destino = primeraSeriePendiente(elementoActual, datos.fechaHormigonado);
          if (!destino) {
            const lote = nuevoLoteExtra(elementoActual);
            lotesElemento = [...lotesElemento, lote];
            destino = { loteId: lote.id, serieId: lote.series[0].id };
          }
          lotesElemento = lotesElemento.map(l => l.id !== destino.loteId ? l : {
            ...l,
            series: (l.series || []).map(s => s.id !== destino.serieId ? s : {
              ...s,
              acta: {
                id: uid(),
                archivo,
                numActa: datos.numActa,
                refAlbaran: datos.refAlbaran,
                fechaHormigonado: datos.fechaHormigonado,
                resistencia7: datos.resistencia7,
                resistencia28a: datos.resistencia28a,
                resistencia28b: datos.resistencia28b,
                resistencia56: datos.resistencia56,
                localizacion: datos.localizacion,
                subidoEn: now(),
              },
            }),
          });
        } catch (err) {
          console.error('Error procesando acta PDF:', err);
          errores.push(file.name);
        }
      }

      onSave({ ...obra, lotes: elementos.map(e => e.id === elementoId ? { ...e, lotes: lotesElemento } : e) });
      if (errores.length) alert(`No se pudieron leer ${errores.length} archivo(s): ${errores.join(', ')}.`);
    } finally {
      setProcesando(n => n - files.length);
    }
  }

  async function guardarActaDesdeModal(payload) {
    setGuardandoActa(true);
    try {
      let archivo = payload.archivoExistente || null;
      if (payload.base64) {
        const subido = await subirFotoStorage(obra.id, uid(), payload.base64);
        archivo = { ...subido, nombre: payload.archivoNombre };
        if (payload.archivoAEliminar) window.db?.eliminarFoto?.(payload.archivoAEliminar).catch(() => {});
      }
      // El cumplimiento ya no se guarda como valor fijo: se calcula en vivo (evaluarActa)
      // contra el fck que tenga el elemento en cada momento, para que si luego se edita en
      // Lotificación, el estado en Seguimiento se actualice solo sin tener que resubir nada.
      asignarActa(payload.elementoId, payload.loteId, payload.serieId, {
        id: payload.actaId || uid(),
        archivo,
        numActa: payload.datos.numActa,
        refAlbaran: payload.datos.refAlbaran,
        fechaHormigonado: payload.datos.fechaHormigonado,
        resistencia7: payload.datos.resistencia7,
        resistencia28a: payload.datos.resistencia28a,
        resistencia28b: payload.datos.resistencia28b,
        resistencia56: payload.datos.resistencia56,
        localizacion: payload.datos.localizacion,
        subidoEn: now(),
      });
      setRevisarActa(null);
    } catch (err) {
      console.error('Error guardando acta:', err);
      alert('No se pudo guardar el acta. Comprueba la conexión e inténtalo de nuevo.');
    } finally {
      setGuardandoActa(false);
    }
  }

  function crearElemento() {
    if (!form.nombre.trim() || !form.volumen) return;
    const calc = calcularLotificacion(form.tipo, form.volumen, form.superficie, form.conDOR, form.fck);
    const lotes = Array.from({ length: calc.numLotes }, (_, i) => ({
      id: uid(),
      num: i + 1,
      series: Array.from({ length: calc.seriesPorLote }, (_, j) => ({ id: uid(), num: j + 1, acta: null })),
    }));
    // En mode únic la numeració LC és global a l'obra; en mode dividit per edificis
    // es reinicia dins de cada bloc (A·LC1, A·LC2, B·LC1…).
    const bloqueId = modoBloques ? (form.bloqueId || bloqueActivo?.id || null) : null;
    const numLC = siguienteNumLC(elementos, modoBloques ? bloqueId : undefined);
    const elemento = {
      id: uid(),
      numLC,
      bloqueId,
      nombre: form.nombre.trim(),
      tipo: form.tipo,
      volumen: form.volumen,
      superficie: form.superficie,
      conDOR: form.conDOR,
      designacion: form.designacion.trim(),
      fck: form.fck,
      numLotes: calc.numLotes,
      seriesPorLote: calc.seriesPorLote,
      lotes,
      creadoEn: now(),
    };
    // Se añade al final (no al principio) para que la numeración LC de los elementos
    // ya creados no cambie nunca — es la referencia que usáis para archivar actas.
    onSave({ ...obra, lotes: [...elementos, elemento] });
    cerrarFormulario();
    if (bloqueId) setBloqueSel(bloqueId);
    setElSeleccionado(elemento.id);
  }

  function cerrarFormulario() {
    setShowNuevo(false);
    setEditando(null);
    setForm({ nombre: '', tipo: 'flexion', volumen: '', superficie: '', conDOR: false, designacion: '', fck: '', bloqueId: '' });
  }

  function abrirEdicion(el) {
    setForm({
      nombre: el.nombre || '',
      tipo: el.tipo || 'flexion',
      volumen: el.volumen || '',
      superficie: el.superficie || '',
      conDOR: !!el.conDOR,
      designacion: el.designacion || '',
      fck: el.fck || '',
      bloqueId: el.bloqueId || '',
    });
    setEditando(el.id);
    setShowNuevo(false);
  }

  // Corrige los datos de un elemento ya creado (p.ej. se eligió mal el tipo o el volumen).
  // Si el nuevo cálculo normativo da menos lotes o series que antes, las actas que sobren
  // se perderían — se pide confirmación y se borra su archivo de Storage si la hay.
  function guardarEdicion() {
    if (!form.nombre.trim() || !form.volumen || !editando) return;
    const el = elementos.find(e => e.id === editando);
    if (!el) return;
    const calc = calcularLotificacion(form.tipo, form.volumen, form.superficie, form.conDOR, form.fck);
    const lotesMinViejos = (el.lotes || []).filter(l => !l.extra);
    const lotesExtra = (el.lotes || []).filter(l => l.extra);
    // Los lotes extra (más allá del mínimo, añadidos a mano) no se tocan nunca.
    const lotesMin = Array.from({ length: calc.numLotes }, (_, i) => {
      const viejo = lotesMinViejos[i];
      return {
        id: viejo?.id || uid(),
        num: i + 1,
        series: Array.from({ length: calc.seriesPorLote }, (_, j) => {
          const serieVieja = viejo?.series?.[j];
          return { id: serieVieja?.id || uid(), num: j + 1, acta: serieVieja?.acta || null };
        }),
      };
    });
    const actasQueSePierden = [];
    lotesMinViejos.forEach((l, i) => {
      (l.series || []).forEach((s, j) => {
        if (s.acta && (i >= calc.numLotes || j >= calc.seriesPorLote)) actasQueSePierden.push(s.acta);
      });
    });

    const aplicar = () => {
      actasQueSePierden.forEach(acta => { if (acta?.archivo?.path) window.db?.eliminarFoto?.(acta.archivo.path).catch(() => {}); });
      onSave({
        ...obra,
        lotes: elementos.map(e => e.id !== editando ? e : {
          ...e,
          nombre: form.nombre.trim(),
          tipo: form.tipo,
          volumen: form.volumen,
          superficie: form.superficie,
          conDOR: form.conDOR,
          designacion: form.designacion.trim(),
          fck: form.fck,
          numLotes: calc.numLotes,
          seriesPorLote: calc.seriesPorLote,
          lotes: [...lotesMin, ...lotesExtra],
        }),
      });
      cerrarFormulario();
    };

    if (actasQueSePierden.length) {
      setConfirmacion({
        titulo: 'Se perderán actas',
        texto: `Con estos datos la lotificación mínima tiene menos lotes o series que antes: ${actasQueSePierden.length} acta${actasQueSePierden.length > 1 ? 's' : ''} ya cargada${actasQueSePierden.length > 1 ? 's' : ''} se perderá${actasQueSePierden.length > 1 ? 'n' : ''}. ¿Seguro que quieres continuar?`,
        onSi: () => { aplicar(); setConfirmacion(null); },
      });
      return;
    }
    aplicar();
  }

  function eliminar(id) {
    onSave({ ...obra, lotes: elementos.filter(e => e.id !== id) });
  }

  // Resumen para la pestaña de seguimiento — del ámbito activo (edificio o toda la
  // obra en modo único) y, si está dividida, también el total de la obra entera.
  function resumirSeries(lista) {
    const series   = lista.flatMap(e => (e.lotes || []).flatMap(l => (l.series || []).map(s => ({ s, e }))));
    const conActa  = series.filter(({ s }) => s.acta).length;
    // noCumple es por LOTE (criterio normativo real), no por serie suelta.
    const lotes    = lista.flatMap(e => (e.lotes || []).map(l => ({ l, e })));
    const noCumple = lotes.filter(({ l, e }) => evaluarLote(l, e).key === 'noCumple').length;
    return { total: series.length, conActa, noCumple };
  }
  const resAmbito = resumirSeries(elementosAmbito);
  const resObra   = resumirSeries(elementos);
  const elementoActivo = elementosAmbito.find(e => e.id === elSeleccionado) || elementosAmbito[0] || null;
  // Etiqueta del ámbito activo, para títulos, resúmenes y nombre del PDF
  const etiquetaAmbito = !modoBloques ? ''
    : bloqueSel === '__sin__' ? 'Sin asignar'
    : bloqueActivo ? `${bloqueActivo.codi} · ${bloqueActivo.nombre}` : '';

  const thCell = { padding: '8px 10px', fontSize: 10.5, color: '#9B9B97', textTransform: 'uppercase', letterSpacing: '0.04em', fontWeight: 600, whiteSpace: 'nowrap', textAlign: 'left' };
  const tdCell = { padding: '7px 10px', verticalAlign: 'middle', whiteSpace: 'nowrap' };
  // Numerals alineats — volums, fck i resistències llegeixen millor en columna que en proporcional
  const NUM_TAB = { fontVariantNumeric: 'tabular-nums', letterSpacing: '0.01em' };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>

      {/* Sub-navegación: Lotificación / Seguimiento de actas */}
      <div style={{ display: 'flex', gap: 4, marginBottom: 2, borderBottom: '1px solid #E8E7E1' }}>
        {[['lotificacion', 'Lotificación'], ['seguimiento', 'Seguimiento de actas']].map(([id, label]) => (
          <button key={id} onClick={() => setSub(id)} style={{ padding: '7px 14px', border: 'none', borderBottom: `2px solid ${sub === id ? ACCENT : 'transparent'}`, background: 'transparent', color: sub === id ? ACCENT : '#9B9B97', fontSize: 13, cursor: 'pointer', fontWeight: sub === id ? 600 : 400, marginBottom: -1 }}>
            {label}
          </button>
        ))}
      </div>

      {sub === 'lotificacion' && (<>

      {/* Aviso de datos antiguos */}
      {hayAntiguos && (
        <div style={{ background: '#FEF3DB', border: '1px solid #F5D98B', borderRadius: 10, padding: '10px 14px', display: 'flex', alignItems: 'center', gap: 10 }}>
          <Icon name="warning" size={15} style={{ color: '#C47610' }} />
          <span style={{ fontSize: 12, color: '#7C4A00', flex: 1 }}>Hay lotes creados con una versión anterior que no son compatibles.</span>
          <button onClick={() => onSave({ ...obra, lotes: elementos })} style={{ fontSize: 12, padding: '5px 11px', borderRadius: 8, border: '1px solid #D48A0C', background: '#fff', color: '#7C4A00', cursor: 'pointer', fontWeight: 500, whiteSpace: 'nowrap' }}>
            Limpiar antiguos
          </button>
        </div>
      )}

      {/* ── Alcance del control: una sola estructura o dividido por edificios ──
          Es pot canviar en qualsevol moment; en passar a dividit els elements que ja
          existien es queden a "Sin asignar" fins que es reparteixen. */}
      <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: elementos.length === 0 ? '16px' : '12px 14px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
          <div style={{ flex: 1, minWidth: 180 }}>
            <div style={{ fontSize: 12.5, fontWeight: 600, color: '#141412' }}>Alcance del control</div>
            <div style={{ fontSize: 11.5, color: '#9B9B97', marginTop: 2 }}>
              {modoBloques
                ? 'Un control completo e independiente por cada edificio'
                : 'Toda la obra como una sola estructura'}
            </div>
          </div>
          <div style={{ display: 'flex', gap: 4, background: '#F5F4F0', borderRadius: 8, padding: 3 }}>
            {[['unico', 'Obra única'], ['bloques', 'Por edificios']].map(([id, label]) => (
              <button key={id} onClick={() => cambiarModo(id)}
                style={{ padding: '6px 13px', borderRadius: 6, border: 'none', background: (modoBloques ? 'bloques' : 'unico') === id ? '#fff' : 'transparent', color: (modoBloques ? 'bloques' : 'unico') === id ? '#141412' : '#6B6B66', fontSize: 12.5, fontWeight: (modoBloques ? 'bloques' : 'unico') === id ? 600 : 400, cursor: 'pointer', boxShadow: (modoBloques ? 'bloques' : 'unico') === id ? '0 1px 3px rgba(0,0,0,.08)' : 'none' }}>
                {label}
              </button>
            ))}
          </div>
          {modoBloques && (
            <Btn sm onClick={() => setShowBloques(v => !v)}>{showBloques ? 'Hecho' : `Editar edificios (${bloques.length})`}</Btn>
          )}
        </div>

        {/* Gestor de edificios: código corto (prefijo de las referencias) + nombre */}
        {modoBloques && showBloques && (
          <div style={{ marginTop: 12, borderTop: '1px solid #F2F1ED', paddingTop: 12, display: 'flex', flexDirection: 'column', gap: 8 }}>
            {bloques.map(b => {
              const nEl = elementos.filter(e => e.bloqueId === b.id).length;
              return (
                <div key={b.id} style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                  <input value={b.codi || ''} onChange={e => actualizarBloque(b.id, 'codi', e.target.value)} placeholder="A"
                    style={{ width: 54, fontSize: 12, padding: '5px 7px', textAlign: 'center', fontWeight: 700, ...NUM_TAB }} />
                  <input value={b.nombre || ''} onChange={e => actualizarBloque(b.id, 'nombre', e.target.value)} placeholder="Nombre del edificio o bloque"
                    style={{ flex: 1, fontSize: 12, padding: '5px 8px' }} />
                  <span style={{ fontSize: 11, color: '#9B9B97', whiteSpace: 'nowrap', minWidth: 62, textAlign: 'right' }}>{nEl} elem.</span>
                  <button onClick={() => setConfirmacion({
                        titulo: 'Eliminar edificio',
                        texto: nEl
                          ? `"${b.nombre}" tiene ${nEl} elemento(s). No se borran: pasarán a "Sin asignar" con sus lotes y actas, y podrás reasignarlos a otro edificio.`
                          : `Vas a eliminar el edificio "${b.nombre}".`,
                        onSi: () => { eliminarBloque(b.id); setConfirmacion(null); },
                      })}
                    style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 17, padding: '0 2px', lineHeight: 1 }}>×</button>
                </div>
              );
            })}
            <div><Btn sm onClick={crearBloque}>+ Añadir edificio</Btn></div>
          </div>
        )}
      </div>

      {/* Cabecera */}
      <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
        <div style={{ flex: 1, fontSize: 13, color: '#6B6B66' }}>
          {modoBloques ? `${bloques.length} edificio${bloques.length !== 1 ? 's' : ''} · ` : ''}
          {elementos.length} elemento{elementos.length !== 1 ? 's' : ''} · Control estadístico Modalidad 1 (CE)
        </div>
        <Btn primary onClick={() => { if (panelAbierto) { cerrarFormulario(); } else { if (modoBloques) upd('bloqueId', bloqueActivo?.id || ''); setShowNuevo(true); } }}>{panelAbierto ? '✕ Cancelar' : '+ Nuevo elemento'}</Btn>
      </div>

      {/* Formulario nuevo elemento / edición de uno existente */}
      {panelAbierto && (
        <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '16px' }}>
          <div style={{ fontSize: 13, fontWeight: 600, marginBottom: 14 }}>{editando ? 'Editar elemento' : 'Nuevo elemento'}</div>

          {/* Edificio al que pertenece — decide el prefijo y la numeración LC del elemento.
              En edición no se toca aquí: ya existe un selector propio en la tabla. */}
          {modoBloques && !editando && (
            <div style={{ marginBottom: 12 }}>
              <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 6 }}>Edificio *</label>
              <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                {bloques.map(b => {
                  const activo = (form.bloqueId || bloqueActivo?.id) === b.id;
                  return (
                    <button key={b.id} onClick={() => upd('bloqueId', b.id)}
                      style={{ padding: '6px 13px', borderRadius: 20, border: `1.5px solid ${activo ? ACCENT : '#E0DFD9'}`, background: activo ? ACCENT : 'transparent', color: activo ? '#fff' : '#6B6B66', fontSize: 12, cursor: 'pointer', fontWeight: activo ? 600 : 400 }}>
                      {b.codi} · {b.nombre}
                    </button>
                  );
                })}
              </div>
              {(() => {
                const bDestino = bloques.find(b => b.id === (form.bloqueId || bloqueActivo?.id));
                if (!bDestino) return null;
                return (
                  <div style={{ fontSize: 11.5, color: '#9B9B97', marginTop: 6, ...NUM_TAB }}>
                    Quedará como <strong style={{ color: '#52524E' }}>{bDestino.codi}·LC{siguienteNumLC(elementos, bDestino.id)}</strong>
                  </div>
                );
              })()}
            </div>
          )}

          <div style={{ marginBottom: 12 }}>
            <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Nombre del elemento *</label>
            <input autoFocus placeholder="p.ej. Forjados torre A" value={form.nombre} onChange={e => upd('nombre', e.target.value)} />
          </div>

          {/* Tipo */}
          <div style={{ marginBottom: 12 }}>
            <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 6 }}>Tipo de elemento</label>
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8 }}>
              {Object.entries(TIPOS_ELEMENTO).map(([k, v]) => (
                <div key={k} onClick={() => upd('tipo', k)} style={{ padding: '10px 12px', borderRadius: 10, border: `1.5px solid ${form.tipo === k ? ACCENT : '#E0DFD9'}`, background: form.tipo === k ? ACCENT_SOFT : '#fff', cursor: 'pointer', transition: 'all .15s' }}>
                  <div style={{ fontSize: 13, fontWeight: 500 }}>{v.label}</div>
                  <div style={{ fontSize: 11, color: '#A5A5A0', marginTop: 2 }}>{v.desc}</div>
                </div>
              ))}
            </div>
          </div>

          {/* m³ y m² */}
          <div style={{ display: 'grid', gridTemplateColumns: tipoForm.superficie ? '1fr 1fr' : '1fr', gap: 10, marginBottom: 12 }}>
            <div>
              <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Volumen total (m³) *</label>
              <input type="number" placeholder="m³" value={form.volumen} onChange={e => upd('volumen', e.target.value)} />
            </div>
            {tipoForm.superficie && (
              <div>
                <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Superficie total (m²)</label>
                <input type="number" placeholder="m²" value={form.superficie} onChange={e => upd('superficie', e.target.value)} />
              </div>
            )}
          </div>

          {/* DOR */}
          <div style={{ marginBottom: 14 }}>
            <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 6 }}>¿Hormigón con DOR?</label>
            <div style={{ display: 'flex', gap: 6 }}>
              {[[false, 'Sin DOR'], [true, 'Con DOR']].map(([val, label]) => (
                <button key={String(val)} onClick={() => upd('conDOR', val)} style={{ padding: '6px 14px', borderRadius: 20, border: `1.5px solid ${form.conDOR === val ? ACCENT : '#E0DFD9'}`, background: form.conDOR === val ? ACCENT : 'transparent', color: form.conDOR === val ? '#fff' : '#6B6B66', fontSize: 12, cursor: 'pointer', fontWeight: form.conDOR === val ? 600 : 400 }}>
                  {label}
                </button>
              ))}
            </div>
          </div>

          {/* Designación del hormigón y resistencia exigida (fck) — se usan para comprobar
              automáticamente el cumplimiento de las actas de rotura que lleguen */}
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, marginBottom: 14 }}>
            <div>
              <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Designación del hormigón</label>
              <input placeholder="p.ej. HA-25/B/20/IIa" value={form.designacion} onChange={e => upd('designacion', e.target.value)} />
            </div>
            <div>
              <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Resistencia exigida fck (N/mm²)</label>
              <input type="number" placeholder="25" value={form.fck} onChange={e => upd('fck', e.target.value)} />
            </div>
          </div>

          {/* Preview del cálculo */}
          {form.volumen && (
            <div style={{ background: '#F0F6F1', border: '1px solid #C5E3CE', borderRadius: 10, padding: '12px 14px', marginBottom: 14 }}>
              <div style={{ fontSize: 11, color: '#1C1C1A', textTransform: 'uppercase', letterSpacing: '0.08em', marginBottom: 8, fontWeight: 600 }}>Lotificación resultante</div>
              <div style={{ display: 'flex', alignItems: 'baseline', gap: 6, marginBottom: 4 }}>
                <span style={{ fontSize: 26, fontWeight: 600, color: '#1C1C1A' }}>{preview.numLotes}</span>
                <span style={{ fontSize: 13, color: '#52524E' }}>lote{preview.numLotes > 1 ? 's' : ''}</span>
                <span style={{ fontSize: 14, color: '#A5A5A0', margin: '0 4px' }}>×</span>
                <span style={{ fontSize: 26, fontWeight: 600, color: '#1C1C1A' }}>{preview.seriesPorLote}</span>
                <span style={{ fontSize: 13, color: '#52524E' }}>series/lote</span>
                <span style={{ fontSize: 14, color: '#A5A5A0', margin: '0 4px' }}>=</span>
                <span style={{ fontSize: 26, fontWeight: 600, color: '#1C1C1A' }}>{preview.totalSeries}</span>
                <span style={{ fontSize: 13, color: '#52524E' }}>series totales</span>
              </div>
              <div style={{ fontSize: 12, color: '#6B6B66' }}>{preview.motivo}</div>
            </div>
          )}

          <div style={{ display: 'flex', gap: 8 }}>
            <Btn onClick={cerrarFormulario} full>Cancelar</Btn>
            <Btn primary onClick={editando ? guardarEdicion : crearElemento} disabled={!form.nombre.trim() || !form.volumen} full>{editando ? 'Guardar cambios' : 'Crear lotificación'}</Btn>
          </div>
        </div>
      )}

      {/* Resumen tipo hoja "lotificació" del Excel: una fila por elemento con sus referencias */}
      {elementos.length === 0 && !showNuevo ? (
        <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '40px 20px', textAlign: 'center', color: '#A5A5A0' }}>
          <Icon name="brick" size={30} style={{ color: '#C5C4BE', marginBottom: 10 }} />
          <div style={{ fontSize: 13, marginBottom: 14 }}>Sin elementos de hormigón todavía</div>
          <Btn onClick={() => setShowNuevo(true)}>+ Crear primera lotificación</Btn>
        </div>
      ) : elementos.length > 0 && (
        <div className="plano-frame" style={{ overflowX: 'auto', background: '#fff', border: '1px solid #E8E7E1' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12.5, minWidth: 720 }}>
            <thead>
              <tr>
                <th style={thCell}>Ref</th>
                <th style={thCell}>Elemento</th>
                <th style={thCell}>Tipo</th>
                <th style={thCell}>Volumen</th>
                <th style={thCell}>Designación</th>
                <th style={thCell}>fck</th>
                <th style={thCell} title="Mínimo normativo / lotes con todas sus actas cargadas">Lotes</th>
                <th style={thCell} title="Mínimo normativo / series con acta cargada">Series</th>
                {modoBloques && <th style={thCell}>Edificio</th>}
                <th style={thCell}></th>
              </tr>
            </thead>
            {/* Un <tbody> por grupo: en modo único un solo grupo, y dividido por
                edificios uno por bloque (más "Sin asignar" si queda algo por repartir). */}
            {agruparPorBloque(obra, elementos).map(({ bloque, elementos: elsGrupo }, gi) => (
              <tbody key={bloque?.id || `sin-${gi}`}>
                {modoBloques && (
                  <tr>
                    <td colSpan={10} style={{ padding: '7px 10px', background: bloque ? '#F5F4F0' : '#FEF3DB', borderTop: gi === 0 ? 'none' : '2px solid #D8D7D1', borderBottom: '1px solid #E8E7E1' }}>
                      <span style={{ fontSize: 11.5, fontWeight: 700, color: bloque ? '#141412' : '#7C4A00', letterSpacing: '0.03em' }}>
                        {bloque ? `${bloque.codi} · ${(bloque.nombre || '').toUpperCase()}` : 'SIN ASIGNAR'}
                      </span>
                      <span style={{ fontSize: 11, color: bloque ? '#9B9B97' : '#A97A24', marginLeft: 8 }}>
                        {elsGrupo.length} elemento{elsGrupo.length !== 1 ? 's' : ''}
                        {!bloque && elsGrupo.length ? ' — asígnalos a un edificio en la última columna' : ''}
                      </span>
                    </td>
                  </tr>
                )}
                {elsGrupo.map((el, idx) => {
                  const t = TIPOS_ELEMENTO[el.tipo] || TIPOS_ELEMENTO.flexion;
                  const numLotesMin = el.numLotes || (el.lotes || []).length;
                  const seriesMin = numLotesMin * (el.seriesPorLote || 0);
                  // "Reales" cuenta lo que hay de verdad (actas cargadas / lotes con todas sus
                  // series cubiertas), no las plazas vacías que ya existen desde que se creó
                  // la lotificación — si no, un elemento recién creado parecía ya completo.
                  const seriesReales = (el.lotes || []).reduce((s, l) => s + (l.series || []).filter(se => se.acta).length, 0);
                  const numLotesReales = (el.lotes || []).filter(l => (l.series || []).length > 0 && (l.series || []).every(se => se.acta)).length;
                  return (
                    <tr key={el.id} style={{ borderTop: '1px solid #F2F1ED' }}>
                      <td style={{ ...tdCell, ...NUM_TAB }}>
                        <button onClick={() => { setElSeleccionado(el.id); setBloqueSel(bloque ? bloque.id : (modoBloques ? '__sin__' : null)); setSub('seguimiento'); }} title="Ir al seguimiento de este elemento"
                          style={{ background: 'none', border: 'none', cursor: 'pointer', color: ACCENT, fontWeight: 700, fontSize: 'inherit', padding: 0, textDecoration: 'underline', textDecorationColor: ACCENT_SOFT, textUnderlineOffset: 3 }}>
                          {refElemento(obra, el, idx + 1)}
                        </button>
                      </td>
                      <td style={{ ...tdCell, fontWeight: 600, color: '#141412', whiteSpace: 'normal', minWidth: 140 }}>{el.nombre}</td>
                      <td style={tdCell}>{t.label}</td>
                      <td style={{ ...tdCell, ...NUM_TAB }}>{el.volumen} m³{el.superficie ? ` · ${el.superficie} m²` : ''}</td>
                      <td style={tdCell}>
                        <input placeholder="HA-25/B/20/IIa" value={el.designacion || ''} onChange={e => actualizarElemento(el.id, 'designacion', e.target.value)} style={{ fontSize: 12, padding: '4px 7px', width: 140 }} />
                      </td>
                      <td style={tdCell}>
                        <input type="number" placeholder="25" value={el.fck || ''} onChange={e => actualizarElemento(el.id, 'fck', e.target.value)} style={{ fontSize: 12, padding: '4px 7px', width: 52, ...NUM_TAB }} />
                      </td>
                      <td style={{ ...tdCell, ...NUM_TAB }}>{numLotesMin}/{numLotesReales}</td>
                      <td style={{ ...tdCell, ...NUM_TAB }}>{seriesMin}/{seriesReales}</td>
                      {modoBloques && (
                        <td style={tdCell}>
                          {/* Cambiar de edificio renumera el LC dentro del destino */}
                          <select value={el.bloqueId || ''} onChange={e => moverElementoABloque(el.id, e.target.value)} style={{ fontSize: 12, padding: '4px 6px', maxWidth: 130 }}>
                            <option value="">Sin asignar</option>
                            {bloques.map(b => <option key={b.id} value={b.id}>{b.codi} · {b.nombre}</option>)}
                          </select>
                        </td>
                      )}
                      <td style={tdCell}>
                        <div style={{ display: 'flex', gap: 2, justifyContent: 'flex-end' }}>
                          <button onClick={() => abrirEdicion(el)} title="Editar esta lotificación" style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#B5B4AE', padding: '0 2px', lineHeight: 1, display: 'flex' }}>
                            <Icon name="edit" size={13.5} />
                          </button>
                          <button onClick={() => setConfirmacion({ titulo: 'Eliminar lotificación', texto: `Vas a eliminar "${el.nombre}" y todos sus datos. Esta acción no se puede deshacer.`, onSi: () => { eliminar(el.id); setConfirmacion(null); } })} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 16, padding: '0 2px', lineHeight: 1 }}>×</button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
                {modoBloques && !elsGrupo.length && (
                  <tr style={{ borderTop: '1px solid #F2F1ED' }}>
                    <td colSpan={10} style={{ ...tdCell, color: '#BFBEB9', fontSize: 12, textAlign: 'center' }}>Sin elementos en este edificio todavía</td>
                  </tr>
                )}
              </tbody>
            ))}
          </table>
        </div>
      )}
      </>)}

      {sub === 'seguimiento' && (<>

      {/* Input oculto para seleccionar PDFs (clic en "Adjuntar acta" o en una serie vacía) */}
      <input ref={fileInputRef} type="file" accept="application/pdf" multiple style={{ display: 'none' }} onChange={onFilesElegidos} />

      {/* Aviso mientras se leen y archivan las actas */}
      {procesando > 0 && (
        <div style={{ background: '#F0F6F1', border: '1px solid #C5E3CE', borderRadius: 10, padding: '9px 14px', fontSize: 12, color: '#1C1C1A', display: 'flex', alignItems: 'center', gap: 8 }}>
          <Icon name="hourglass" size={13} /> Leyendo y archivando {procesando} acta{procesando > 1 ? 's' : ''}…
        </div>
      )}

      {/* ── Pestañas de edificio: cada una es un control de hormigón independiente ── */}
      {modoBloques && (
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          <div style={{ display: 'flex', gap: 4, overflowX: 'auto', paddingBottom: 2, flex: 1, minWidth: 0 }}>
            {bloques.map(b => {
              const activo = bloqueSel !== '__sin__' && bloqueActivo?.id === b.id;
              const res = resumirSeries(elementos.filter(e => e.bloqueId === b.id));
              return (
                <button key={b.id} onClick={() => { setBloqueSel(b.id); setElSeleccionado(null); }}
                  style={{ flexShrink: 0, display: 'flex', alignItems: 'center', gap: 6, padding: '7px 13px', borderRadius: 8, border: `1.5px solid ${activo ? '#16160F' : '#E0DFD9'}`, background: activo ? '#16160F' : '#fff', color: activo ? '#fff' : '#52524E', fontSize: 12.5, fontWeight: 600, cursor: 'pointer', whiteSpace: 'nowrap' }}>
                  <span style={NUM_TAB}>{b.codi}</span>
                  <span style={{ fontWeight: 400, opacity: activo ? 0.85 : 1 }}>{b.nombre}</span>
                  <span style={{ fontSize: 11, fontWeight: 400, opacity: 0.7, ...NUM_TAB }}>{res.conActa}/{res.total}</span>
                  {res.noCumple > 0 && <span style={{ width: 6, height: 6, borderRadius: '50%', background: activo ? '#FF9B9B' : '#C0392B' }} />}
                </button>
              );
            })}
            {sinAsignar.length > 0 && (
              <button onClick={() => { setBloqueSel('__sin__'); setElSeleccionado(null); }}
                style={{ flexShrink: 0, padding: '7px 13px', borderRadius: 8, border: `1.5px solid ${bloqueSel === '__sin__' ? '#C47610' : '#F5D98B'}`, background: bloqueSel === '__sin__' ? '#C47610' : '#FEF3DB', color: bloqueSel === '__sin__' ? '#fff' : '#7C4A00', fontSize: 12.5, fontWeight: 600, cursor: 'pointer', whiteSpace: 'nowrap' }}>
                Sin asignar ({sinAsignar.length})
              </button>
            )}
          </div>
        </div>
      )}

      {/* Resumen del ámbito activo + informe PDF. Va fora del detall de l'element
          perquè es pugui exportar l'informe encara que l'edifici actiu estigui buit. */}
      {elementos.length > 0 && (
        <div style={{ display: 'flex', alignItems: 'center', gap: 14, fontSize: 12, color: '#6B6B66', flexWrap: 'wrap' }}>
          <span>
            {modoBloques && etiquetaAmbito ? <span style={{ color: '#9B9B97' }}>{etiquetaAmbito}: </span> : null}
            <strong style={{ color: '#141412' }}>{resAmbito.conActa}</strong>/{resAmbito.total} series con acta
          </span>
          {resAmbito.noCumple > 0 && <span style={{ color: '#8A1F1F' }}><strong>{resAmbito.noCumple}</strong> lote{resAmbito.noCumple > 1 ? 's' : ''} no cumple{resAmbito.noCumple > 1 ? 'n' : ''}</span>}
          {modoBloques && <span style={{ color: '#9B9B97' }}>· Obra entera: {resObra.conActa}/{resObra.total}</span>}
          <div style={{ flex: 1 }} />
          <Btn sm onClick={() => modoBloques ? setPickInforme(true) : generarInformeHormigon(obra)}>
            <Icon name="download" size={13} /> Informe PDF{modoBloques ? ' ▾' : ''}
          </Btn>
        </div>
      )}

      {!elementoActivo ? (
        <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '40px 20px', textAlign: 'center', color: '#A5A5A0' }}>
          <Icon name="attach" size={30} style={{ color: '#C5C4BE', marginBottom: 10 }} />
          <div style={{ fontSize: 13, marginBottom: 14 }}>
            {modoBloques && etiquetaAmbito
              ? `${etiquetaAmbito} todavía no tiene elementos lotificados. Créalos en la pestaña Lotificación.`
              : 'Primero crea la lotificación del elemento en la otra pestaña.'}
          </div>
          <Btn onClick={() => setSub('lotificacion')}>Ir a Lotificación</Btn>
        </div>
      ) : (() => {
        const t = TIPOS_ELEMENTO[elementoActivo.tipo] || TIPOS_ELEMENTO.flexion;
        const lotesEl = elementoActivo.lotes || [];
        const filas = lotesEl.flatMap(lote => (lote.series || []).map((serie, i) => ({ lote, serie, esPrimeraDelLote: i === 0, numSeriesLote: (lote.series || []).length })));
        const seriesRellenas = filas.filter(f => f.serie.acta).length;
        const arrastrando = dragOverId === elementoActivo.id;
        return (
          <>
            {/* Pestañas de elementos, una por cada LC — como las hojas LC-x del Excel.
                En modo dividido solo salen los del edificio activo. */}
            <div style={{ display: 'flex', gap: 4, overflowX: 'auto', paddingBottom: 2 }}>
              {elementosAmbito.map((el, idx) => {
                const activo = elementoActivo.id === el.id;
                const noCumplenEl = (el.lotes || []).filter(l => evaluarLote(l, el).key === 'noCumple').length;
                return (
                  <button key={el.id} onClick={() => setElSeleccionado(el.id)}
                    style={{ flexShrink: 0, display: 'flex', alignItems: 'center', gap: 5, padding: '6px 12px', borderRadius: 8, border: `1.5px solid ${activo ? ACCENT : '#E0DFD9'}`, background: activo ? ACCENT : '#fff', color: activo ? '#fff' : '#52524E', fontSize: 12, fontWeight: 600, cursor: 'pointer', whiteSpace: 'nowrap', ...NUM_TAB }}>
                    {refElemento(obra, el, idx + 1)}
                    {noCumplenEl > 0 && <span style={{ width: 6, height: 6, borderRadius: '50%', background: activo ? '#FF9B9B' : '#C0392B' }} />}
                  </button>
                );
              })}
            </div>

            {/* Detalle del elemento seleccionado — tabla tipo hoja LC-x */}
            <div className="plano-frame"
              onDragOver={e => { e.preventDefault(); setDragOverId(elementoActivo.id); }}
              onDragLeave={() => setDragOverId(d => d === elementoActivo.id ? null : d)}
              onDrop={e => onDropElemento(e, elementoActivo.id)}
              style={{ background: arrastrando ? '#F5F4F0' : '#fff', border: `1.5px ${arrastrando ? `dashed ${ACCENT}` : 'solid #E8E7E1'}`, padding: 14, transition: 'border-color .15s, background .15s' }}>

              <div style={{ display: 'flex', alignItems: 'flex-start', gap: 10, marginBottom: 10, flexWrap: 'wrap' }}>
                <div style={{ flex: 1, minWidth: 200 }}>
                  <div style={{ fontSize: 14, fontWeight: 600, color: '#141412', ...NUM_TAB }}>{refElemento(obra, elementoActivo, elementosAmbito.indexOf(elementoActivo) + 1)} · {elementoActivo.nombre}</div>
                  <div style={{ fontSize: 12, color: '#9B9B97', marginTop: 2, ...NUM_TAB }}>
                    {t.label} · {elementoActivo.volumen} m³{elementoActivo.superficie ? ` · ${elementoActivo.superficie} m²` : ''}
                    {elementoActivo.designacion ? ` · ${elementoActivo.designacion}` : ''}{elementoActivo.fck ? ` · fck ${elementoActivo.fck} N/mm²` : ''}
                  </div>
                </div>
                <Btn sm onClick={() => abrirSelector(elementoActivo.id)}><Icon name="attach" size={13} /> Adjuntar acta(s)</Btn>
                <Btn sm onClick={() => descargarActasElemento(elementoActivo, refElemento(obra, elementoActivo, elementosAmbito.indexOf(elementoActivo) + 1))} disabled={seriesRellenas === 0}><Icon name="download" size={13} /> .zip</Btn>
              </div>

              {!elementoActivo.designacion && !elementoActivo.fck && (
                <div style={{ fontSize: 11.5, color: '#C47610', background: '#FEF3DB', borderRadius: 7, padding: '6px 10px', marginBottom: 10 }}>
                  Sin designación ni fck — edítalos en la pestaña Lotificación para poder comprobar el cumplimiento.
                </div>
              )}

              <div style={{ overflowX: 'auto' }}>
                <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12.5, minWidth: 760 }}>
                  <thead>
                    <tr>
                      <th style={thCell}>Lote</th>
                      <th style={thCell}>Serie</th>
                      <th style={thCell}>Localización</th>
                      <th style={thCell}>Ref. albarán</th>
                      <th style={thCell}>F. hormig.</th>
                      <th style={thCell}>R. 7d</th>
                      <th style={thCell}>R. 28d</th>
                      <th style={thCell}>R. 56d</th>
                      <th style={thCell}>Estado</th>
                      <th style={thCell}></th>
                    </tr>
                  </thead>
                  <tbody>
                    {filas.map(({ lote, serie, esPrimeraDelLote, numSeriesLote }, i) => {
                      const acta = serie.acta;
                      const estado = evaluarActa(acta, elementoActivo.fck);
                      const r28 = (acta?.resistencia28a || acta?.resistencia28b)
                        ? `${acta?.resistencia28a || '—'} / ${acta?.resistencia28b || '—'}` : '—';
                      const loteCompleto = esPrimeraDelLote && (lote.series || []).every(s => !!s.acta);
                      // Estado normativo del LOTE (no de la serie) — solo tiene sentido pintarlo
                      // una vez está completo, ya que antes no hay N suficiente para decidir.
                      const estadoLote = loteCompleto ? evaluarLote(lote, elementoActivo) : null;
                      return (
                        <tr key={serie.id} style={{ borderTop: esPrimeraDelLote ? (i === 0 ? 'none' : '2px solid #D8D7D1') : '1px solid #F2F1ED' }}>
                          {esPrimeraDelLote && (
                            <td rowSpan={numSeriesLote} style={{ ...tdCell, ...NUM_TAB, fontWeight: 600, color: '#52524E', verticalAlign: 'top', borderRight: '1px solid #ECEAE4' }}>
                              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                                {lote.num}
                                {estadoLote?.key === 'cumple' && <Icon name="done" size={12} className="lote-stamp" style={{ color: '#52A124' }} />}
                                {estadoLote?.key === 'noCumple' && <span title={estadoLote.label} style={{ width: 7, height: 7, borderRadius: '50%', background: '#C0392B', flexShrink: 0 }} />}
                                {lote.extra && <span title="Lote añadido más allá del mínimo normativo calculado" style={{ fontSize: 9.5, fontWeight: 700, color: '#C47610', background: '#FEF3DB', borderRadius: 4, padding: '1px 4px', letterSpacing: '0.02em' }}>EXTRA</span>}
                              </span>
                            </td>
                          )}
                          <td style={{ ...tdCell, ...NUM_TAB }}>{serie.num}</td>
                          <td style={{ ...tdCell, whiteSpace: 'normal', maxWidth: 200 }}>{acta?.localizacion || '—'}</td>
                          <td style={{ ...tdCell, ...NUM_TAB }}>{acta?.refAlbaran || '—'}</td>
                          <td style={{ ...tdCell, ...NUM_TAB }}>{acta?.fechaHormigonado ? fmtDate(acta.fechaHormigonado) : '—'}</td>
                          <td style={{ ...tdCell, ...NUM_TAB }}>{acta?.resistencia7 || '—'}</td>
                          <td style={{ ...tdCell, ...NUM_TAB }}>
                            {r28}
                            {recorridoRelativoOk(acta) === false && <span title="Recorrido entre probetas > 13% — revisar fiabilidad del ensayo (CE art. 57.5.4.3)" style={{ marginLeft: 4, color: '#C47610' }}>⚠</span>}
                          </td>
                          <td style={{ ...tdCell, ...NUM_TAB }}>{acta?.resistencia56 || '—'}</td>
                          <td style={tdCell}><Pill label={estado.label} bg={estado.bg} color={estado.color} /></td>
                          <td style={tdCell}>
                            {acta
                              ? <button onClick={() => abrirDetalleActa(elementoActivo.id, lote.id, serie.id)} style={{ background: 'none', border: '1px solid #E0DFD9', borderRadius: 6, padding: '3px 9px', cursor: 'pointer', fontSize: 11, color: '#52524E' }}>Ver</button>
                              : <span style={{ color: '#D4D3CE' }}>—</span>}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
              <div style={{ fontSize: 11, color: '#BFBEB9', textAlign: 'center', marginTop: 8 }}>
                También puedes arrastrar el PDF directamente aquí
              </div>
            </div>
          </>
        );
      })()}
      </>)}

      {confirmacion && <ConfirmMini titulo={confirmacion.titulo} texto={confirmacion.texto} onSi={confirmacion.onSi} onNo={() => setConfirmacion(null)} />}

      {/* Selector de alcance del informe PDF (solo con la obra dividida por edificios).
          Va per createPortal, com la resta de modals, per evitar bugs de position:fixed
          dins de contenidors amb scroll en mòbil real. */}
      {pickInforme && createPortal(
        <div style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.25)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 99999, backdropFilter: 'blur(3px)' }}
          onClick={e => { if (e.target === e.currentTarget) setPickInforme(false); }}>
          <div className="modal-in fade" style={{ background: '#fff', borderRadius: 14, width: 380, maxWidth: '92vw', padding: 20, border: '1px solid #E0DFD9', boxShadow: '0 16px 48px rgba(0,0,0,.15)' }}>
            <div style={{ fontSize: 14, fontWeight: 600, color: '#141412', marginBottom: 4 }}>Informe de control de hormigón</div>
            <div style={{ fontSize: 12.5, color: '#6B6B66', marginBottom: 14 }}>¿De qué quieres el informe?</div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 6, marginBottom: 14 }}>
              {bloques.map(b => {
                const res = resumirSeries(elementos.filter(e => e.bloqueId === b.id));
                return (
                  <button key={b.id} className="hov-row" onClick={() => { setPickInforme(false); generarInformeHormigon(obra, { bloqueId: b.id }); }} disabled={!res.total}
                    style={{ textAlign: 'left', padding: '9px 12px', borderRadius: 9, border: '1px solid #E8E7E1', background: '#fff', cursor: res.total ? 'pointer' : 'not-allowed', opacity: res.total ? 1 : 0.45 }}>
                    <div style={{ fontSize: 13, fontWeight: 600, color: '#141412' }}>{b.codi} · {b.nombre}</div>
                    <div style={{ fontSize: 11.5, color: '#9B9B97', ...NUM_TAB }}>{elementos.filter(e => e.bloqueId === b.id).length} elementos · {res.conActa}/{res.total} series con acta</div>
                  </button>
                );
              })}
              <button className="hov-row" onClick={() => { setPickInforme(false); generarInformeHormigon(obra, { bloqueId: null }); }}
                style={{ textAlign: 'left', padding: '9px 12px', borderRadius: 9, border: `1.5px solid ${ACCENT}`, background: ACCENT_SOFT, cursor: 'pointer' }}>
                <div style={{ fontSize: 13, fontWeight: 600, color: '#141412' }}>Toda la obra</div>
                <div style={{ fontSize: 11.5, color: '#6B6B66', ...NUM_TAB }}>Todos los edificios en un solo informe · {resObra.conActa}/{resObra.total} series</div>
              </button>
            </div>
            <Btn full onClick={() => setPickInforme(false)}>Cancelar</Btn>
          </div>
        </div>,
        document.body
      )}

      {revisarActa && (
        <ModalActa
          info={revisarActa}
          elemento={elementos.find(e => e.id === revisarActa.elementoId)}
          guardando={guardandoActa}
          onGuardar={guardarActaDesdeModal}
          onEliminar={() => { eliminarActaDeSerie(revisarActa.elementoId, revisarActa.loteId, revisarActa.serieId); setRevisarActa(null); }}
          onClose={() => setRevisarActa(null)}
        />
      )}
    </div>
  );
}

// ── Modal de alta/edición de una acta de rotura sobre una serie concreta ─────
function ModalActa({ info, elemento, guardando, onGuardar, onEliminar, onClose }) {
  const [numActa, setNumActa]           = useState(info.datos.numActa || '');
  const [refAlbaran, setRefAlbaran]     = useState(info.datos.refAlbaran || '');
  const [fechaHormigonado, setFechaHormigonado] = useState(info.datos.fechaHormigonado || '');
  const [resistencia7, setResistencia7]   = useState(info.datos.resistencia7 || '');
  const [resistencia28a, setResistencia28a] = useState(info.datos.resistencia28a || '');
  const [resistencia28b, setResistencia28b] = useState(info.datos.resistencia28b || '');
  const [resistencia56, setResistencia56] = useState(info.datos.resistencia56 || '');
  const [localizacion, setLocalizacion] = useState(info.datos.localizacion || '');
  const [nuevoArchivo, setNuevoArchivo] = useState(info.nuevoArchivo || null);
  const [confirmacion, setConfirmacion] = useState(null);
  const replaceRef = useRef(null);

  // El lote/serie lo decide siempre la app sola (primera serie pendiente, respetando el
  // salto de 15 días entre lotes, o la serie ya existente si es una actualización) — no hay
  // selector manual.
  const loteInfo = elemento?.lotes?.find(l => l.id === info.loteId);
  const serieInfo = loteInfo?.series?.find(s => s.id === info.serieId);

  const fck = parseFloat(elemento?.fck);
  const valores28 = [parseFloat(resistencia28a), parseFloat(resistencia28b)].filter(v => !isNaN(v));
  const media28 = valores28.length ? valores28.reduce((a, b) => a + b, 0) / valores28.length : NaN;
  const cumpleCalc = (!isNaN(fck) && !isNaN(media28)) ? media28 >= fck : null;
  const nombreArchivo = nuevoArchivo?.nombre || info.archivoExistente?.nombre || info.nuevoArchivo?.nombre;
  const urlVerPdf = nuevoArchivo ? nuevoArchivo.base64 : fotoSrc(info.archivoExistente);

  function elegirReemplazo(e) {
    const f = e.target.files?.[0];
    if (!f) return;
    if (f.type !== 'application/pdf') { alert('Solo se aceptan archivos PDF.'); return; }
    fileToBase64(f).then(base64 => setNuevoArchivo({ base64, nombre: f.name }));
  }

  function guardar() {
    if (!info.loteId || !info.serieId) return;
    onGuardar({
      elementoId: info.elementoId,
      loteId: info.loteId, serieId: info.serieId,
      actaId: info.actaId,
      archivoExistente: nuevoArchivo ? null : info.archivoExistente,
      archivoAEliminar: (nuevoArchivo && info.archivoExistente?.path) ? info.archivoExistente.path : null,
      base64: nuevoArchivo?.base64 || null,
      archivoNombre: nombreArchivo,
      datos: { numActa, refAlbaran, fechaHormigonado, resistencia7, resistencia28a, resistencia28b, resistencia56, localizacion },
    });
  }

  return (
    <Modal title={info.actualizando ? 'Actualizar acta existente' : info.esNuevo ? 'Nueva acta de rotura' : 'Acta de rotura'} onClose={onClose} footer={
      <>
        {!info.esNuevo && <Btn danger onClick={() => setConfirmacion({ titulo: 'Eliminar acta', texto: 'Vas a eliminar esta acta y el PDF adjunto. Esta acción no se puede deshacer.', onSi: onEliminar })}>Eliminar</Btn>}
        <div style={{ flex: 1 }} />
        <Btn primary disabled={!info.loteId || !info.serieId || guardando} onClick={guardar}>{guardando ? 'Guardando…' : 'Guardar'}</Btn>
      </>
    }>
      {info.actualizando && (
        <div style={{ fontSize: 11.5, color: '#1C1C1A', background: '#F0F6F1', border: '1px solid #C5E3CE', borderRadius: 7, padding: '7px 10px', marginBottom: 10 }}>
          Este PDF tiene el mismo albarán/acta que una serie que ya tenías subida — se ha rellenado con los datos que ya había y los nuevos del PDF. Al guardar, se sustituye el PDF anterior por este.
        </div>
      )}

      {elemento && (
        <div style={{ fontSize: 12, color: '#9B9B97', marginBottom: 8 }}>
          {elemento.nombre}{elemento.designacion ? ` · ${elemento.designacion}` : ''}{elemento.fck ? ` · fck ${elemento.fck} N/mm²` : ''}
        </div>
      )}

      {/* Si el PDF trae una designación reconocible, la comparamos con la del elemento
          — ayuda a detectar si el acta se ha arrastrado al elemento equivocado */}
      {info.datos.designacion && (() => {
        const leida = info.datos.designacion.replace(/\s+/g, '');
        const propia = (elemento?.designacion || '').replace(/\s+/g, '').toUpperCase();
        const coincide = !propia || leida === propia;
        return (
          <div style={{ fontSize: 11.5, color: coincide ? '#9B9B97' : '#8A1F1F', marginBottom: 12, background: coincide ? '#F5F4F0' : '#FDECEC', borderRadius: 7, padding: '6px 10px' }}>
            Designación leída en el PDF: <strong>{leida}</strong>{!coincide && ' — no coincide con la del elemento, revisa que sea el acta correcta'}
          </div>
        );
      })()}

      <div style={{ marginBottom: 12 }}>
        <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Lote y serie</label>
        {loteInfo && serieInfo ? (
          <div style={{ fontSize: 13, fontWeight: 600, color: '#16160F', padding: '9px 12px', background: '#F5F4F0', borderRadius: 3, border: '1px solid #E6E4DD' }}>
            Lote {loteInfo.num} · Serie {serieInfo.num}
            {loteInfo.extra && <span style={{ marginLeft: 8, fontSize: 10.5, fontWeight: 700, color: '#C47610', background: '#FEF3DB', borderRadius: 4, padding: '2px 6px', letterSpacing: '0.02em' }}>LOTE EXTRA · fuera del mínimo normativo</span>}
          </div>
        ) : (
          <div style={{ fontSize: 12.5, color: '#8A1F1F', background: '#FDECEC', borderRadius: 3, padding: '9px 12px' }}>
            No se ha podido asignar automáticamente a ninguna serie libre de este elemento.
          </div>
        )}
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, marginBottom: 12 }}>
        <div>
          <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Nº de acta</label>
          <input value={numActa} onChange={e => setNumActa(e.target.value)} />
        </div>
        <div>
          <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Ref. albarán</label>
          <input value={refAlbaran} onChange={e => setRefAlbaran(e.target.value)} />
        </div>
        <div>
          <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Fecha de hormigonado</label>
          <input type="date" value={fechaHormigonado} onChange={e => setFechaHormigonado(e.target.value)} />
        </div>
        <div>
          <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Resist. 7 días (N/mm²)</label>
          <input type="number" value={resistencia7} onChange={e => setResistencia7(e.target.value)} style={{ fontVariantNumeric: 'tabular-nums' }} />
        </div>
        <div>
          <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Resist. 28 días · probeta 1</label>
          <input type="number" value={resistencia28a} onChange={e => setResistencia28a(e.target.value)} style={{ fontVariantNumeric: 'tabular-nums' }} />
        </div>
        <div>
          <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Resist. 28 días · probeta 2</label>
          <input type="number" value={resistencia28b} onChange={e => setResistencia28b(e.target.value)} style={{ fontVariantNumeric: 'tabular-nums' }} />
        </div>
        <div>
          <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Resist. 56 días (N/mm²)</label>
          <input type="number" value={resistencia56} onChange={e => setResistencia56(e.target.value)} style={{ fontVariantNumeric: 'tabular-nums' }} />
        </div>
      </div>

      <div style={{ marginBottom: 12 }}>
        <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Localización de la muestra</label>
        <input placeholder="p.ej. Zapata grúa y zapata pilar D12" value={localizacion} onChange={e => setLocalizacion(e.target.value)} />
      </div>

      {cumpleCalc !== null && (
        <div style={{ marginBottom: 12, display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          <Pill label={cumpleCalc ? `≥ fck (media 28d ${media28.toFixed(1)} ≥ ${elemento.fck} N/mm²)` : `< fck (media 28d ${media28.toFixed(1)} < ${elemento.fck} N/mm²)`} bg={cumpleCalc ? '#E8F5E0' : '#FDECEC'} color={cumpleCalc ? '#2D5E10' : '#8A1F1F'} />
          <span style={{ fontSize: 11, color: '#9B9B97' }}>Esta amasada — el cumplimiento del lote se decide por separado con todas sus amasadas.</span>
        </div>
      )}
      {valores28.length === 2 && recorridoRelativoOk({ resistencia28a, resistencia28b }) === false && (
        <div style={{ fontSize: 11.5, color: '#7C4A00', background: '#FEF3DB', borderRadius: 7, padding: '6px 10px', marginBottom: 12 }}>
          Recorrido entre probetas &gt; 13% — revisa la fiabilidad del ensayo (Código Estructural art. 57.5.4.3).
        </div>
      )}

      <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
        {urlVerPdf && <a href={urlVerPdf} target="_blank" rel="noreferrer" style={{ fontSize: 12, color: '#18180F', textDecoration: 'none', display: 'inline-flex', alignItems: 'center', gap: 4, padding: '5px 10px', borderRadius: 7, border: '1px solid #E0DFD9', background: '#fff' }}><Icon name="doc" size={12} /> {nombreArchivo || 'Ver PDF'}</a>}
        <button onClick={() => replaceRef.current?.click()} style={{ fontSize: 12, color: '#6B6B66', background: 'none', border: '1px dashed #E0DFD9', borderRadius: 7, padding: '5px 10px', cursor: 'pointer' }}>{info.esNuevo ? 'Cambiar PDF' : 'Sustituir PDF'}</button>
        <input ref={replaceRef} type="file" accept="application/pdf" style={{ display: 'none' }} onChange={elegirReemplazo} />
      </div>

      {confirmacion && <ConfirmMini titulo={confirmacion.titulo} texto={confirmacion.texto} onSi={confirmacion.onSi} onNo={() => setConfirmacion(null)} />}
    </Modal>
  );
}

// ─── MÓDULO: Placeholder ──────────────────────────────────────────────────────

function ModuloProximamente({ icono, titulo, descripcion }) {
  return (
    <div style={{ background: '#fff', border: '1px solid #E8E7E1', borderRadius: 12, padding: '48px 20px', display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 12, textAlign: 'center' }}>
      <div style={{ fontSize: 40 }}>{icono}</div>
      <div style={{ fontSize: 16, fontWeight: 600 }}>{titulo}</div>
      <div style={{ fontSize: 13, color: '#6B6B66', maxWidth: 380, lineHeight: 1.6 }}>{descripcion}</div>
      <div style={{ marginTop: 4, fontSize: 12, color: '#A5A5A0', background: '#F5F4F0', padding: '4px 12px', borderRadius: 20 }}>Próximamente</div>
    </div>
  );
}

// ─── Vista: Hoy ───────────────────────────────────────────────────────────────

// Calcula las alertas activas de todas las obras
function calcularAlertas(obras) {
  const incSinRevisar = obras.flatMap(o =>
    o.incidencias
      .filter(i => i.estado !== 'resuelta' && diasSinRevisar(i) >= 10)
      .map(i => ({ obra: o, inc: i, dias: diasSinRevisar(i) }))
  ).sort((a, b) => b.dias - a.dias);

  const tareasVencidas = obras.flatMap(o =>
    (o.apuntes || [])
      .filter(a => a.tipo === 'tarea' && !a.hecha && a.fechaLimite && diasHasta(a.fechaLimite) < 0)
      .map(a => ({ obra: o, tarea: a, dias: -diasHasta(a.fechaLimite) }))
  ).sort((a, b) => b.dias - a.dias);

  const tareasProximas = obras.flatMap(o =>
    (o.apuntes || [])
      .filter(a => a.tipo === 'tarea' && !a.hecha && a.fechaLimite && diasHasta(a.fechaLimite) >= 0 && diasHasta(a.fechaLimite) <= 2)
      .map(a => ({ obra: o, tarea: a, dias: diasHasta(a.fechaLimite) }))
  ).sort((a, b) => a.dias - b.dias);

  return { incSinRevisar, tareasVencidas, tareasProximas, total: incSinRevisar.length + tareasVencidas.length + tareasProximas.length };
}

function VistaAlertas({ obras, onIrObra, isMobile }) {
  const { incSinRevisar, tareasVencidas, tareasProximas, total } = calcularAlertas(obras);
  const pad = isMobile ? '14px' : '18px 22px';

  const SeccionHeader = ({ titulo, count, color }) => (
    <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 11 }}>
      <span style={{ fontSize: 14, color: color, fontWeight: 400 }}>/</span>
      <span style={{ fontSize: 12.5, fontWeight: 600, color: '#141412', letterSpacing: '0.02em' }}>{titulo}</span>
      <span style={{ fontSize: 11, padding: '1px 8px', borderRadius: 4, background: color + '1A', color, fontWeight: 600 }}>{count}</span>
    </div>
  );

  const Fila = ({ obra, titulo, etiqueta, etColor, etBg, accent }) => (
    <div onClick={() => onIrObra(obra)} className="obra-card"
      style={{ background: '#fff', borderRadius: 10, boxShadow: '0 1px 3px rgba(0,0,0,0.06)', padding: '11px 14px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: 12, borderLeft: `3px solid ${accent}` }}>
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ fontSize: 13, fontWeight: 500, color: '#141412', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{titulo}</div>
        <div style={{ fontSize: 12, color: '#9B9B97', marginTop: 2, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{obra.nombre}</div>
      </div>
      <span style={{ fontSize: 11, color: etColor, fontWeight: 500, whiteSpace: 'nowrap', background: etBg, padding: '2px 8px', borderRadius: 20, flexShrink: 0 }}>{etiqueta}</span>
    </div>
  );

  return (
    <div style={{ flex: 1, display: 'flex', flexDirection: 'column', overflow: 'hidden' }}>
      {/* Banner con fondo arquitectónico animado */}
      <div className="dash-banner" style={{ borderBottom: '1px solid #ECEAE4', padding: isMobile ? '18px 16px' : '22px 22px', paddingTop: isMobile ? 'calc(18px + env(safe-area-inset-top))' : '22px', flexShrink: 0 }}>
        <div className="arch-grid" />
        <div className="dash-banner-ring db-r1" />
        <div className="dash-banner-ring db-r2" />
        <div className="dash-beam" />
        <div className="dash-title" style={{ position: 'relative', zIndex: 2 }}>
          <div style={{ fontSize: isMobile ? 18 : 20, fontWeight: 700, color: '#F2F1ED', letterSpacing: '0.01em', display: 'flex', alignItems: 'baseline', gap: 7 }}>
            Alertas <span style={{ fontSize: 13, color: '#8AA88A' }}>.</span>
          </div>
          <div style={{ fontSize: 12, color: 'rgba(255,255,255,0.5)', marginTop: 3 }}>{total > 0 ? `${total} aviso${total !== 1 ? 's' : ''} requieren tu atención` : 'Sin avisos pendientes'}</div>
        </div>
      </div>

      <div style={{ flex: 1, overflow: 'auto', padding: pad, display: 'flex', flexDirection: 'column', gap: 20 }}>

        {total === 0 && (
          <div style={{ textAlign: 'center', padding: '80px 20px', display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 14 }}>
            <div style={{ width: 56, height: 56, borderRadius: 12, background: '#1C1C1A', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 26, color: '#fff', fontWeight: 300 }}>✓</div>
            <div style={{ fontSize: 16, fontWeight: 600 }}>Todo al día</div>
            <div style={{ fontSize: 13, color: '#9B9B97' }}>No hay incidencias ni tareas que requieran atención</div>
          </div>
        )}

        {/* Tareas vencidas */}
        {tareasVencidas.length > 0 && (
          <div>
            <SeccionHeader titulo="Tareas vencidas" count={tareasVencidas.length} color="#8A1F1F" />
            <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
              {tareasVencidas.map(({ obra, tarea, dias }) => (
                <Fila key={tarea.id} obra={obra} titulo={textoApuntePla(tarea)}
                  etiqueta={dias === 0 ? 'Vence hoy' : `Hace ${dias}d`} etColor="#8A1F1F" etBg="#FDECEC" accent="#E24B4A" />
              ))}
            </div>
          </div>
        )}

        {/* Tareas próximas a vencer */}
        {tareasProximas.length > 0 && (
          <div>
            <SeccionHeader titulo="Tareas próximas a vencer" count={tareasProximas.length} color="#7C4A00" />
            <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
              {tareasProximas.map(({ obra, tarea, dias }) => (
                <Fila key={tarea.id} obra={obra} titulo={textoApuntePla(tarea)}
                  etiqueta={dias === 0 ? 'Vence hoy' : dias === 1 ? 'Mañana' : `En ${dias} días`} etColor="#7C4A00" etBg="#FEF3DB" accent="#D48A0C" />
              ))}
            </div>
          </div>
        )}

        {/* Incidencias sin revisar +10 días */}
        {incSinRevisar.length > 0 && (
          <div>
            <SeccionHeader titulo="Incidencias sin revisar +10 días" count={incSinRevisar.length} color="#7C4A00" />
            <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
              {incSinRevisar.map(({ obra, inc, dias }) => (
                <Fila key={inc.id} obra={obra} titulo={inc.titulo}
                  etiqueta={`${dias} días`} etColor="#7C4A00" etBg="#FEF3DB" accent="#D48A0C" />
              ))}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

// ─── Detalle de Obra ──────────────────────────────────────────────────────────

// ─── Módulo Acta de Visita de Obra ────────────────────────────────────────────

function getDefaultEquipo() {
  return [
    { id: uid(), nombre: 'PROJECT MANAGER',                    grupo: 'PROJECT MANAGER',       personas: [{ id: uid(), empresa: '', nombre: '', email: '', tel: '', asistio: false }] },
    { id: uid(), nombre: 'DIRECCIÓN DE OBRA (DO)',             grupo: 'DIRECCIÓN FACULTATIVA',  personas: [{ id: uid(), empresa: '', nombre: '', email: '', tel: '', asistio: false }] },
    { id: uid(), nombre: 'DIRECCIÓN DE EJECUCIÓN (DEO)',       grupo: 'DIRECCIÓN DE EJECUCIÓN', personas: [{ id: uid(), empresa: 'PLAAT', nombre: 'Xavier Pla', email: 'xpla@plaat.es', tel: '629 72 72 62', asistio: false }] },
    { id: uid(), nombre: 'ING. ESTRUCTURAS',                   grupo: 'DIRECCIÓN DE EJECUCIÓN', personas: [{ id: uid(), empresa: '', nombre: '', email: '', tel: '', asistio: false }] },
    { id: uid(), nombre: 'ING. INSTALACIONES',                 grupo: 'DIRECCIÓN DE EJECUCIÓN', personas: [{ id: uid(), empresa: '', nombre: '', email: '', tel: '', asistio: false }] },
    { id: uid(), nombre: 'COORDINADOR DE SEGURIDAD (CSS)',     grupo: 'DIRECCIÓN DE EJECUCIÓN', personas: [{ id: uid(), empresa: '', nombre: '', email: '', tel: '', asistio: false }] },
    { id: uid(), nombre: 'CONTRATISTA (EC)',                   grupo: 'CONTRATISTA',            personas: [{ id: uid(), empresa: '', nombre: '', email: '', tel: '', asistio: false }] },
  ];
}

function getDefaultSecciones() {
  return [
    { id: uid(), codigo: '1', titulo: 'TEMAS GENERALES, ARQUITECTURA Y ESTRUCTURA', temas: [] },
    { id: uid(), codigo: '2', titulo: 'INSTALACIONES',    temas: [] },
    { id: uid(), codigo: '3', titulo: 'CONTROL DE CALIDAD', temas: [] },
    { id: uid(), codigo: '4', titulo: 'LEED & BREAM',     temas: [] },
    { id: uid(), codigo: '5', titulo: 'PLANIFICACIÓN',    temas: [] },
  ];
}

function migrateVO(raw) {
  let vo = raw ? { ...raw } : {};
  if (!vo.num) vo.num = 1;
  if (!vo.fechaActa) vo.fechaActa = today();
  // Llista de responsables d'aquesta obra — es sembra amb RESP_VO la primera vegada i a partir
  // d'aquí és totalment editable (afegir/reanomenar/eliminar) sense afectar altres obres.
  // Migració: si ja hi havia `vo.respExtra` (versió anterior, només permetia afegir-ne),
  // s'incorporen els seus codis a la nova llista perquè no es perdin.
  if (!Array.isArray(vo.respList)) {
    const legacy = Array.isArray(vo.respExtra) ? vo.respExtra : [];
    vo.respList = Array.from(new Set([...RESP_VO, ...legacy]));
  }
  if (!vo.estadoObra) vo.estadoObra = { descripcion: '', ubicacions: [] };

  // B — Trabajos en curso
  if (!Array.isArray(vo.trabajosEnCurso)) vo.trabajosEnCurso = [];
  // El número (p.ex. "B.3") és editable a mà des de la UI (no es recalcula sol per ordre,
  // a diferència de les seccions) — les actes antigues sense `codigo` reben el seu número
  // actual segons la posició, per no canviar res de cop en obrir-les.
  vo.trabajosEnCurso = vo.trabajosEnCurso.map((tr, i) => {
    if (!tr.codigo) return { ...tr, codigo: `B.${i + 1}` };
    // Compatibilitat amb la breu finestra (abans d'afegir el prefix "B." al valor per
    // defecte) en què es guardava només el número, p.ex. "3" en lloc de "B.3" — com el
    // camp ja quedava marcat com "editat" en desar-se, `migrateVO` mai el tornava a tocar.
    // Només es corregeix si és exactament un número; una etiqueta lliure (amb lletres)
    // es deixa intacta perquè pot ser un criteri de numeració triat a mà.
    if (/^\d+$/.test(tr.codigo)) return { ...tr, codigo: `B.${tr.codigo}` };
    return tr;
  });

  // 6 — Seguiment hitos contractuals (Plazos esenciales / intermedios)
  if (!vo.hitos || typeof vo.hitos !== 'object') vo.hitos = { esenciales: [], intermedios: [] };
  if (!Array.isArray(vo.hitos.esenciales))  vo.hitos.esenciales  = [];
  if (!Array.isArray(vo.hitos.intermedios)) vo.hitos.intermedios = [];

  // 7 — Seguiment contractacions
  if (!Array.isArray(vo.contrataciones)) vo.contrataciones = [];

  // 8 — Clima (fins a 7 dies)
  if (!Array.isArray(vo.clima)) vo.clima = [];

  // Migrar fotos antigues (format pla) a estructura d'ubicacions
  if (!vo.estadoObra.ubicacions) {
    const fotesVelles = vo.estadoObra.fotos || [];
    vo.estadoObra.ubicacions = fotesVelles.length > 0
      ? [{ id: uid(), nom: '', fotos: fotesVelles }]
      : [];
    delete vo.estadoObra.fotos;
  }
  if (!Array.isArray(vo.equipo)) {
    const eq = getDefaultEquipo();
    // try to recover old object-style equipo
    if (vo.equipo && typeof vo.equipo === 'object') {
      const old = vo.equipo;
      eq.forEach(r => {
        const k = r.nombre.toLowerCase().includes('deo') ? 'deo' : r.nombre.toLowerCase().includes('do') ? 'do' : null;
        if (k && old[k]) { const d = old[k]; r.personas[0] = { ...r.personas[0], empresa: d.empresa||'', nombre: d.personas||'', email: d.contacto||'' }; }
      });
    }
    vo.equipo = eq;
  }
  // Afegir grup per defecte als rols LEGACY (dades antigues que no tenien el camp `grupo`
  // directament). Un rol creat per l'usuari amb `grupo: ''` explícit és un grup NOU pendent
  // de nom — si aquí es tractés igual que un legacy, cada guardat el tornaria a fusionar amb
  // "DIRECCIÓN DE EJECUCIÓN" i mai es podria crear un grup nou (bug real detectat).
  vo.equipo = vo.equipo.map(r => {
    if (r.grupo !== undefined) return r;
    const n = r.nombre.toUpperCase();
    let grupo = '';
    if (n.includes('PROJECT MANAGER')) grupo = 'PROJECT MANAGER';
    else if (n.includes('OBRA (DO)') || n.includes('FACULTATIVA')) grupo = 'DIRECCIÓN FACULTATIVA';
    else if (n.includes('CONTRATISTA') || n.includes('CONTRACTISTA')) grupo = 'CONTRATISTA';
    else grupo = 'DIRECCIÓN DE EJECUCIÓN';
    return { ...r, grupo };
  });
  // Firmes: la llista de rols disponibles surt directament de vo.equipo (cada obra es
  // personalitza sola) en lloc d'una llista global fixa — "promotor" és l'únic cas especial,
  // no és un rol de l'equip, ve directament de les dades de la pròpia obra.
  if (!Array.isArray(vo.firmasSeleccionadas)) {
    vo.firmasSeleccionadas = ['promotor', ...vo.equipo.map(r => r.id)];
  } else {
    // Migració d'actes antigues: abans els ids venien de ROLES_FIRMA_LEGACY ('pm','do','deo',
    // 'css','ec','dao') en lloc de l'id real del rol a vo.equipo — es tradueixen als rols
    // equivalents (pel mateix prefix `clau` que s'usava abans per cercar l'empresa) perquè
    // no es perdi la selecció que ja tenia l'usuari.
    const idsLegacy = new Set(ROLES_FIRMA_LEGACY.map(r => r.id));
    if (vo.firmasSeleccionadas.some(id => idsLegacy.has(id))) {
      const nova = [];
      vo.firmasSeleccionadas.forEach(id => {
        if (id === 'promotor') { nova.push('promotor'); return; }
        const legacy = ROLES_FIRMA_LEGACY.find(r => r.id === id);
        if (!legacy) { if (!nova.includes(id)) nova.push(id); return; }
        const claus = Array.isArray(legacy.clau) ? legacy.clau : [legacy.clau];
        vo.equipo.forEach(rol => {
          const n = (rol.nombre || '').toUpperCase();
          if (claus.some(c => n.includes(c.toUpperCase().slice(0, 8))) && !nova.includes(rol.id)) nova.push(rol.id);
        });
      });
      vo.firmasSeleccionadas = nova;
    }
  }
  // Rols que firmen com a "informats" (separats a part al quadre de firmes, amb la nota
  // "Firman como informados") en lloc de firmants normals. Retrocompatible: per defecte buit.
  if (!Array.isArray(vo.firmasInformadas)) {
    vo.firmasInformadas = [];
  }
  if (!Array.isArray(vo.secciones)) {
    const secs = getDefaultSecciones();
    if (Array.isArray(vo.temas)) {
      vo.temas.forEach(t => {
        const sec = secs.find(s => s.codigo === t.seccion);
        if (sec) sec.temas.push({ ...t, entradas: (t.entradas||[]).map(e => ({ ...e, fin: e.fin||'' })) });
      });
    }
    vo.secciones = secs;
  }
  // ensure every entry has fin field + títol per defecte als temes antics
  vo.secciones = vo.secciones.map(s => ({ ...s, temas: (s.temas||[]).map(t => ({
    ...t,
    titulo: t.titulo || (t.entradas?.[0]?.texto?.slice(0,60) || ''),
    entradas: (t.entradas||[]).map(e => ({
      fin: '', ...e,
      resp: Array.isArray(e.resp) ? e.resp : (e.resp ? [e.resp] : []),
      // Migració retrocompatible: si encara no té el camp manual "nueva", es calcula
      // UNA VEGADA a partir de l'antic actaNum, i a partir d'ara passa a ser un botó manual (N)
      nueva: e.nueva !== undefined ? e.nueva : (e.actaNum === vo.num),
    })),
  })) }));
  return vo;
}

// Aplica el mateix canvi de camp a l'entrada (per id) d'un altre `vo` (l'acta viva
// o una altra versió arxivada). Si no la troba (p. ex. el tema ja no hi és en aquella
// còpia) retorna el mateix objecte sense tocar-lo. Mai recalcula `resuelto`/`resueltoEnActa`
// del tema destí: la correcció es propaga tal qual, sense alterar l'estat de resolt de cap altra acta.
function patchEntradaVO(voObj, secId, temaId, entId, campo, val) {
  let trobat = false;
  const secciones = voObj.secciones.map(s => {
    if (s.id !== secId) return s;
    return { ...s, temas: s.temas.map(t => {
      if (t.id !== temaId) return t;
      const idxActual = t.entradas.findIndex(e => e.id === entId);
      if (idxActual === -1) return t;
      trobat = true;
      const entradaNova = { ...t.entradas[idxActual], [campo]: val };
      let entradas = t.entradas.map((e, i) => i === idxActual ? entradaNova : e);
      // Si es corregeix la data, recol·loca l'entrada al seu lloc cronològic
      // (les entrades es llisten per data, no es queda allà on era).
      if (campo === 'fecha') entradas = inserirPerData(entradas.filter(e => e.id !== entId), entradaNova);
      return { ...t, entradas };
    }) };
  });
  return trobat ? { ...voObj, secciones } : voObj;
}
function patchTemaVO(voObj, secId, temaId, campo, val) {
  let trobat = false;
  const secciones = voObj.secciones.map(s => {
    if (s.id !== secId) return s;
    return { ...s, temas: s.temas.map(t => {
      if (t.id !== temaId) return t;
      trobat = true;
      return { ...t, [campo]: val };
    }) };
  });
  return trobat ? { ...voObj, secciones } : voObj;
}
// Insereix `item` dins `llista` a la posició que li correspon segons `item.fecha`
// (abans del primer que tingui una data posterior; al final si no n'hi ha cap).
function inserirPerData(llista, item) {
  let idx = llista.findIndex(e => (e.fecha||'') > (item.fecha||''));
  if (idx === -1) idx = llista.length;
  return [...llista.slice(0, idx), item, ...llista.slice(idx)];
}
// Insereix una entrada nova (p. ex. un punt de seguiment afegit des d'una acta antiga)
// al tema (per id) d'un altre `vo`, per ordre de data entre les entrades existents.
function insertEntradaVO(voObj, secId, temaId, entrada) {
  let trobat = false;
  const secciones = voObj.secciones.map(s => {
    if (s.id !== secId) return s;
    return { ...s, temas: s.temas.map(t => {
      if (t.id !== temaId) return t;
      if (t.entradas.some(e => e.id === entrada.id)) return t; // ja hi és, no duplicar
      trobat = true;
      return { ...t, entradas: inserirPerData(t.entradas, entrada) };
    }) };
  });
  return trobat ? { ...voObj, secciones } : voObj;
}
// Insereix un tema nou (p. ex. creat des d'una acta antiga) a la secció (per id) d'un
// altre `vo`, per ordre de data (de la seva primera entrada) entre els temes existents.
// El `num` es reassigna al següent lliure d'aquella secció al destí — mai renumera la resta.
function insertTemaVO(voObj, secId, tema) {
  let trobat = false;
  const secciones = voObj.secciones.map(s => {
    if (s.id !== secId) return s;
    if (s.temas.some(t => t.id === tema.id)) return s; // ja hi és, no duplicar
    trobat = true;
    const nums = s.temas.map(t => parseInt((t.num||'').split('.').pop()||'0', 10));
    const n = (nums.length ? Math.max(...nums) : 0) + 1;
    const temaAmbNum = { ...tema, num: `${s.codigo}.${String(n).padStart(2,'0')}` };
    const dataTema = tema.entradas?.[0]?.fecha || '';
    const idx = (() => { const i = s.temas.findIndex(t => (t.entradas?.[0]?.fecha||'') > dataTema); return i === -1 ? s.temas.length : i; })();
    return { ...s, temas: [...s.temas.slice(0, idx), temaAmbNum, ...s.temas.slice(idx)] };
  });
  return trobat ? { ...voObj, secciones } : voObj;
}

// Números de tema que surten més d'una vegada dins d'una acta. Han de ser únics: el número
// és el que identifica el punt a totes les actes ja emeses i al PDF.
function numsRepetitsVO(voObj) {
  const comptes = {};
  (voObj?.secciones || []).forEach(s => (s.temas || []).forEach(t => {
    const k = String(t.num || '').trim();
    if (k) comptes[k] = (comptes[k] || 0) + 1;
  }));
  return Object.keys(comptes).filter(k => comptes[k] > 1);
}

// Prepara la recuperació de la numeració de temes a partir d'una acta ja exportada
// (còpia congelada de `actas_vo_versions`): per a cada tema de l'acta actual busca el mateix
// tema per `id` dins la versió i li torna el número amb què va sortir en aquell PDF.
// Garanties:
//   · no s'esborra ni es perd cap tema — només es reescriu el camp `num`;
//   · els temes afegits després d'aquella exportació (no hi són a la versió) conserven el seu
//     número, i només si xoca amb un dels recuperats reben el primer lliure de la seva secció;
//   · els números recuperats es reserven abans de res, així cap tema nou els pot ocupar.
// Torna { vo, canvis } — `canvis` és només per previsualitzar (una fila per tema que es mou).
function planRestaurarNums(voActual, voVersio) {
  const original = new Map();
  (voVersio?.secciones || []).forEach(s => (s.temas || []).forEach(t => {
    const n = String(t.num || '').trim();
    if (n) original.set(t.id, n);
  }));

  const canvis = [];
  const secciones = (voActual.secciones || []).map(sec => {
    const temas = sec.temas || [];
    const reservats = new Set();
    temas.forEach(t => { const o = original.get(t.id); if (o) reservats.add(o); });

    const usats = new Set();
    const seguentLliure = () => {
      for (let n = 1; n <= 999; n++) {
        const cand = `${sec.codigo}.${String(n).padStart(2, '0')}`;
        if (!usats.has(cand) && !reservats.has(cand)) return cand;
      }
      return `${sec.codigo}.${String(temas.length + 1).padStart(2, '0')}`;
    };

    const temasNous = temas.map(t => {
      const actual = String(t.num || '').trim();
      const o = original.get(t.id);
      let num, estat;
      if (o && !usats.has(o)) {
        num = o; estat = (o === actual) ? 'igual' : 'recuperat';
      } else if (!o && actual && !usats.has(actual) && !reservats.has(actual)) {
        num = actual; estat = 'igual';
      } else {
        num = seguentLliure(); estat = o ? 'duplicat' : 'reasignat';
      }
      usats.add(num);
      if (estat !== 'igual') canvis.push({ secCodigo: sec.codigo, titulo: t.titulo, de: actual || '—', a: num, estat });
      return { ...t, num };
    });
    return { ...sec, temas: temasNous };
  });

  return { vo: { ...voActual, secciones }, canvis };
}

// ── ModuloActaVO ─────────────────────────────────────────────────────────────
function ModuloActaVO({ obra, onSave }) {
  const isMobile = useIsMobile();
  const [voLocal, setVoLocal] = useState(null);
  const [cargandoVO, setCargandoVO] = useState(false);
  const [climaCarregant, setClimaCarregant] = useState(false);
  const [climaError, setClimaError] = useState('');
  const [showMapaClima, setShowMapaClima] = useState(false);
  const NUM = { fontVariantNumeric: 'tabular-nums', letterSpacing: '0.01em' };

  // Si obra.actaVO és null (Fase 1 o mòdul no carregat), el carrega directament de Supabase
  useEffect(() => {
    if (obra.actaVO !== null && obra.actaVO !== undefined) {
      setVoLocal(migrateVO(obra.actaVO));
    } else if (window.db && obra.id) {
      setCargandoVO(true);
      window.db.getModulo('actas_vo', obra.id).then(rows => {
        const raw = rows?.[0]?.data || null;
        if (raw) {
          // Netejar fotos amb base64 antic (massa pesades) — conservar només path i url
          const netejat = {
            ...raw,
            estadoObra: {
              ...( raw.estadoObra || {} ),
              fotos: (raw.estadoObra?.fotos || []).map(f => ({
                id: f.id, path: f.path,
                // Regenerar URL pública si té path, sinó conservar URL existent
                url: f.path
                  ? `${window._supabaseUrl}/storage/v1/object/public/plaat-fotos/${f.path}`
                  : (f.url || ''),
                // Eliminar el base64 (data) que pesa molt
              })),
            },
          };
          const migrated = migrateVO(netejat);
          setVoLocal(migrated);
        } else {
          setVoLocal(migrateVO(null));
        }
        setCargandoVO(false);
      }).catch(err => {
        console.error('Error carregant actaVO:', err);
        setVoLocal(migrateVO(null));
        setCargandoVO(false);
      });
    } else {
      setVoLocal(migrateVO(obra.actaVO));
    }
  }, [obra.id, obra.actaVO]);

  // Sincronitzar quan obra.actaVO canvia des de fora (Fase 2)
  useEffect(() => {
    if (obra.actaVO !== null && obra.actaVO !== undefined) {
      setVoLocal(migrateVO(obra.actaVO));
    }
  }, [obra.actaVO]);

  // Versions arxivades: còpia congelada de cada acta ja exportada (taula `actas_vo_versions`,
  // una fila per número), totalment separada de l'acta viva — obrir-ne una per corregir-la
  // mai toca `obra.actaVO` ni a l'inrevés.
  const [editingVersion, setEditingVersion] = useState(null); // { id, data, corregida, corregida_en } o null
  const [showVersions,   setShowVersions]   = useState(false);
  const [versiones,      setVersiones]      = useState(null); // null = encara no carregades
  const [cargandoVersiones, setCargandoVersiones] = useState(false);
  const [colisioPendent, setColisioPendent] = useState(null); // número d'acta en col·lisió, o null
  const [restaurarNum,   setRestaurarNum]   = useState(null); // { versionId } mentre es restaura la numeració
  const versionSaveRef   = useRef(null);
  const versionSaveTimer = useRef(null);

  function scheduleGuardarVersion(payload) {
    versionSaveRef.current = payload;
    if (versionSaveTimer.current) clearTimeout(versionSaveTimer.current);
    versionSaveTimer.current = setTimeout(flushVersionSave, 700);
  }
  function flushVersionSave() {
    if (versionSaveTimer.current) { clearTimeout(versionSaveTimer.current); versionSaveTimer.current = null; }
    const payload = versionSaveRef.current;
    versionSaveRef.current = null;
    if (!payload) return;
    window.db.upsertModulo('actas_vo_versions', { ...payload, updated_at: now() });
  }
  // Assegura que no es perd cap edició pendent de la versió en tancar/sortir del mòdul
  useEffect(() => () => { flushVersionSave(); }, []);

  const vo = editingVersion ? editingVersion.data : (voLocal || migrateVO(null));
  // Sempre apunta a la `vo` més recent, encara que encara no s'hagi repintat: evita que
  // es perdin fotos quan se'n pengen vàries alhora (cada callback asíncron de pickFiles
  // partia de la mateixa `vo` capturada al clic i es trepitjaven entre elles).
  const voRef = useRef(vo);
  voRef.current = vo;
  const [showEquipo,    setShowEquipo]    = useState(false);
  const [showHistorico, setShowHistorico] = useState(false);
  const [borrar,        setBorrar]        = useState(null);
  const [generando,     setGenerando]     = useState(false);
  const [editandoSec,   setEditandoSec]   = useState(null);
  const [confirmacion,  setConfirmacion]  = useState(null); // id sección editando nombre

  function guardarVO(nuevo) {
    voRef.current = nuevo;
    if (editingVersion) {
      const actualizada = { ...editingVersion, data: nuevo };
      setEditingVersion(actualizada);
      scheduleGuardarVersion({ id: actualizada.id, obra_id: obra.id, data: nuevo, corregida: actualizada.corregida || false, corregida_en: actualizada.corregida_en || null });
      return;
    }
    setVoLocal(nuevo);
    onSave({ ...obra, actaVO: nuevo });
  }

  async function abrirVersions() {
    setShowVersions(true);
    if (versiones !== null) return;
    setCargandoVersiones(true);
    try {
      const rows = await window.db.getModulo('actas_vo_versions', obra.id);
      setVersiones(rows || []);
    } catch { setVersiones([]); }
    setCargandoVersiones(false);
  }
  function abrirVersion(row) {
    setEditingVersion({ id: row.id, data: migrateVO(row.data), corregida: !!row.corregida, corregida_en: row.corregida_en || null });
    setShowVersions(false);
  }
  function tancarVersion() {
    flushVersionSave();
    setEditingVersion(null);
  }

  // Propaga una correcció feta mentre s'edita una acta arxivada (`editingVersion`) cap
  // endavant: a l'acta viva i a totes les altres versions ja exportades amb número superior.
  // És un acta viva — si es corregeix un tema/entrada antic, la correcció es manté en totes
  // les actes posteriors tret que aquell tema s'hagi resolt pel mig (llavors `patchFn` no
  // toca `resuelto`/`resueltoEnActa` de cap versió, només el camp corregit).
  async function propagarForward(patchFn) {
    if (!editingVersion) return;
    const numEditat = editingVersion.data.num;

    const liveBase = migrateVO(obra.actaVO);
    const liveNou = patchFn(liveBase);
    if (liveNou !== liveBase) {
      setVoLocal(liveNou);
      onSave({ ...obra, actaVO: liveNou });
    }

    let llista = versiones;
    if (llista === null) {
      try { llista = await window.db.getModulo('actas_vo_versions', obra.id); } catch { llista = []; }
    }
    const posteriors = (llista || []).filter(r => r.id !== editingVersion.id && (r.data?.num || 0) > numEditat);
    for (const r of posteriors) {
      const base = migrateVO(r.data);
      const nouData = patchFn(base);
      if (nouData !== base) {
        const actualitzada = { ...r, data: nouData, updated_at: now() };
        window.db.upsertModulo('actas_vo_versions', actualitzada);
        setVersiones(list => list ? list.map(x => x.id === r.id ? actualitzada : x) : list);
      }
    }
  }

  // Equipo
  function updRol(id, campo, val) {
    guardarVO({ ...vo, equipo: vo.equipo.map(r => r.id === id ? { ...r, [campo]: val } : r) });
  }
  function addPersona(rolId) {
    guardarVO({ ...vo, equipo: vo.equipo.map(r => r.id === rolId ? { ...r, personas: [...(r.personas||[]), { id: uid(), empresa: '', nombre: '', email: '', tel: '', asistio: false }] } : r) });
  }
  function updPersona(rolId, pId, campo, val) {
    guardarVO({ ...vo, equipo: vo.equipo.map(r => r.id !== rolId ? r : { ...r, personas: r.personas.map(p => p.id === pId ? { ...p, [campo]: val } : p) }) });
  }
  function delPersona(rolId, pId) {
    guardarVO({ ...vo, equipo: vo.equipo.map(r => r.id !== rolId ? r : { ...r, personas: r.personas.filter(p => p.id !== pId) }) });
  }
  function addRol() {
    // grupo: '' explícit → nou grup pendent de nom (vegeu comentari a migrateVO sobre per què
    // no es pot ometre aquest camp).
    guardarVO({ ...vo, equipo: [...vo.equipo, { id: uid(), nombre: 'NUEVO ROL', grupo: '', personas: [{ id: uid(), empresa: '', nombre: '', email: '', tel: '', asistio: false }] }] });
  }
  function delRol(id) { guardarVO({ ...vo, equipo: vo.equipo.filter(r => r.id !== id) }); }
  // Llista de responsables d'aquesta obra (vo.respList) — totalment editable: afegir, reanomenar
  // i eliminar, sense distinció entre codis "de sèrie" i personalitzats.
  function addResp(codi) {
    const c = (codi || '').trim().toUpperCase();
    if (!c || (vo.respList || []).includes(c)) return;
    guardarVO({ ...vo, respList: [...(vo.respList || []), c] });
  }
  // Reanomena un codi — propaga el canvi als seguiments que ja el tinguin assignat perquè no
  // quedin amb un codi "orfe" que ja no apareix al llistat.
  function editResp(codiAntic, codiNou) {
    const c = (codiNou || '').trim().toUpperCase();
    if (!c || c === codiAntic || (vo.respList || []).includes(c)) return;
    guardarVO({
      ...vo,
      respList: (vo.respList || []).map(x => x === codiAntic ? c : x),
      secciones: vo.secciones.map(s => ({ ...s, temas: (s.temas||[]).map(t => ({ ...t, entradas: (t.entradas||[]).map(e =>
        Array.isArray(e.resp) && e.resp.includes(codiAntic) ? { ...e, resp: e.resp.map(r => r === codiAntic ? c : r) } : e
      ) })) })),
    });
  }
  // Elimina un codi del llistat d'aquesta obra — no toca els seguiments que ja el tinguin
  // assignat (el conserven com a text, igual que si s'esborrés un rol de l'equip).
  function delResp(codi) {
    guardarVO({ ...vo, respList: (vo.respList || []).filter(x => x !== codi) });
  }
  // Afegeix un codi nou al llistat de l'obra I el marca actiu en una entrada concreta, tot en
  // una sola crida a guardarVO(). Cal fer-ho així i no amb addResp() + onUpdEntrada() seguits:
  // totes dues crides partirien del mateix `vo` (closure d'aquest render) i, com que guardarVO()
  // no fa servir l'actualització funcional de setState, la segona crida sobreescriuria la
  // primera — el codi nou es quedava fora de vo.respList encara que la UI el donés per afegit.
  function addRespYMarcarEnEntrada(codi, secId, temaId, entId) {
    const c = (codi || '').trim().toUpperCase();
    if (!c) return;
    const respList = (vo.respList || []).includes(c) ? (vo.respList || []) : [...(vo.respList || []), c];
    const temaActual = vo.secciones.find(s => s.id === secId)?.temas?.find(t => t.id === temaId);
    const entradaActual = temaActual?.entradas?.find(e => e.id === entId);
    const respActual = Array.isArray(entradaActual?.resp) ? entradaActual.resp : (entradaActual?.resp ? [entradaActual.resp] : []);
    const respFinal = respActual.includes(c) ? respActual : [...respActual, c];
    guardarVO({
      ...vo,
      respList,
      secciones: vo.secciones.map(s => s.id !== secId ? s : { ...s, temas: (s.temas||[]).map(t => t.id !== temaId ? t : { ...t, entradas: t.entradas.map(e => e.id === entId ? { ...e, resp: respFinal } : e) }) }),
    });
    // Igual que updEntrada(): si s'està editant una versió arxivada, el canvi de responsable
    // es propaga a les actes posteriors que encara no s'hagin corregit.
    if (editingVersion) propagarForward(v => patchEntradaVO(v, secId, temaId, entId, 'resp', respFinal));
  }
  function moveRol(id, dir) {
    // Les files es mouen dins del seu propi grup, no dins de l'array pla sencer: si es
    // bescanviessin posicions directament a l'array, un rol intercalat amb un altre grup
    // (p.ex. afegit amb "+ Añadir rol a este grupo") podia bescanviar-se amb un veí d'un
    // altre grup sense que es notés cap canvi visual (es filtra per grupo en pintar), fent
    // que calguessin diversos clics "invisibles" abans que un bescanvi real dins del mateix
    // grup saltés la fila de cop diverses posicions.
    const eq = [...(vo.equipo||[])];
    const rol = eq.find(r => r.id === id);
    if (!rol) return;
    const grupo = rol.grupo || '';
    const idxGlobals = eq.reduce((a, r, i) => (r.grupo||'') === grupo ? [...a, i] : a, []);
    const miembros = idxGlobals.map(i => eq[i]);
    const pos = miembros.findIndex(r => r.id === id);
    const nuevaPos = pos + dir;
    if (nuevaPos < 0 || nuevaPos >= miembros.length) return;
    [miembros[pos], miembros[nuevaPos]] = [miembros[nuevaPos], miembros[pos]];
    idxGlobals.forEach((globalIdx, i) => { eq[globalIdx] = miembros[i]; });
    guardarVO({ ...vo, equipo: eq });
  }
  function moveGrupo(nombreGrupo, dir) {
    // Movem el bloc sencer de rols d'aquest grup (mantenint-ne l'ordre intern) respecte al
    // grup veí, sense tocar l'ordre dels rols dins de cada grup.
    const eq = vo.equipo || [];
    const grupsOrdre = [];
    const vist = new Set();
    eq.forEach(r => { const g = r.grupo || ''; if (!vist.has(g)) { vist.add(g); grupsOrdre.push(g); } });
    const idx = grupsOrdre.indexOf(nombreGrupo);
    const nuevaPos = idx + dir;
    if (idx < 0 || nuevaPos < 0 || nuevaPos >= grupsOrdre.length) return;
    [grupsOrdre[idx], grupsOrdre[nuevaPos]] = [grupsOrdre[nuevaPos], grupsOrdre[idx]];
    const nouEquip = grupsOrdre.flatMap(g => eq.filter(r => (r.grupo||'') === g));
    guardarVO({ ...vo, equipo: nouEquip });
  }

  // Secciones
  // El codi de cada secció ha de reflectir sempre la seva posició real (1, 2, 3...) perquè
  // mai es quedi "endarrerit" en afegir/esborrar/reordenar seccions, i perquè mai col·lideixi
  // amb la numeració dinàmica d'Hitos/Contrataciones/Clima (que es calcula a partir de
  // vo.secciones.length a generarActaVO_v2).
  // IMPORTANT: això NO toca mai el `num` dels temes. El número d'un tema és la seva identitat
  // en totes les actes ja emeses (el "4.07" ha de seguir sent el "4.07" per sempre), i
  // reescriure'l en afegir/esborrar/moure una secció va trencar la numeració d'una obra
  // sencera: barrejava els prefixos i deixava números repetits. Per canviar el número d'un
  // tema es fa a mà des del peu "Numeración, orden y sección" del tema.
  function renumerarSecciones(secs) {
    return secs.map((s, i) => ({ ...s, codigo: String(i + 1) }));
  }
  function addSeccion() {
    guardarVO({ ...vo, secciones: renumerarSecciones([...vo.secciones, { id: uid(), codigo: '', titulo: 'NUEVA SECCIÓN', temas: [] }]) });
  }
  function updSeccion(id, campo, val) {
    guardarVO({ ...vo, secciones: vo.secciones.map(s => s.id === id ? { ...s, [campo]: val } : s) });
  }
  function delSeccion(id) { guardarVO({ ...vo, secciones: renumerarSecciones(vo.secciones.filter(s => s.id !== id)) }); setBorrar(null); }
  function moveSeccion(id, dir) {
    const secs = [...vo.secciones];
    const idx = secs.findIndex(s => s.id === id);
    const newIdx = idx + dir;
    if (idx < 0 || newIdx < 0 || newIdx >= secs.length) return;
    [secs[idx], secs[newIdx]] = [secs[newIdx], secs[idx]];
    guardarVO({ ...vo, secciones: renumerarSecciones(secs) });
  }

  // Temas
  // Següent número lliure de la secció. Descarta els sufixos no numèrics: un `num` escrit
  // a mà com "4.07 bis" tornava NaN i feia que tots els temes nous nasquessin com "4.NaN".
  function nextNum(sec) {
    if (!sec) return '';
    const nums = (sec.temas||[]).map(t => parseInt((t.num||'').split('.').pop()||'0', 10)).filter(n => Number.isFinite(n));
    const n = (nums.length ? Math.max(...nums) : 0) + 1;
    return `${sec.codigo}.${String(n).padStart(2,'0')}`;
  }
  function addTema(secId, titulo, texto, extra = {}) {
    if (!titulo.trim()) return;
    const sec = vo.secciones.find(s => s.id === secId);
    if (!sec) return;
    // Data per defecte: la de l'acta que s'està editant (`vo.fechaActa`, dalt de tot) —
    // mai "avui", perquè quan s'edita una acta antiga "avui" no té cap relació amb ella.
    const entrades = (texto || extra.fotos?.length)
      ? [{ id: uid(), texto: (texto||'').trim(), estado: extra.estado || 'P', fecha: extra.fecha || vo.fechaActa, fin: '', resp: extra.resp || [], fotos: extra.fotos || [], nueva: extra.nueva !== undefined ? extra.nueva : true }]
      : [];
    const num = (extra.num||'').trim() || nextNum(sec);
    const tema = { id: uid(), num, titulo: titulo.trim(), resuelto: false, resueltoEnActa: null, entradas: entrades };
    guardarVO({ ...vo, secciones: vo.secciones.map(s => s.id !== secId ? s : { ...s, temas: [...(s.temas||[]), tema] }) });
    // Un tema creat des d'una acta antiga també es propaga endavant (a l'acta viva i a
    // les versions posteriors), col·locat per data entre els temes ja existents a cada destí.
    if (editingVersion) propagarForward(v => insertTemaVO(v, secId, tema));
  }
  function addEntrada(secId, temaId, texto) {
    if (!texto.trim()) return;
    const entrada = { id: uid(), texto: texto.trim(), estado: 'P', fecha: vo.fechaActa, fin: '', resp: '', nueva: true };
    guardarVO({ ...vo, secciones: vo.secciones.map(s => s.id !== secId ? s : { ...s, temas: s.temas.map(t => t.id !== temaId ? t : { ...t, entradas: [...t.entradas, entrada] }) }) });
    // Idem per a un punt de seguiment nou afegit des d'una acta antiga: es propaga
    // endavant col·locat per data entre les entrades existents del mateix tema.
    if (editingVersion) propagarForward(v => insertEntradaVO(v, secId, temaId, entrada));
  }
  function updEntrada(secId, temaId, entId, campo, val) {
    guardarVO({ ...vo, secciones: vo.secciones.map(s => s.id !== secId ? s : { ...s, temas: s.temas.map(t => {
      if (t.id !== temaId) return t;
      const entradas = t.entradas.map(e => e.id !== entId ? e : { ...e, [campo]: val });
      // El tema solo está resuelto cuando TODOS sus comentarios están en R
      const resuelto = entradas.length > 0 && entradas.every(e => e.estado === 'R');
      // Es marca resolt en aquesta mateixa acta: surt com a resolt aquí i s'arxiva (desapareix
      // dels actius) a partir de la següent. NO sumar +1 encara que hi hagi una entrada "nueva"
      // marcada manualment: com que "nueva" ja no es neteja sola en canviar d'acta, sumar-hi 1
      // feia que el tema es quedés un acta de més abans d'arxivar-se.
      const resueltoEnActa = resuelto ? (t.resueltoEnActa || vo.num) : null;
      return { ...t, entradas, resuelto, resueltoEnActa };
    }) }) });
    // Acta viva: una correcció a una entrada d'una acta antiga es manté cap endavant
    // (a l'acta viva i a totes les ja exportades amb número superior), sense tocar
    // el "resuelto" de cap d'elles.
    if (editingVersion) propagarForward(v => patchEntradaVO(v, secId, temaId, entId, campo, val));
  }
  function updTema(secId, temaId, campo, val) {
    guardarVO({ ...vo, secciones: vo.secciones.map(s => s.id !== secId ? s : { ...s, temas: s.temas.map(t => t.id === temaId ? { ...t, [campo]: val } : t) }) });
    if (editingVersion) propagarForward(v => patchTemaVO(v, secId, temaId, campo, val));
  }
  function addFotoEntrada(secId, temaId, entId) {
    pickFiles('image/*', f => {
      const base = voRef.current;
      const actual = base.secciones.find(s => s.id === secId)?.temas.find(t => t.id === temaId)?.entradas.find(e => e.id === entId);
      const fotos = [...(actual?.fotos||[]), f];
      guardarVO({ ...base, secciones: base.secciones.map(s => s.id !== secId ? s : { ...s, temas: s.temas.map(t => t.id !== temaId ? t : { ...t, entradas: t.entradas.map(e => e.id !== entId ? e : { ...e, fotos }) }) }) });
      if (editingVersion) propagarForward(v => patchEntradaVO(v, secId, temaId, entId, 'fotos', fotos));
    }, obra?.id);
  }
  function delFotoEntrada(secId, temaId, entId, fotoId) {
    const actual = vo.secciones.find(s => s.id === secId)?.temas.find(t => t.id === temaId)?.entradas.find(e => e.id === entId);
    const fotos = (actual?.fotos||[]).filter(ft => ft.id !== fotoId);
    guardarVO({ ...vo, secciones: vo.secciones.map(s => s.id !== secId ? s : { ...s, temas: s.temas.map(t => t.id !== temaId ? t : { ...t, entradas: t.entradas.map(e => e.id !== entId ? e : { ...e, fotos }) }) }) });
    if (editingVersion) propagarForward(v => patchEntradaVO(v, secId, temaId, entId, 'fotos', fotos));
  }
  function updFotoEntrada(secId, temaId, entId, fotoNova) {
    const actual = vo.secciones.find(s => s.id === secId)?.temas.find(t => t.id === temaId)?.entradas.find(e => e.id === entId);
    const fotos = (actual?.fotos||[]).map(ft => ft.id === fotoNova.id ? fotoNova : ft);
    guardarVO({ ...vo, secciones: vo.secciones.map(s => s.id !== secId ? s : { ...s, temas: s.temas.map(t => t.id !== temaId ? t : { ...t, entradas: t.entradas.map(e => e.id !== entId ? e : { ...e, fotos }) }) }) });
    if (editingVersion) propagarForward(v => patchEntradaVO(v, secId, temaId, entId, 'fotos', fotos));
  }
  function delEntrada(secId, temaId, entId) {
    guardarVO({ ...vo, secciones: vo.secciones.map(s => s.id !== secId ? s : { ...s, temas: s.temas.map(t => t.id !== temaId ? t : { ...t, entradas: t.entradas.filter(e => e.id !== entId) }) }) });
  }
  function reabrirTema(secId, temaId) {
    guardarVO({ ...vo, secciones: vo.secciones.map(s => s.id !== secId ? s : { ...s, temas: s.temas.map(t => {
      if (t.id !== temaId) return t;
      // Vuelve a pendiente: última entrada pasa a P, se limpia resuelto
      const entradas = t.entradas.map((e, i) => i === t.entradas.length - 1 ? { ...e, estado: 'P', fin: '' } : e);
      return { ...t, entradas, resuelto: false, resueltoEnActa: null };
    }) }) });
  }
  function delTema(secId, temaId) {
    guardarVO({ ...vo, secciones: vo.secciones.map(s => s.id !== secId ? s : { ...s, temas: s.temas.filter(t => t.id !== temaId) }) });
    setBorrar(null);
  }
  function moverTema(secOrigenId, temaId, secDestinoId) {
    if (secOrigenId === secDestinoId) return;
    const secOrigen = vo.secciones.find(s => s.id === secOrigenId);
    const tema = secOrigen?.temas.find(t => t.id === temaId);
    if (!tema) return;
    guardarVO({
      ...vo,
      secciones: vo.secciones.map(s => {
        if (s.id === secOrigenId) return { ...s, temas: s.temas.filter(t => t.id !== temaId) };
        if (s.id === secDestinoId) return { ...s, temas: [...s.temas, tema] };
        return s;
      }),
    });
  }
  function reordenarTema(secId, temaId, direccion) {
    guardarVO({
      ...vo,
      secciones: vo.secciones.map(s => {
        if (s.id !== secId) return s;
        const idx = s.temas.findIndex(t => t.id === temaId);
        const nuevoIdx = idx + direccion;
        if (nuevoIdx < 0 || nuevoIdx >= s.temas.length) return s;
        const temas = [...s.temas];
        [temas[idx], temas[nuevoIdx]] = [temas[nuevoIdx], temas[idx]];
        return { ...s, temas };
      }),
    });
  }

  // Estado de obra
  function updEstado(campo, val) { guardarVO({ ...vo, estadoObra: { ...(vo.estadoObra||{}), [campo]: val } }); }
  function addUbicacio() {
    const nouId = uid();
    const ub = { id: nouId, nom: '', fotos: [] };
    guardarVO({ ...vo, estadoObra: { ...(vo.estadoObra||{}), ubicacions: [...((vo.estadoObra||{}).ubicacions||[]), ub] } });
  }
  function updUbicacio(ubId, camp, val) {
    guardarVO({ ...vo, estadoObra: { ...(vo.estadoObra||{}),
      ubicacions: (vo.estadoObra.ubicacions||[]).map(u => u.id===ubId ? {...u, [camp]: val} : u) } });
  }
  function delUbicacio(ubId) {
    guardarVO({ ...vo, estadoObra: { ...(vo.estadoObra||{}),
      ubicacions: (vo.estadoObra.ubicacions||[]).filter(u => u.id!==ubId) } });
  }
  function addFotoUbicacio(ubId) {
    pickFiles('image/*', f => {
      const base = voRef.current;
      guardarVO({ ...base, estadoObra: { ...(base.estadoObra||{}),
        ubicacions: (base.estadoObra.ubicacions||[]).map(u => u.id===ubId ? {...u, fotos:[...(u.fotos||[]),f]} : u) } });
    }, obra?.id);
  }
  function delFotoUbicacio(ubId, fotoId) {
    guardarVO({ ...vo, estadoObra: { ...(vo.estadoObra||{}),
      ubicacions: (vo.estadoObra.ubicacions||[]).map(u => u.id===ubId ? {...u, fotos:(u.fotos||[]).filter(f=>f.id!==fotoId)} : u) } });
  }
  function updFotoUbicacio(ubId, fotoNova) {
    guardarVO({ ...vo, estadoObra: { ...(vo.estadoObra||{}),
      ubicacions: (vo.estadoObra.ubicacions||[]).map(u => u.id===ubId ? {...u, fotos:(u.fotos||[]).map(f=>f.id===fotoNova.id?fotoNova:f)} : u) } });
  }

  // B — Trabajos en curso
  function addTrabajo() {
    const codigo = `B.${(vo.trabajosEnCurso||[]).length + 1}`;
    guardarVO({ ...vo, trabajosEnCurso: [...(vo.trabajosEnCurso||[]), { id: uid(), codigo, descripcion: '', porcentaje: '' }] });
  }
  function updTrabajo(id, campo, val) {
    guardarVO({ ...vo, trabajosEnCurso: (vo.trabajosEnCurso||[]).map(t => t.id===id ? {...t, [campo]: val} : t) });
  }
  function delTrabajo(id) {
    guardarVO({ ...vo, trabajosEnCurso: (vo.trabajosEnCurso||[]).filter(t => t.id!==id) });
  }

  // 6 — Hitos contractuales
  function addHito(grupo) {
    const item = { id: uid(), descripcion: '', fechaPlanning: '', fechaPrevista: '', fechaReal: '' };
    guardarVO({ ...vo, hitos: { ...(vo.hitos||{esenciales:[],intermedios:[]}), [grupo]: [...((vo.hitos||{})[grupo]||[]), item] } });
  }
  function updHito(grupo, id, campo, val) {
    guardarVO({ ...vo, hitos: { ...vo.hitos, [grupo]: (vo.hitos[grupo]||[]).map(h => h.id===id ? {...h, [campo]: val} : h) } });
  }
  function delHito(grupo, id) {
    guardarVO({ ...vo, hitos: { ...vo.hitos, [grupo]: (vo.hitos[grupo]||[]).filter(h => h.id!==id) } });
  }

  // 7 — Contrataciones
  function addContratacion() {
    guardarVO({ ...vo, contrataciones: [...(vo.contrataciones||[]), { id: uid(), empresa:'', nif:'', actividad:'', contacto:'', telefono:'', correo:'' }] });
  }
  function updContratacion(id, campo, val) {
    guardarVO({ ...vo, contrataciones: (vo.contrataciones||[]).map(c => c.id===id ? {...c, [campo]: val} : c) });
  }
  function delContratacion(id) {
    guardarVO({ ...vo, contrataciones: (vo.contrataciones||[]).filter(c => c.id!==id) });
  }

  // 8 — Clima: es generen sempre 7 dies consecutius a partir d'una única data d'inici
  // (sempre la data de l'acta — vegeu l'useEffect que la sincronitza)
  function generarDiesClima(dataFiStr) {
    if (!dataFiStr) return;
    const existents = vo.clima || [];
    // Ja hi ha exactament aquests 7 dies generats: no cal tornar a escriure
    if (existents.length === 7 && existents[6]?.fecha === dataFiStr) return;
    // Els 7 dies són sempre ELS ANTERIORS a la data triada, acabant en aquesta (inclosa)
    const fi = new Date(dataFiStr + 'T00:00:00');
    const nous = [];
    for (let i = 6; i >= 0; i--) {
      const d = new Date(fi); d.setDate(d.getDate() - i);
      const fecha = fmtDataLocal(d);
      // Si aquell dia ja tenia dades introduïdes (manual o d'una càrrega prèvia), les conservem
      const existent = existents.find(x => x.fecha === fecha);
      nous.push(existent || { id: uid(), fecha, condicion: 'soleado', temp: '', precip: '' });
    }
    guardarVO({ ...vo, clima: nous });
  }
  function updDiaClima(id, campo, val) {
    guardarVO({ ...vo, clima: (vo.clima||[]).map(d => d.id===id ? {...d, [campo]: val} : d) });
  }

  // Codi WMO (Open-Meteo) → condició del nostre model
  // Determina la condició a partir de dades horàries reals de l'horari laboral (8-18h)
  // — mai pot sortir "pluja" si la precipitació sumada és 0, i el núvol/sol es calcula
  // NOMÉS amb les hores de feina (no la nit sencera), que és el que realment es viu a obra.
  function condicioDesDeHores(precipTotal, weathercodesHoraris) {
    if (precipTotal > 0.2) return 'lluvia';
    const nuvolats = weathercodesHoraris.filter(c => c === 2 || c === 3).length;
    return nuvolats > weathercodesHoraris.length / 2 ? 'nublado' : 'soleado';
  }

  // Desa la ubicació triada al mapa — a nivell d'obra (es reutilitza en totes les actes)
  function guardarUbicacioClima(lat, lon) {
    onSave({ ...obra, climaLat: lat, climaLon: lon });
  }

  // Carrega automàtica de 7 dies de clima real (Open-Meteo) — a partir de la ubicació marcada al mapa
  async function carregarSetmanaClima() {
    setClimaError('');
    if (obra.climaLat === undefined || obra.climaLon === undefined) {
      setClimaError('Primer marca la ubicació de l\'obra al mapa.');
      return;
    }
    const climaSetmana = vo.fechaActa || today();
    setClimaCarregant(true);
    try {
      const lat = obra.climaLat, lon = obra.climaLon;

      // La data de l'acta és sempre l'ÚLTIM dia del període — els 7 dies són ella + els 6 anteriors
      const fi = new Date(climaSetmana + 'T00:00:00');
      const inici = new Date(fi); inici.setDate(inici.getDate() - 6);
      const fmt = fmtDataLocal;
      const avui = new Date(new Date().toDateString());
      const diesDesDeInici = Math.floor((avui - inici) / 86400000);

      // L'API d'arxiu (archive) fa servir reanàlisi ERA5, que triga ~5 dies a consolidar-se
      // i per tant és MENYS precisa per a dates recents. Per a qualsevol data dels últims
      // 92 dies (o futures) usem l'API de pronòstic, que dona la dada final/observada real
      // per als dies recents i la predicció per als futurs. Només anem a l'arxiu per a
      // dates més antigues que això.
      const usarArxiu = diesDesDeInici > 92;
      const base = usarArxiu
        ? 'https://archive-api.open-meteo.com/v1/archive'
        : 'https://api.open-meteo.com/v1/forecast';
      // Dades HORÀRIES (no diàries agregades) — permet quedar-nos només amb l'horari
      // laboral (8-18h) i evitar que condicions nocturnes distorsionin el resultat.
      const url = `${base}?latitude=${lat}&longitude=${lon}&hourly=temperature_2m,precipitation,weathercode&timezone=auto&models=best_match&start_date=${fmt(inici)}&end_date=${fmt(fi)}`;
      const wRes = await fetch(url);
      const wData = await wRes.json();
      if (!wData.hourly || !wData.hourly.time?.length) throw new Error('El servei meteorològic no ha retornat dades per aquest període.');

      // Agrupar les 24 hores de cada dia i quedar-nos només amb la franja 8h-18h
      const perDia = {};
      wData.hourly.time.forEach((isoDatetime, i) => {
        const [dataStr, horaStr] = isoDatetime.split('T');
        const hora = parseInt(horaStr.slice(0,2), 10);
        if (hora < 8 || hora > 18) return; // fora d'horari laboral
        if (!perDia[dataStr]) perDia[dataStr] = { temps: [], precips: [], codis: [] };
        perDia[dataStr].temps.push(wData.hourly.temperature_2m[i]);
        perDia[dataStr].precips.push(wData.hourly.precipitation[i] || 0);
        perDia[dataStr].codis.push(wData.hourly.weathercode[i]);
      });

      const nousD = Object.keys(perDia).sort().map(fecha => {
        const { temps, precips, codis } = perDia[fecha];
        const precipTotal = Math.round(precips.reduce((a,b) => a+b, 0) * 10) / 10;
        return {
          id: uid(),
          fecha,
          condicion: condicioDesDeHores(precipTotal, codis),
          temp: Math.round(Math.max(...temps)),
          precip: precipTotal,
        };
      });
      if (!nousD.length) throw new Error('No hi ha dades per a l\'horari laboral d\'aquests dies.');
      guardarVO({ ...vo, clima: nousD });
    } catch (e) {
      setClimaError(e.message || 'Error carregant el clima.');
    }
    setClimaCarregant(false);
  }

  const [showIdioma, setShowIdioma] = useState(false);
  const [showIdiomaPreview, setShowIdiomaPreview] = useState(false);
  const [generandoPreview, setGenerandoPreview] = useState(false);
  const [vistaVO, setVistaVO] = useState('temes');
  const [showQuickAdd, setShowQuickAdd] = useState(false);
  const [seccColapsades, setSeccColapsades] = useState({});
  const [buscarTema, setBuscarTema] = useState('');
  const [editandoFoto, setEditandoFoto] = useState(null); // { foto, onSave }
  // Orden del día — selecció manual de punts de seguiment concrets (no temes sencers) per
  // generar un PDF senzill a banda, pensat per enviar-se abans d'una visita. Selecció
  // efímera (no es desa a l'obra): un Set d'ids d'entrada n'hi ha prou perquè són uid() únics.
  const [modoSeleccionOrden, setModoSeleccionOrden] = useState(false);
  const [puntosOrdenDia, setPuntosOrdenDia] = useState(() => new Set());
  const [generandoOrdenDia, setGenerandoOrdenDia] = useState(false);
  function toggleSeleccionOrden(entId) {
    setPuntosOrdenDia(prev => {
      const next = new Set(prev);
      next.has(entId) ? next.delete(entId) : next.add(entId);
      return next;
    });
  }
  async function generarOrdenDia() {
    const items = [];
    (vo.secciones||[]).forEach(sec => (sec.temas||[]).forEach(t => {
      const marcadas = (t.entradas||[]).filter(en => puntosOrdenDia.has(en.id));
      if (marcadas.length) items.push({ temaNum: t.num, temaTitulo: t.titulo, entradas: marcadas });
    }));
    if (!items.length) return;
    setGenerandoOrdenDia(true);
    try {
      await generarOrdenDelDia(obra, vo, items);
      setModoSeleccionOrden(false);
      setPuntosOrdenDia(new Set());
    } catch (e) {
      alert(e.message || 'Error generando la orden del día.');
    }
    setGenerandoOrdenDia(false);
  }

  // El clima sempre acaba el mateix dia que la data de l'acta — abans calia triar-la
  // dues vegades (a "Data de l'acta" i a "Fins al dia" del clima) i es desincronitzaven.
  // A més, ja no cal prémer cap botó: si hi ha ubicació marcada es carrega el clima REAL
  // (Open-Meteo) automàticament; si encara no n'hi ha, es genera només l'esquelet buit dels
  // 7 dies (com abans) fins que l'usuari marqui la ubicació al mapa.
  // climaCarregaRef evita repetir la mateixa càrrega cada cop que es torna a obrir la
  // pestanya Dades: només es torna a carregar quan canvia la data o la ubicació.
  const climaCarregaRef = useRef('');
  useEffect(() => {
    if (!voLocal || vistaVO !== 'dades') return;
    const dataFi = vo.fechaActa || today();
    const teUbicacio = obra.climaLat !== undefined && obra.climaLon !== undefined;
    const clau = `${dataFi}|${teUbicacio ? obra.climaLat : ''}|${teUbicacio ? obra.climaLon : ''}`;
    if (climaCarregaRef.current === clau) return;
    climaCarregaRef.current = clau;
    if (teUbicacio) carregarSetmanaClima();
    else generarDiesClima(dataFi);
  }, [vo.fechaActa, !!voLocal, vistaVO, obra.climaLat, obra.climaLon]);

  async function exportar(idioma) {
    setShowIdioma(false);
    setGenerando(true);
    try {
      // Sempre format nou PLAAT 2026 (v2)
      if (editingVersion) {
        // Reexportar una versió arxivada: mateix número, marcar-la com a corregida.
        await generarActaVO_v2(obra, vo, idioma);
        if (versionSaveTimer.current) { clearTimeout(versionSaveTimer.current); versionSaveTimer.current = null; versionSaveRef.current = null; }
        const corregidaEn = now();
        window.db.upsertModulo('actas_vo_versions', { id: editingVersion.id, obra_id: obra.id, data: vo, corregida: true, corregida_en: corregidaEn, updated_at: corregidaEn });
        setEditingVersion(ev => ev && { ...ev, corregida: true, corregida_en: corregidaEn });
        setVersiones(list => list ? list.map(r => r.id === editingVersion.id ? { ...r, corregida: true, corregida_en: corregidaEn } : r) : list);
      } else {
        const numExportat = vo.num;
        guardarVO({ ...vo, num: vo.num + 1 });
        await generarActaVO_v2(obra, { ...vo, num: numExportat }, idioma);
        const snapshot = { id: obra.id + '_vo_v' + numExportat, obra_id: obra.id, data: { ...vo, num: numExportat }, corregida: false, corregida_en: null, updated_at: now() };
        window.db.upsertModulo('actas_vo_versions', snapshot);
        setVersiones(list => list ? [snapshot, ...list.filter(r => r.id !== snapshot.id)] : list);
      }
    } catch (e) {
      if (!e.message?.includes('Load failed') && !e.message?.includes('fetch')) {
        alert('Error al exportar: ' + e.message);
      }
    }
    setGenerando(false);
  }

  // Genera el PDF tal com quedaria ara mateix, sense cap efecte persistent:
  // no incrementa `vo.num` ni arxiva cap versió a `actas_vo_versions`. Permet
  // revisar l'acta abans de "comprometre-la" amb el botó Exportar.
  async function previsualizar(idioma) {
    setShowIdiomaPreview(false);
    setGenerandoPreview(true);
    try {
      await generarActaVO_v2(obra, vo, idioma, { preview: true });
    } catch (e) {
      if (!e.message?.includes('Load failed') && !e.message?.includes('fetch')) {
        alert('Error al generar la vista previa: ' + e.message);
      }
    }
    setGenerandoPreview(false);
  }

  // Abans d'exportar en mode normal: si ja existeix una versió arxivada amb aquest número
  // (p.ex. algú ha canviat el Nº d'acta manualment a un ja usat), avisar abans de sobreescriure-la.
  async function iniciarExportacio() {
    if (editingVersion) { setShowIdioma(true); return; }
    const numActual = vo.num;
    try {
      const rows = await window.db.getModulo('actas_vo_versions', obra.id);
      const existent = (rows || []).find(r => r.id === (obra.id + '_vo_v' + numActual));
      if (existent) { setColisioPendent(numActual); return; }
    } catch {}
    setShowIdioma(true);
  }

  // Activos = no resueltos en acta anterior; resueltos = para histórico
  const todosResueltos = vo.secciones.flatMap(s => (s.temas||[]).filter(t => t.resuelto).map(t => ({ ...t, _secId: s.id })));
  const activosPorSec = id => (vo.secciones.find(s => s.id === id)?.temas||[]).filter(t => !(t.resuelto && t.resueltoEnActa && t.resueltoEnActa < vo.num));
  // Estat agregat del tema: Resolt solo si TOTES en R; si hi ha alguna P → Pendent; resta → Informatiu
  const estatAgregatTema = t => {
    const allR = t.entradas.length > 0 && t.entradas.every(e => e.estado === 'R');
    const anyP = t.entradas.some(e => e.estado === 'P');
    return allR ? 'R' : anyP ? 'P' : 'I';
  };

  if (cargandoVO) return (
    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', padding: '60px 20px', flexDirection: 'column', gap: 12 }}>
      <div style={{ width: 28, height: 28, border: '2.5px solid #E0DFD9', borderTopColor: '#1C1C1A', borderRadius: '50%', animation: 'spin .7s linear infinite' }} />
      <div style={{ fontSize: 13, color: '#A5A5A0' }}>Cargando acta...</div>
    </div>
  );

  return (
    <div>
      {/* Capçalera + navegació — sticky NOMÉS a escriptori (sempre a l'abast encara que baixis
          molt avall); en mòbil es treu perquè ocupava massa pantalla en permanència.
          NOMÉS marge negatiu horitzontal (segur); el vertical es treu perquè amb sticky
          desquadrava la reserva d'espai en el flux i solapava el que ve després. */}
      <div style={{
        position: isMobile ? 'static' : 'sticky', top: 0, zIndex: 20,
        marginLeft: isMobile ? -14 : -22,
        marginRight: isMobile ? -14 : -22,
        paddingLeft: isMobile ? 14 : 22,
        paddingRight: isMobile ? 14 : 22,
        paddingBottom: 12,
        background: '#F2F1ED',
      }}>
        {/* Cabecera */}
        <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap', marginBottom: 14 }}>
          <div style={{ flex: 1 }}>
            <div style={{ fontSize: 16, fontWeight: 600, color: '#141412', display: 'flex', alignItems: 'center', gap: 8 }}>
              Acta de Visita de Obra
              {editingVersion && <span style={{ fontSize: 11, fontWeight: 700, color: '#8A6D1F', background: '#FBF0D9', padding: '2px 9px', borderRadius: 20 }}>Archivada</span>}
            </div>
            {editingVersion ? (
              <button onClick={tancarVersion} style={{ background: 'none', border: 'none', padding: 0, cursor: 'pointer', fontSize: 12, color: '#6B6B66', marginTop: 3 }}>
                ← Volver al acta actual en curso
              </button>
            ) : (
              <div style={{ fontSize: 12, color: '#9B9B97', display: 'flex', alignItems: 'center', gap: 6, marginTop: 3 }}>
                Nº de acta:
                <input type="number" min="1" value={vo.num} onChange={e => guardarVO({ ...vo, num: Math.max(1, parseInt(e.target.value || '1', 10)) })}
                  style={{ width: 60, padding: '3px 7px', fontSize: 12, fontWeight: 600, textAlign: 'center' }} />
              </div>
            )}
          </div>
          {!editingVersion && <Btn onClick={abrirVersions}>Actas exportadas</Btn>}
          {!editingVersion && <Btn onClick={() => setShowHistorico(true)}>Resueltos ({todosResueltos.length})</Btn>}
          <Btn disabled={generandoPreview} onClick={() => setShowIdiomaPreview(true)}>
            {generandoPreview ? 'Generando...' : 'Vista previa'}
          </Btn>
          <Btn primary disabled={generando} onClick={iniciarExportacio}>
            {generando ? 'Generando...' : editingVersion ? `↓ Reexportar Acta Nº ${String(vo.num).padStart(2,'0')} (corregida)` : `↓ Exportar Acta Nº ${String(vo.num).padStart(2,'0')}`}
          </Btn>
        </div>

        {showIdiomaPreview && (
          <Modal title="Idioma de la vista previa" onClose={() => setShowIdiomaPreview(false)} footer={<Btn onClick={() => setShowIdiomaPreview(false)}>Cancelar</Btn>}>
            <p style={{ fontSize: 13, color: '#6B6B66', marginBottom: 16 }}>
              Elige el idioma para previsualizar el Acta Nº {String(vo.num).padStart(2,'0')} tal como está ahora. No se exporta ni se archiva nada.
            </p>
            <div style={{ display: 'flex', gap: 10 }}>
              <Btn full onClick={() => previsualizar('ca')}>Catalán</Btn>
              <Btn primary full onClick={() => previsualizar('es')}>Castellano</Btn>
            </div>
          </Modal>
        )}

        {showIdioma && (
          <Modal title="Idioma del acta" onClose={() => setShowIdioma(false)} footer={<Btn onClick={() => setShowIdioma(false)}>Cancelar</Btn>}>
            <p style={{ fontSize: 13, color: '#6B6B66', marginBottom: 16 }}>Elige el idioma para exportar el Acta Nº {String(vo.num).padStart(2,'0')}.</p>
            <div style={{ display: 'flex', gap: 10 }}>
              <Btn full onClick={() => exportar('ca')}>Catalán</Btn>
              <Btn primary full onClick={() => exportar('es')}>Castellano</Btn>
            </div>
          </Modal>
        )}

        {colisioPendent !== null && createPortal(
          <div style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.25)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 99999, backdropFilter: 'blur(3px)' }}
            onClick={e => { if (e.target === e.currentTarget) setColisioPendent(null); }}>
            <div className="modal-in fade" style={{ background: '#fff', borderRadius: 14, width: 360, maxWidth: '92vw', padding: 20, border: '1px solid #E0DFD9', boxShadow: '0 16px 48px rgba(0,0,0,.15)' }}>
              <div style={{ fontSize: 14, fontWeight: 600, color: '#141412', marginBottom: 8 }}>Ya existe un Acta Nº {String(colisioPendent).padStart(2,'0')} exportada</div>
              <div style={{ fontSize: 13, color: '#52524E', lineHeight: 1.55, marginBottom: 18 }}>
                Si quieres corregirla, hazlo desde "Actas exportadas" → Acta {String(colisioPendent).padStart(2,'0')} → Editar. ¿Quieres exportarla igualmente como nueva versión y sobrescribir el contenido archivado anterior?
              </div>
              <div style={{ display: 'flex', gap: 8 }}>
                <Btn full onClick={() => setColisioPendent(null)}>Cancelar</Btn>
                <Btn full primary onClick={() => { setColisioPendent(null); setShowIdioma(true); }}>Sobrescribir</Btn>
              </div>
            </div>
          </div>,
          document.body
        )}

        {showVersions && (
          <Modal title="Actas exportadas" onClose={() => setShowVersions(false)}>
            {cargandoVersiones ? <div style={{ fontSize: 13, color: '#A5A5A0' }}>Cargando...</div>
              : !versiones?.length ? <div style={{ fontSize: 13, color: '#A5A5A0' }}>Todavía no se ha exportado ninguna acta desde que existe esta funcionalidad.</div>
              : versiones.slice().sort((a, b) => (b.data?.num || 0) - (a.data?.num || 0)).map(r => (
                <div key={r.id} style={{ padding: '10px 0', borderBottom: '1px solid #F2F1ED', display: 'flex', alignItems: 'center', gap: 10 }}>
                  <span style={{ fontSize: 13, fontWeight: 700, color: '#18180F', width: 46, flexShrink: 0 }}>Nº {String(r.data?.num || '—').padStart(2, '0')}</span>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontSize: 12, color: '#6B6B66' }}>{r.data?.fechaActa ? new Date(r.data.fechaActa).toLocaleDateString('es-ES') : ''}</div>
                    {r.corregida && <span style={{ fontSize: 10, fontWeight: 700, color: '#8A6D1F', background: '#FBF0D9', padding: '1px 8px', borderRadius: 20 }}>Corregida{r.corregida_en ? ' · ' + new Date(r.corregida_en).toLocaleDateString('es-ES') : ''}</span>}
                  </div>
                  <Btn sm onClick={() => abrirVersion(r)}>Editar</Btn>
                </div>
              ))}
            {!!versiones?.length && (
              <div style={{ marginTop: 14 }}>
                <Btn full onClick={() => { setShowVersions(false); setRestaurarNum({ versionId: versiones.slice().sort((a, b) => (b.data?.num || 0) - (a.data?.num || 0))[0].id }); }}>
                  Restaurar numeración de temas…
                </Btn>
              </div>
            )}
          </Modal>
        )}

        {/* Recuperació de la numeració: torna a cada tema el número amb què va sortir en una
            acta ja exportada. Mai esborra temes — només reescriu el camp `num`. */}
        {restaurarNum && (() => {
          const files = (versiones || []).slice().sort((a, b) => (b.data?.num || 0) - (a.data?.num || 0));
          const row = files.find(r => r.id === restaurarNum.versionId) || files[0];
          if (!row) return null;
          const voVersio = migrateVO(row.data);
          const plan = planRestaurarNums(vo, voVersio);
          const numActa = String(row.data?.num || '—').padStart(2, '0');
          const repetitsVersio = numsRepetitsVO(voVersio);
          const ETIQ = { recuperat: 'recuperado', duplicat: 'repetido en esa acta', reasignat: 'añadido después' };
          return (
            <Modal wide title="Restaurar numeración de temas" onClose={() => setRestaurarNum(null)} footer={
              <>
                <Btn onClick={() => setRestaurarNum(null)}>Cancelar</Btn>
                <Btn primary disabled={!plan.canvis.length} onClick={() => { guardarVO(plan.vo); setRestaurarNum(null); }}>
                  {plan.canvis.length ? `Aplicar a ${plan.canvis.length} tema${plan.canvis.length !== 1 ? 's' : ''}` : 'Nada que cambiar'}
                </Btn>
              </>
            }>
              <Field label="Acta exportada de referencia">
                <select value={row.id} onChange={e => setRestaurarNum({ versionId: e.target.value })}>
                  {files.map(r => (
                    <option key={r.id} value={r.id}>
                      Acta Nº {String(r.data?.num || '—').padStart(2, '0')}{r.data?.fechaActa ? ' · ' + new Date(r.data.fechaActa).toLocaleDateString('es-ES') : ''}
                    </option>
                  ))}
                </select>
              </Field>
              <p style={{ fontSize: 12.5, color: '#6B6B66', lineHeight: 1.55, marginBottom: 14 }}>
                Devuelve a cada tema el número con el que salió en el PDF de esa acta. No se borra ni se pierde ningún tema:
                los añadidos después conservan su número y solo reciben el primero libre de su sección si choca con uno recuperado.
              </p>
              {repetitsVersio.length > 0 && (
                <div style={{ fontSize: 12, color: '#7C4A00', background: '#FEF3DB', borderRadius: 8, padding: '9px 11px', marginBottom: 14, lineHeight: 1.5 }}>
                  Cuidado: el Acta Nº {numActa} ya tiene números repetidos ({repetitsVersio.slice(0, 6).join(', ')}{repetitsVersio.length > 6 ? '…' : ''}).
                  Elige un acta anterior, de antes de que se rompiera la numeración.
                </div>
              )}
              {!plan.canvis.length ? (
                <div style={{ fontSize: 13, color: '#A5A5A0' }}>La numeración actual ya coincide con la del Acta Nº {numActa}.</div>
              ) : (
                <div style={{ maxHeight: 320, overflowY: 'auto', border: '1px solid #EDECE7', borderRadius: 8 }}>
                  {plan.canvis.map((c, i) => (
                    <div key={i} style={{ display: 'flex', alignItems: 'center', gap: 9, padding: '8px 11px', borderBottom: i === plan.canvis.length - 1 ? 'none' : '1px solid #F2F1ED' }}>
                      <span style={{ ...NUM, fontSize: 11.5, fontWeight: 700, color: '#BFBEB9', flexShrink: 0, minWidth: 34 }}>{c.de}</span>
                      <span style={{ fontSize: 11, color: '#C4C3BE', flexShrink: 0 }}>→</span>
                      <span style={{ ...NUM, fontSize: 11.5, fontWeight: 700, color: '#18180F', flexShrink: 0, minWidth: 34 }}>{c.a}</span>
                      <span style={{ flex: 1, minWidth: 0, fontSize: 12.5, color: '#141412', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{c.titulo || '(sin título)'}</span>
                      <span style={{ fontSize: 10, fontWeight: 700, color: '#8A8A85', flexShrink: 0, whiteSpace: 'nowrap' }}>{ETIQ[c.estat] || ''}</span>
                    </div>
                  ))}
                </div>
              )}
            </Modal>
          );
        })()}

        {/* Navegació interna — separa el que es toca constantment (Temes) de la configuració ocasional */}
        <div style={{ display: 'flex', gap: 3, marginBottom: 10, background: '#F0EFEA', borderRadius: 10, padding: 3 }}>
          {[
            { id: 'temes', label: 'Temas' },
            { id: 'equip', label: 'Equipo' },
            { id: 'dades', label: 'Datos' },
          ].map(v => (
            <button key={v.id} onClick={() => setVistaVO(v.id)}
              style={{
                flex: 1, padding: '7px 10px', borderRadius: 8, border: 'none', cursor: 'pointer',
                fontSize: 12.5, fontWeight: vistaVO === v.id ? 600 : 500,
                background: vistaVO === v.id ? '#fff' : 'transparent',
                color: vistaVO === v.id ? '#141412' : '#8A8A85',
                boxShadow: vistaVO === v.id ? '0 1px 3px rgba(0,0,0,.08)' : 'none',
                transition: 'all .15s',
              }}>
              {v.label}
            </button>
          ))}
        </div>
      </div>

      {/* Data + Fase + lugar — a mòbil, una sota l'altra (en 2 columnes es trepitjaven) */}
      <div style={{ display: 'grid', gridTemplateColumns: isMobile ? '1fr' : '1fr 1fr 1fr', gap: 10, marginBottom: 14 }}>
        <Field label="Fecha del acta"><input type="date" value={vo.fechaActa||today()} onChange={e => guardarVO({...vo, fechaActa: e.target.value})} /></Field>
        <Field label="Fase"><input value={vo.fase||''} onChange={e => guardarVO({...vo, fase: e.target.value})} placeholder="Estructura, acabados..." /></Field>
        <Field label="Lugar"><input value={vo.lloc||''} onChange={e => guardarVO({...vo, lloc: e.target.value})} placeholder="Obra / oficina" /></Field>
      </div>

      {vistaVO === 'equip' && (
      <>
      {/* Equipo técnico */}
      <div style={{ border: '1px solid #E8E7E1', borderRadius: 10, marginBottom: 14, overflow: 'hidden' }}>
        <button onClick={() => setShowEquipo(v => !v)} style={{ width: '100%', display: 'flex', alignItems: 'center', gap: 8, padding: '11px 14px', background: '#FAFAF8', border: 'none', cursor: 'pointer', fontSize: 13, fontWeight: 500, color: '#141412' }}>
          <Icon name="chevronRight" size={11} style={{ color: '#A5A5A0', transition: 'transform .2s', transform: showEquipo ? 'rotate(90deg)' : 'none' }} />
          Equipo técnico y datos de contacto
        </button>
        {showEquipo && (
          <div className="fade" style={{ padding: '10px 14px' }}>
            {/* Cabecera — mismo grid que filas de datos para alineado perfecto */}
            {!isMobile && (
              <div style={{ display: 'grid', gridTemplateColumns: '2fr 1.4fr 1.6fr 1.8fr 1.3fr 50px 22px', gap: 4, padding: '2px 0 6px' }}>
                {['Rol','Empresa','Nombre','Email','Teléfono','Asistido',''].map((h,i) => (
                  <div key={i} style={{ fontSize: 10, color: '#A5A5A0', fontWeight: 600, textTransform: 'uppercase', letterSpacing: '0.05em', paddingLeft: 4 }}>{h}</div>
                ))}
              </div>
            )}
            {(() => {
              const equip = vo.equipo || [];
              // Agrupar per rol.grupo mantenint l'ordre de la llista
              const grups = [];
              const grupVist = new Set();
              equip.forEach(r => {
                const g = r.grupo || '';
                if (!grupVist.has(g)) { grupVist.add(g); grups.push(g); }
              });

              const RolRow = (rol) => (
                <div key={rol.id} style={{ marginBottom: 6, border: '1px solid #F2F1ED', borderRadius: 8, overflow: 'hidden' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 6, padding: '5px 8px', background: '#F5F4F0', borderBottom: '1px solid #ECEAE4' }}>
                    <input value={rol.nombre} onChange={e => updRol(rol.id, 'nombre', e.target.value)}
                      style={{ flex: 1, fontSize: 11, fontWeight: 600, background: 'transparent', border: 'none', padding: 0, boxShadow: 'none', color: '#141412' }} />
                    <button onClick={() => moveRol(rol.id, -1)} title="Mover arriba" style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#A5A5A0', fontSize: 13, lineHeight: 1, padding: '0 2px' }}>↑</button>
                    <button onClick={() => moveRol(rol.id, 1)} title="Mover abajo" style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#A5A5A0', fontSize: 13, lineHeight: 1, padding: '0 2px' }}>↓</button>
                    <button onClick={() => setConfirmacion({ titulo: 'Eliminar rol', texto: `Vas a eliminar el rol "${rol.nombre}" y todas sus personas.`, onSi: () => { delRol(rol.id); setConfirmacion(null); } })}
                      style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 15, lineHeight: 1 }}>×</button>
                  </div>
                  {(rol.personas||[]).map(p => (
                    <div key={p.id} style={{ display: isMobile ? 'flex' : 'grid', gridTemplateColumns: isMobile ? undefined : '2fr 1.4fr 1.6fr 1.8fr 1.3fr 50px 22px', flexDirection: isMobile ? 'column' : undefined, gap: 4, padding: '5px 8px', borderBottom: '1px solid #F9F8F5', alignItems: 'center' }}>
                      {isMobile && <div style={{ fontSize: 10, color: '#A5A5A0', marginBottom: 3 }}>Empresa / Nombre / Email / Tel</div>}
                      {!isMobile && <div />}
                      <input placeholder="Empresa" value={p.empresa||''} onChange={e => updPersona(rol.id, p.id, 'empresa', e.target.value)} style={{ fontSize: 12 }} />
                      <input placeholder="Nombre" value={p.nombre||''} onChange={e => updPersona(rol.id, p.id, 'nombre', e.target.value)} style={{ fontSize: 12 }} />
                      <input placeholder="Email" value={p.email||''} onChange={e => updPersona(rol.id, p.id, 'email', e.target.value)} style={{ fontSize: 12 }} />
                      <input placeholder="Teléfono" value={p.tel||''} onChange={e => updPersona(rol.id, p.id, 'tel', e.target.value)} style={{ fontSize: 12 }} />
                      <label style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 4, cursor: 'pointer', fontSize: 12, color: '#52524E' }}>
                        <input type="checkbox" checked={!!p.asistio} onChange={e => updPersona(rol.id, p.id, 'asistio', e.target.checked)} style={{ width: 14, height: 14 }} />
                        {isMobile ? 'Asistido' : ''}
                      </label>
                      <button onClick={() => setConfirmacion({ titulo: 'Eliminar persona', texto: `Vas a eliminar a "${p.nombre||'esta persona'}".`, onSi: () => { delPersona(rol.id, p.id); setConfirmacion(null); } })}
                        style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 15, lineHeight: 1, textAlign: 'center' }}>×</button>
                    </div>
                  ))}
                  <button onClick={() => addPersona(rol.id)} style={{ width: '100%', padding: '5px', background: 'none', border: 'none', cursor: 'pointer', fontSize: 11, color: '#9B9B97', borderTop: '1px dashed #E8E7E1' }}>+ Añadir persona</button>
                </div>
              );

              return <>
                {grups.map((g, gi) => {
                  const rols = equip.filter(r => (r.grupo||'') === g);
                  return (
                    <div key={gi} style={{ marginBottom: 8 }}>
                      {/* Capçalera de grup — editable */}
                      <div style={{ display: 'flex', alignItems: 'center', gap: 6, background: '#F0EFEA', borderRadius: 6, padding: '4px 8px', marginBottom: 4 }}>
                        <input
                          value={g}
                          onChange={e => {
                            const nouGrup = e.target.value;
                            guardarVO({ ...vo, equipo: vo.equipo.map(r => (r.grupo||'') === g ? { ...r, grupo: nouGrup } : r) });
                          }}
                          style={{ flex: 1, fontSize: 10, fontWeight: 700, color: '#6B6B66', textTransform: 'uppercase', letterSpacing: '0.08em', background: 'transparent', border: 'none', padding: 0, boxShadow: 'none' }}
                          placeholder="Nombre del grupo"
                        />
                        <button onClick={() => moveGrupo(g, -1)} disabled={gi === 0} title="Mover grupo arriba"
                          style={{ background: 'none', border: 'none', cursor: gi === 0 ? 'default' : 'pointer', color: gi === 0 ? '#D4D3CE' : '#A5A5A0', fontSize: 13, lineHeight: 1, padding: '0 2px' }}>↑</button>
                        <button onClick={() => moveGrupo(g, 1)} disabled={gi === grups.length - 1} title="Mover grupo abajo"
                          style={{ background: 'none', border: 'none', cursor: gi === grups.length - 1 ? 'default' : 'pointer', color: gi === grups.length - 1 ? '#D4D3CE' : '#A5A5A0', fontSize: 13, lineHeight: 1, padding: '0 2px' }}>↓</button>
                        <button
                          onClick={() => {
                            // Afegir un nou rol buit al MATEIX grup
                            guardarVO({ ...vo, equipo: [...vo.equipo, { id: uid(), nombre: 'NUEVO ROL', grupo: g, personas: [{ id: uid(), empresa: '', nombre: '', email: '', tel: '', asistio: false }] }] });
                          }}
                          title="Añadir rol a este grupo"
                          style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#A5A5A0', fontSize: 13, lineHeight: 1 }}>+</button>
                      </div>
                      {rols.map(RolRow)}
                    </div>
                  );
                })}
              </>;
            })()}
            <button onClick={addRol} title="Crea un grupo nuevo con un primer rol; luego puedes nombrarlo" style={{ width: '100%', padding: '7px', borderRadius: 8, border: '1.5px dashed #E0DFD9', background: 'transparent', cursor: 'pointer', fontSize: 12, color: '#9B9B97', marginTop: 4 }}>+ Añadir grupo</button>
          </div>
        )}
      </div>

      {/* Quins rols signen aquesta obra — surten directament de l'equip tècnic d'aquí a dalt
          (cada obra es personalitza sola). "Promotor" és l'únic cas especial: no és un rol de
          l'equip, ve directament de les dades de la pròpia obra (propiedad/cliente). */}
      <div style={{ border: '1px solid #E8E7E1', borderRadius: 10, padding: '12px 14px', marginBottom: 14 }}>
        <div style={{ fontSize: 13, fontWeight: 600, color: '#141412', marginBottom: 3 }}>Firmas del acta</div>
        <div style={{ fontSize: 11.5, color: '#9B9B97', marginBottom: 10 }}>Elige qué roles del equipo deben firmar esta obra, y si lo hacen como firmantes o solo "como informados" (cuadro separado al final, con la nota correspondiente).</div>
        <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
          {[{ id: 'promotor', nombre: 'PROMOTOR' }, ...(vo.equipo || [])].map(r => {
            const firma = (vo.firmasSeleccionadas||[]).includes(r.id);
            const informado = (vo.firmasInformadas||[]).includes(r.id);
            const setEstat = estat => {
              const curFirma = vo.firmasSeleccionadas || [];
              const curInf = vo.firmasInformadas || [];
              guardarVO({
                ...vo,
                firmasSeleccionadas: estat === 'firma' ? [...curFirma.filter(x => x !== r.id), r.id] : curFirma.filter(x => x !== r.id),
                firmasInformadas: estat === 'informado' ? [...curInf.filter(x => x !== r.id), r.id] : curInf.filter(x => x !== r.id),
              });
            };
            return (
              <div key={r.id} style={{ display: 'flex', alignItems: 'center', gap: 7, padding: '5px 8px', borderRadius: 7, background: (firma || informado) ? '#F5F4F0' : 'transparent' }}>
                <span style={{ fontSize: 12, color: '#141412', flex: 1, minWidth: 0 }}>{r.nombre}</span>
                <button type="button" onClick={() => setEstat(firma ? null : 'firma')}
                  style={{ fontSize: 11, padding: '4px 9px', borderRadius: 6, cursor: 'pointer', border: firma ? '1px solid #141412' : '1px solid #E0DFD9', background: firma ? '#141412' : 'transparent', color: firma ? '#fff' : '#6B6B66', fontWeight: firma ? 600 : 400, flexShrink: 0 }}>
                  Firma
                </button>
                <button type="button" onClick={() => setEstat(informado ? null : 'informado')}
                  style={{ fontSize: 11, padding: '4px 9px', borderRadius: 6, cursor: 'pointer', border: informado ? '1px solid #7C4A00' : '1px solid #E0DFD9', background: informado ? '#FEF3DB' : 'transparent', color: informado ? '#7C4A00' : '#6B6B66', fontWeight: informado ? 600 : 400, flexShrink: 0 }}>
                  Informado
                </button>
              </div>
            );
          })}
        </div>
      </div>
      </>
      )}

      {vistaVO === 'temes' && (
      <>
      {/* Resum ràpid — quants temes pendents hi ha, d'un cop d'ull */}
      {(() => {
        const totalPend = (vo.secciones||[]).reduce((acc, sec) =>
          acc + (sec.temas||[]).filter(t => {
            const ult = t.entradas?.[t.entradas.length-1];
            return ult && ult.estado === 'P';
          }).length, 0);
        if (totalPend === 0) return null;
        return (
          <div style={{ display: 'flex', alignItems: 'center', gap: 7, marginBottom: 12, padding: '8px 12px', background: '#FEF3DB', borderRadius: 9, fontSize: 12.5, color: '#7C4A00' }}>
            <span style={{ width: 6, height: 6, borderRadius: '50%', background: '#D48A0C', flexShrink: 0 }} />
            <strong>{totalPend}</strong> tema{totalPend !== 1 ? 's' : ''} pendiente{totalPend !== 1 ? 's' : ''} de resolver
          </div>
        );
      })()}

      {/* Sección 0 — Estado de la obra */}
      <div style={{ border: '1px solid #E8E7E1', borderRadius: 10, marginBottom: 14, padding: '12px 14px' }}>
        <div style={{ fontSize: 12, fontWeight: 700, color: '#141412', letterSpacing: '0.02em', marginBottom: 8 }}>
          <span style={{ color: '#52524E', marginRight: 10 }}>0</span>ESTADO DE LA OBRA
        </div>
        <TA placeholder="Describe brevemente el estado general de la obra en esta visita..." value={vo.estadoObra?.descripcion||''} onChange={e => updEstado('descripcion', e.target.value)} style={{ minHeight: 64, marginBottom: 10 }} />
        {/* Ubicacions amb fotos */}
        {(vo.estadoObra?.ubicacions||[]).map(ub => (
          <div key={ub.id} style={{ marginBottom: 10, background: '#F9F8F5', borderRadius: 8, padding: '8px 10px' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 6, marginBottom: 6 }}>
              <input
                value={ub.nom||''}
                onChange={e => updUbicacio(ub.id, 'nom', e.target.value)}
                placeholder="Nombre de la ubicación (p.ej. Fachada Sur, Cubierta, PB...)..."
                style={{ flex: 1, fontSize: 12, fontWeight: 500 }}
              />
              <button onClick={() => setConfirmacion({ titulo: 'Eliminar ubicación', texto: `Vas a eliminar la ubicación "${ub.nom||'sin nombre'}" y todas sus fotos.`, onSi: () => { delUbicacio(ub.id); setConfirmacion(null); } })} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 16, lineHeight: 1 }}>×</button>
            </div>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
              {(ub.fotos||[]).map(f => (
                <div key={f.id} style={{ position: 'relative', width: isMobile ? 72 : 100, height: isMobile ? 54 : 72 }}>
                  <img src={fotoSrc(f)} alt="" onClick={() => setEditandoFoto({ foto: f, onSave: fn => updFotoUbicacio(ub.id, fn) })}
                    style={{ width: '100%', height: '100%', objectFit: 'cover', borderRadius: 6, display: 'block', cursor: 'pointer' }} />
                  <button onClick={() => setConfirmacion({ titulo: 'Eliminar foto', texto: 'Vas a eliminar esta foto de la ubicación.', onSi: () => { delFotoUbicacio(ub.id, f.id); setConfirmacion(null); } })} style={{ position: 'absolute', top: 2, right: 2, background: 'rgba(0,0,0,0.55)', color: '#fff', border: 'none', borderRadius: '50%', width: 16, height: 16, cursor: 'pointer', fontSize: 10, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>×</button>
                </div>
              ))}
              <button onClick={() => addFotoUbicacio(ub.id)} style={{ width: isMobile ? 72 : 100, height: isMobile ? 54 : 72, borderRadius: 6, border: '1.5px dashed #E0DFD9', background: '#fff', cursor: 'pointer', fontSize: 20, color: '#D0D0CB', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>+</button>
            </div>
          </div>
        ))}
        <button onClick={addUbicacio} style={{ width: '100%', padding: '7px', borderRadius: 8, border: '1.5px dashed #E0DFD9', background: 'transparent', cursor: 'pointer', fontSize: 12, color: '#6B6B66', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 5, marginTop: 4 }}>+ Añadir ubicación</button>
      </div>
      </>
      )}

      {vistaVO === 'dades' && (
      <>
      {/* Numeració dinàmica dels apartats fixos (Hitos/Contrataciones/Clima) — igual que a
          generarActaVO_v2 (numBaseFinal), perquè mai coincideixin amb els números de secció
          de temes ni es quedin endarrerits si s'afegeixen o s'esborren seccions. */}
      {(() => { const numBaseFinalUI = (vo.secciones||[]).length; return <>
      {/* ── B. TREBALLS EN CURS ──────────────────────────────────────────── */}
      <div style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 8 }}>
          <span style={{ fontSize: 11, fontWeight: 700, color: '#8A8A85' }}>B</span>
          <span style={{ fontSize: 13, fontWeight: 600, color: '#141412' }}>Trabajos en curso</span>
        </div>
        {(vo.trabajosEnCurso||[]).map((tr, i) => (
          <div key={tr.id} style={{ display: 'flex', gap: 8, alignItems: 'center', marginBottom: 6 }}>
            <input value={tr.codigo ?? `B.${i + 1}`} onChange={e => updTrabajo(tr.id, 'codigo', e.target.value)}
              title="Número/etiqueta editable del todo — no se recalcula solo por orden" maxLength={10}
              style={{ ...NUM, width: 46, flexShrink: 0, fontSize: 10.5, fontWeight: 700, color: '#6B6B66', padding: '2px 4px', textAlign: 'center' }} />
            <input value={tr.descripcion||''} onChange={e => updTrabajo(tr.id, 'descripcion', e.target.value)}
              placeholder="Descripción del trabajo..." style={{ flex: 1, fontSize: 12.5 }} />
            <input value={tr.porcentaje||''} onChange={e => updTrabajo(tr.id, 'porcentaje', e.target.value.replace(/[^0-9]/g,''))}
              placeholder="%" style={{ width: 52, fontSize: 12.5, textAlign: 'center', flexShrink: 0 }} />
            <button onClick={() => setConfirmacion({ titulo: 'Eliminar trabajo', texto: `Vas a eliminar "${tr.descripcion||'este trabajo en curso'}".`, onSi: () => { delTrabajo(tr.id); setConfirmacion(null); } })} style={{ background:'none', border:'none', cursor:'pointer', color:'#D4D3CE', fontSize:15, lineHeight:1, flexShrink:0 }}>×</button>
          </div>
        ))}
        <button onClick={addTrabajo}
          style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 6, width: '100%', padding: '7px', borderRadius: 8, border: '1.5px dashed #E0DFD9', background: 'transparent', cursor: 'pointer', fontSize: 12, color: '#8A8A85' }}>
          <span style={{ fontSize: 14, lineHeight: 1, color: '#C5C4BE' }}>+</span> Añadir trabajo en curso
        </button>
      </div>

      {/* ── 6. SEGUIMENT FITES CONTRACTUALS ─────────────────────────────── */}
      <div style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 8 }}>
          <span style={{ fontSize: 11, fontWeight: 700, color: '#8A8A85' }}>{numBaseFinalUI + 1}</span>
          <span style={{ fontSize: 13, fontWeight: 600, color: '#141412' }}>Seguimiento hitos contractuales</span>
        </div>
        {[['esenciales','Plazos esenciales'],['intermedios','Plazos intermedios']].map(([grupo, label]) => (
          <div key={grupo} style={{ marginBottom: 10 }}>
            <div style={{ fontSize: 10.5, fontWeight: 700, color: '#9B9B97', textTransform: 'uppercase', letterSpacing: '.04em', marginBottom: 5 }}>{label}</div>
            {((vo.hitos||{})[grupo]||[]).length > 0 && (
              <div style={{ display: 'flex', gap: 6, marginBottom: 4, flexWrap: isMobile ? 'wrap' : 'nowrap' }}>
                {isMobile && <span style={{ width: '100%' }} />}
                <span style={{ flex: isMobile ? '0 0 0' : 1, minWidth: isMobile ? 0 : 120 }} />
                <span style={{ width: isMobile?'31%':110, fontSize: 9, fontWeight: 700, color: '#BFBEB9', textAlign: 'center', flexShrink: 0, textTransform: 'uppercase', letterSpacing: '.02em' }}>Planning contractual</span>
                <span style={{ width: isMobile?'31%':110, fontSize: 9, fontWeight: 700, color: '#BFBEB9', textAlign: 'center', flexShrink: 0, textTransform: 'uppercase', letterSpacing: '.02em' }}>Fecha prevista</span>
                <span style={{ width: isMobile?'31%':110, fontSize: 9, fontWeight: 700, color: '#BFBEB9', textAlign: 'center', flexShrink: 0, textTransform: 'uppercase', letterSpacing: '.02em' }}>Fecha real</span>
                <span style={{ width: 15, flexShrink: 0 }} />
              </div>
            )}
            {((vo.hitos||{})[grupo]||[]).map((h, i) => (
              <div key={h.id} style={{ display: 'flex', gap: 6, alignItems: 'center', marginBottom: 5, flexWrap: isMobile ? 'wrap' : 'nowrap' }}>
                <input value={h.descripcion||''} onChange={e => updHito(grupo, h.id, 'descripcion', e.target.value)}
                  placeholder="Descripción del hito..." style={{ flex: 1, minWidth: isMobile?'100%':120, fontSize: 12.5 }} />
                <input type="date" value={h.fechaPlanning||''} onChange={e => updHito(grupo, h.id, 'fechaPlanning', e.target.value)}
                  title="Planning contractual" style={{ width: isMobile?'31%':110, fontSize: 11.5, flexShrink: 0 }} />
                <input type="date" value={h.fechaPrevista||''} onChange={e => updHito(grupo, h.id, 'fechaPrevista', e.target.value)}
                  title="Fecha prevista" style={{ width: isMobile?'31%':110, fontSize: 11.5, flexShrink: 0 }} />
                <input type="date" value={h.fechaReal||''} onChange={e => updHito(grupo, h.id, 'fechaReal', e.target.value)}
                  title="Fecha real" style={{ width: isMobile?'31%':110, fontSize: 11.5, flexShrink: 0 }} />
                <button onClick={() => setConfirmacion({ titulo: 'Eliminar hito', texto: `Vas a eliminar "${h.descripcion||'este hito'}".`, onSi: () => { delHito(grupo, h.id); setConfirmacion(null); } })} style={{ background:'none', border:'none', cursor:'pointer', color:'#D4D3CE', fontSize:15, lineHeight:1, flexShrink:0 }}>×</button>
              </div>
            ))}
            <button onClick={() => addHito(grupo)}
              style={{ display: 'flex', alignItems: 'center', gap: 5, padding: '5px 9px', borderRadius: 7, border: '1.5px dashed #E5E4DF', background: 'transparent', cursor: 'pointer', fontSize: 11.5, color: '#9B9B97' }}>
              <span style={{ fontSize: 13, lineHeight: 1, color: '#C5C4BE' }}>+</span> Añadir hito
            </button>
          </div>
        ))}
      </div>

      {/* ── 7. SEGUIMENT CONTRACTACIONS ──────────────────────────────────── */}
      <div style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 8 }}>
          <span style={{ fontSize: 11, fontWeight: 700, color: '#8A8A85' }}>{numBaseFinalUI + 2}</span>
          <span style={{ fontSize: 13, fontWeight: 600, color: '#141412' }}>Seguimiento contrataciones</span>
        </div>
        {(vo.contrataciones||[]).map((c, i) => (
          <div key={c.id} style={{ background: '#FAFAF8', borderRadius: 9, padding: 9, marginBottom: 6 }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 6, marginBottom: 6 }}>
              <span style={{ ...NUM, fontSize: 10.5, fontWeight: 700, color: '#BFBEB9', flexShrink: 0 }}>{numBaseFinalUI + 2}.{String(i+1).padStart(2,'0')}</span>
              <input value={c.empresa||''} onChange={e => updContratacion(c.id, 'empresa', e.target.value)}
                placeholder="Empresa" style={{ flex: 1, fontSize: 12.5, fontWeight: 600 }} />
              <button onClick={() => setConfirmacion({ titulo: 'Eliminar contratación', texto: `Vas a eliminar "${c.empresa||'esta contratación'}".`, onSi: () => { delContratacion(c.id); setConfirmacion(null); } })} style={{ background:'none', border:'none', cursor:'pointer', color:'#D4D3CE', fontSize:15, lineHeight:1, flexShrink:0 }}>×</button>
            </div>
            <div style={{ display: 'grid', gridTemplateColumns: isMobile ? '1fr 1fr' : 'repeat(5, 1fr)', gap: 6 }}>
              <input value={c.nif||''} onChange={e => updContratacion(c.id, 'nif', e.target.value)} placeholder="NIF" style={{ fontSize: 11.5 }} />
              <input value={c.actividad||''} onChange={e => updContratacion(c.id, 'actividad', e.target.value)} placeholder="Actividad" style={{ fontSize: 11.5 }} />
              <input value={c.contacto||''} onChange={e => updContratacion(c.id, 'contacto', e.target.value)} placeholder="Contacto" style={{ fontSize: 11.5 }} />
              <input value={c.telefono||''} onChange={e => updContratacion(c.id, 'telefono', e.target.value)} placeholder="Teléfono" style={{ fontSize: 11.5 }} />
              <input value={c.correo||''} onChange={e => updContratacion(c.id, 'correo', e.target.value)} placeholder="Correo" style={{ fontSize: 11.5 }} />
            </div>
          </div>
        ))}
        <button onClick={addContratacion}
          style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 6, width: '100%', padding: '7px', borderRadius: 8, border: '1.5px dashed #E0DFD9', background: 'transparent', cursor: 'pointer', fontSize: 12, color: '#8A8A85' }}>
          <span style={{ fontSize: 14, lineHeight: 1, color: '#C5C4BE' }}>+</span> Añadir contratación
        </button>
      </div>

      {/* ── 8. CLIMA ──────────────────────────────────────────────────────── */}
      <div style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 8 }}>
          <span style={{ fontSize: 11, fontWeight: 700, color: '#8A8A85' }}>{numBaseFinalUI + 3}</span>
          <span style={{ fontSize: 13, fontWeight: 600, color: '#141412' }}>Clima</span>
          <span style={{ ...NUM, fontSize: 10, color: '#BFBEB9', marginLeft: 'auto' }}>{(vo.clima||[]).length}/7</span>
        </div>

        {/* Ubicació al mapa + càrrega automàtica del clima real */}
        <div style={{ display: 'flex', gap: 6, alignItems: 'center', marginBottom: 8, flexWrap: 'wrap' }}>
          <button onClick={() => setShowMapaClima(true)}
            style={{ display: 'flex', alignItems: 'center', gap: 6, padding: '6px 11px', borderRadius: 8, border: '1px solid #E0DFD9', background: obra.climaLat !== undefined ? '#F0EFEA' : '#fff', cursor: 'pointer', fontSize: 12, color: '#52524E', fontWeight: 500 }}>
            <Icon name="pin" size={12} /> {obra.climaLat !== undefined ? 'Ubicación marcada' : 'Marcar ubicación en el mapa'}
          </button>
          {obra.climaLat !== undefined && (
            <span style={{ ...NUM, fontSize: 10.5, color: '#9B9B97' }}>
              {Number(obra.climaLat).toFixed(4)}, {Number(obra.climaLon).toFixed(4)}
            </span>
          )}
        </div>
        <div style={{ display: 'flex', gap: 6, alignItems: 'center', marginBottom: 10, flexWrap: 'wrap', background: '#FAFAF8', borderRadius: 9, padding: 8 }}>
          <span style={{ fontSize: 11.5, color: '#6B6B66', flexShrink: 0 }}>Hasta el día</span>
          {/* Sempre la data de l'acta (camp de dalt) — ja no es tria per separat, veure useEffect de sincronització */}
          <span style={{ fontSize: 11.5, fontWeight: 600, color: '#141412', flexShrink: 0 }}>{fmtDate(vo.fechaActa || today())}</span>
          {/* El clima es carrega sol (veure useEffect) en canviar la data o la ubicació — ja no cal cap botó */}
          {climaCarregant && <span style={{ fontSize: 11.5, color: '#9B9B97' }}>Actualizando clima…</span>}
        </div>
        {climaError && <div style={{ fontSize: 11.5, color: '#8A1F1F', marginBottom: 8 }}>{climaError}</div>}

        {showMapaClima && (
          <MapaClimaModal
            latInicial={obra.climaLat}
            lonInicial={obra.climaLon}
            onConfirmar={(lat, lon) => { guardarUbicacioClima(lat, lon); setShowMapaClima(false); setClimaError(''); }}
            onCancelar={() => setShowMapaClima(false)}
          />
        )}

        {(vo.clima||[]).length === 0 ? (
          <div style={{ fontSize: 12, color: '#9B9B97', padding: '10px 0' }}>Elige una fecha de inicio para generar los 7 días.</div>
        ) : (
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8 }}>
            {(vo.clima||[]).map(d => {
              const DIA_CURT = ['Do','Lu','Ma','Mi','Ju','Vi','Sá'];
              const diaLabel = d.fecha ? DIA_CURT[new Date(d.fecha + 'T12:00:00').getDay()] : '';
              const dataLabel = d.fecha ? fmtShort(d.fecha) : '';
              return (
                <div key={d.id} style={{ background: '#FAFAF8', borderRadius: 9, padding: 8, width: isMobile ? '100%' : 150 }}>
                  <div style={{ ...NUM, fontSize: 11.5, fontWeight: 600, color: '#52524E', marginBottom: 6, textAlign: 'center' }}>
                    {diaLabel} {dataLabel}
                  </div>
                  <select value={d.condicion||'soleado'} onChange={e => updDiaClima(d.id, 'condicion', e.target.value)}
                    style={{ fontSize: 11.5, marginBottom: 5 }}>
                    <option value="soleado">☀ Soleado</option>
                    <option value="nublado">☁ Nublado</option>
                    <option value="lluvia">🌧 Lluvia</option>
                  </select>
                  <div style={{ display: 'flex', gap: 5 }}>
                    <input value={d.temp??''} onChange={e => updDiaClima(d.id, 'temp', e.target.value.replace(/[^0-9-]/g,''))}
                      placeholder="°C" style={{ width: '50%', fontSize: 11.5, textAlign: 'center' }} />
                    <input value={d.precip??''} onChange={e => updDiaClima(d.id, 'precip', e.target.value.replace(/[^0-9.]/g,''))}
                      placeholder="mm" style={{ width: '50%', fontSize: 11.5, textAlign: 'center' }} />
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>
      </>; })()}
      </>
      )}

      {vistaVO === 'temes' && (
      <>
      {/* Buscador de temes — filtra per títol/número, ignora accents; desplega automàticament
          les seccions amb coincidències mentre hi ha text a la cerca */}
      <div style={{ display: 'flex', gap: 7, marginBottom: 14 }}>
        <div style={{ position: 'relative', flex: 1 }}>
          <Icon name="search" size={13} style={{ position: 'absolute', left: 11, top: '50%', transform: 'translateY(-50%)', color: '#BFBEB9', pointerEvents: 'none' }} />
          <input value={buscarTema} onChange={e => setBuscarTema(e.target.value)}
            placeholder="Buscar tema por título o número..."
            style={{ width: '100%', padding: '9px 32px', fontSize: 13.5, borderRadius: 9, border: '1px solid #E5E4DF' }} />
          {buscarTema && (
            <button onClick={() => setBuscarTema('')} title="Limpiar"
              style={{ position: 'absolute', right: 8, top: '50%', transform: 'translateY(-50%)', background: 'none', border: 'none', cursor: 'pointer', color: '#BFBEB9', fontSize: 15, lineHeight: 1, padding: 4 }}>×</button>
          )}
        </div>
        <button
          onClick={() => { if (modoSeleccionOrden) setPuntosOrdenDia(new Set()); setModoSeleccionOrden(v => !v); }}
          title="Marcar puntos de seguimiento para la orden del día"
          style={{ flexShrink: 0, padding: '0 12px', borderRadius: 9, border: modoSeleccionOrden ? 'none' : '1px solid #E5E4DF', background: modoSeleccionOrden ? '#18180F' : '#fff', color: modoSeleccionOrden ? '#fff' : '#52524E', cursor: 'pointer', fontSize: 12.5, fontWeight: 500, whiteSpace: 'nowrap' }}>
          {modoSeleccionOrden ? 'Cancelar' : 'Orden del día'}
        </button>
      </div>
      {modoSeleccionOrden && createPortal(
        <div style={{ position: 'fixed', left: '50%', transform: 'translateX(-50%)', bottom: isMobile ? 'calc(74px + env(safe-area-inset-bottom))' : 24, zIndex: 9990, display: 'flex', alignItems: 'center', gap: 10, background: '#18180F', color: '#fff', borderRadius: 30, padding: '9px 10px 9px 16px', boxShadow: '0 6px 20px rgba(0,0,0,.25)' }}>
          <span style={{ fontSize: 12.5 }}>{puntosOrdenDia.size} punto{puntosOrdenDia.size !== 1 ? 's' : ''} marcado{puntosOrdenDia.size !== 1 ? 's' : ''}</span>
          <button onClick={generarOrdenDia} disabled={!puntosOrdenDia.size || generandoOrdenDia}
            style={{ padding: '7px 14px', borderRadius: 20, border: 'none', cursor: puntosOrdenDia.size ? 'pointer' : 'default', background: puntosOrdenDia.size ? '#fff' : '#3A3A33', color: puntosOrdenDia.size ? '#18180F' : '#8A8A85', fontSize: 12.5, fontWeight: 600 }}>
            {generandoOrdenDia ? 'Generando…' : 'Generar PDF'}
          </button>
        </div>,
        document.body
      )}

      {/* Secciones editables — cada una plegable; temes en ordre d'inserció (els nous sempre al final real) */}
      {(() => {
        const busq = buscarTema.trim();
        const busqN = normTxt(busq);
        // Avís inline si dos temes comparteixen número (no es renumera res sol: es marca
        // perquè es corregeixi a mà o amb "Restaurar numeración de temas")
        const numsRepetits = new Set(numsRepetitsVO(vo));
        const seccionsFiltrades = (vo.secciones||[]).map(sec => {
          const activos = activosPorSec(sec.id);
          const visibles = busq ? activos.filter(t => normTxt(t.titulo).includes(busqN) || normTxt(t.num).includes(busqN)) : activos;
          return { sec, activos, visibles };
        });
        const capCoincidencia = busq && seccionsFiltrades.every(({ visibles }) => visibles.length === 0);
        return (
          <>
            {capCoincidencia && (
              <div style={{ textAlign: 'center', padding: '22px 10px', color: '#A5A5A0', fontSize: 12.5 }}>
                Ningún tema coincide con "{busq}".
              </div>
            )}
            {seccionsFiltrades.map(({ sec, activos, visibles }) => {
              if (busq && visibles.length === 0) return null;
              const pendents = activos.filter(t => estatAgregatTema(t) === 'P').length;
              const porRevisar = activos.reduce((acc, t) => acc + (t.entradas||[]).filter(en => en.revisar).length, 0);
              const colapsada = busq ? false : !!seccColapsades[sec.id];
              return (
                <div key={sec.id} style={{ marginBottom: 16 }}>
                  {/* Cabecera sección — clicable per plegar/desplegar tota la secció */}
                  <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 7 }}>
                    <Icon name="chevronRight" size={11} onClick={() => setSeccColapsades(s => ({ ...s, [sec.id]: !s[sec.id] }))}
                      style={{ color: '#C4C3BE', cursor: 'pointer', flexShrink: 0, transition: 'transform .2s', transform: colapsada ? 'none' : 'rotate(90deg)' }} />
                    <span onClick={() => setSeccColapsades(s => ({ ...s, [sec.id]: !s[sec.id] }))}
                      style={{ fontSize: 11, fontWeight: 700, color: '#52524E', flexShrink: 0, cursor: 'pointer' }}>{sec.codigo}</span>
                    {editandoSec === sec.id
                      ? <input autoFocus value={sec.titulo} onChange={e => updSeccion(sec.id, 'titulo', e.target.value)} onBlur={() => setEditandoSec(null)} style={{ flex: 1, fontSize: 12, fontWeight: 600 }} />
                      : <span onClick={() => setSeccColapsades(s => ({ ...s, [sec.id]: !s[sec.id] }))} style={{ fontSize: 12, fontWeight: 600, color: '#141412', flex: 1, cursor: 'pointer' }}>{sec.titulo}</span>}
                    {!editandoSec && <button onClick={() => setEditandoSec(sec.id)} title="Editar" style={{ background:'none', border:'none', cursor:'pointer', color:'#C4C3BE', padding:'0 2px', flexShrink:0, display: 'inline-flex' }}>✏️</button>}
                    <button onClick={() => moveSeccion(sec.id, -1)} title="Mover arriba" style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#A5A5A0', fontSize: 13, lineHeight: 1, padding: '0 2px', flexShrink: 0 }}>↑</button>
                    <button onClick={() => moveSeccion(sec.id, 1)} title="Mover abajo" style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#A5A5A0', fontSize: 13, lineHeight: 1, padding: '0 2px', flexShrink: 0 }}>↓</button>
                    {pendents > 0 && <span style={{ fontSize: 10.5, fontWeight: 700, color: '#7C4A00', background: '#FEF3DB', borderRadius: 10, padding: '1px 7px' }}>{pendents}</span>}
                    {porRevisar > 0 && (
                      <span title="Seguimientos marcados para revisar en esta sección" style={{ display: 'inline-flex', alignItems: 'center', gap: 3, fontSize: 10.5, fontWeight: 700, color: '#C47610', background: '#FEF3DB', borderRadius: 10, padding: '1px 7px' }}>
                        <Icon name="warning" size={10} />{porRevisar}
                      </span>
                    )}
                    <span style={{ fontSize: 11, color: '#A5A5A0' }}>{busq ? `${visibles.length}/${activos.length}` : activos.length}</span>
                    <button onClick={() => setBorrar({ tipo: 'seccion', id: sec.id, label: sec.titulo })} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#D4D3CE', fontSize: 15, lineHeight: 1 }}>×</button>
                  </div>
                  {/* Temas activos — ordre d'inserció, sense botó d'afegir (la captura ràpida flotant ho substitueix) */}
                  {!colapsada && visibles.map(t => (
                    <TemaVO key={t.id} t={t} est={ESTADOS_VO[estatAgregatTema(t)]} secId={sec.id} voNum={vo.num}
                      numRepetit={numsRepetits.has(String(t.num || '').trim())}
                      secciones={vo.secciones} resaltar={busq} respLista={vo.respList||RESP_VO} onAddResp={addResp} onAddRespActivo={addRespYMarcarEnEntrada} onEditResp={editResp} onDeleteResp={delResp}
                      onUpdEntrada={(tId,eId,campo,val) => updEntrada(sec.id, tId, eId, campo, val)}
                      onUpdTema={(tId,campo,val) => updTema(sec.id, tId, campo, val)}
                      onAddEntrada={(tId,txt) => addEntrada(sec.id, tId, txt)}
                      onAddFoto={(tId,eId) => addFotoEntrada(sec.id, tId, eId)}
                      onDelFoto={(tId,eId,fId) => delFotoEntrada(sec.id, tId, eId, fId)}
                      onEditFoto={(tId,eId,f) => setEditandoFoto({ foto: f, onSave: fn => updFotoEntrada(sec.id, tId, eId, fn) })}
                      onDelEntrada={(tId,eId) => delEntrada(sec.id, tId, eId)}
                      onMover={(secDestId) => moverTema(sec.id, t.id, secDestId)}
                      onReordenar={(dir) => reordenarTema(sec.id, t.id, dir)}
                      onDel={() => setBorrar({ tipo: 'tema', secId: sec.id, id: t.id, label: t.num })}
                      modoSeleccionOrden={modoSeleccionOrden} puntosOrdenDia={puntosOrdenDia} onToggleSeleccionOrden={toggleSeleccionOrden} />
                  ))}
                </div>
              );
            })}
          </>
        );
      })()}
      <button onClick={addSeccion} style={{ width: '100%', padding: '8px', borderRadius: 9, border: '1.5px dashed #E0DFD9', background: 'transparent', cursor: 'pointer', fontSize: 12, color: '#9B9B97', marginBottom: 14 }}>+ Añadir sección</button>

      {/* Captura ràpida — única manera de crear temes nous, sempre a l'abast.
          Portal a document.body: garanteix que el "fixed" és relatiu al viewport
          real i no es queda enrere en fer scroll (bug conegut d'iOS dins de contenidors amb scroll niat). */}
      {createPortal(
        <button onClick={() => setShowQuickAdd(true)} title="Nuevo tema"
          style={{ position: 'fixed', right: isMobile ? 16 : 28, bottom: isMobile ? 'calc(74px + env(safe-area-inset-bottom))' : 24, zIndex: 9990, width: 52, height: 52, borderRadius: '50%', background: '#18180F', color: '#fff', border: 'none', cursor: 'pointer', fontSize: 26, lineHeight: 1, boxShadow: '0 6px 20px rgba(0,0,0,.25)', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
          +
        </button>,
        document.body
      )}
      {showQuickAdd && (
        <QuickAddTema
          secciones={vo.secciones||[]}
          obraId={obra?.id}
          fechaDefault={vo.fechaActa}
          nextNum={nextNum}
          respLista={vo.respList||RESP_VO}
          onAddResp={addResp}
          onEditResp={editResp}
          onDeleteResp={delResp}
          onAdd={(secId, dades) => { addTema(secId, dades.titulo, dades.texto, dades); setShowQuickAdd(false); }}
          onCancel={() => setShowQuickAdd(false)}
        />
      )}
      </>
      )}

      {/* Modal histórico */}
      {showHistorico && (
        <Modal title="Histórico de temas resueltos" onClose={() => setShowHistorico(false)}>
          {todosResueltos.length === 0 ? <div style={{ fontSize: 13, color: '#A5A5A0' }}>Ningún tema resuelto todavía.</div>
            : todosResueltos.map(t => (
              <div key={t.id} style={{ padding: '9px 0', borderBottom: '1px solid #F2F1ED' }}>
                <div style={{ display: 'flex', gap: 8, alignItems: 'center', marginBottom: 3 }}>
                  <span style={{ fontSize: 11, fontWeight: 700, color: '#52524E' }}>{t.num}</span>
                  <Pill label="Resuelto" bg={ESTADOS_VO.R.bg} color={ESTADOS_VO.R.color} />
                  <Btn sm onClick={() => { reabrirTema(t._secId, t.id); }}>Reabrir</Btn>
                  <span style={{ fontSize: 11, color: '#A5A5A0', marginLeft: 'auto' }}>Acta {String(t.resueltoEnActa||'—').padStart(2,'0')}</span>
                </div>
                <div style={{ fontSize: 13, color: '#18180F', lineHeight: 1.5 }}>{t.entradas[t.entradas.length-1]?.texto || ''}</div>
              </div>
            ))}
        </Modal>
      )}

      {/* Confirmaciones */}
      {borrar && <ConfirmMini
        titulo={borrar.tipo === 'seccion' ? 'Eliminar sección' : 'Eliminar tema'}
        texto={borrar.tipo === 'seccion' ? `Vas a eliminar "${borrar.label}" y todos sus temas.` : `Vas a eliminar el tema ${borrar.label} y su historial.`}
        onSi={() => borrar.tipo === 'seccion' ? delSeccion(borrar.id) : delTema(borrar.secId, borrar.id)}
        onNo={() => setBorrar(null)} />}
      {confirmacion && <ConfirmMini titulo={confirmacion.titulo} texto={confirmacion.texto} onSi={confirmacion.onSi} onNo={() => setConfirmacion(null)} />}
      {editandoFoto && (
        <EditorFoto foto={editandoFoto.foto} obraId={obra?.id}
          onSave={fn => { editandoFoto.onSave(fn); setEditandoFoto(null); }}
          onClose={() => setEditandoFoto(null)} />
      )}
    </div>
  );
}

// Componente de un tema (para evitar closures stale en los selects)
function TemaVO({ t, est, secId, voNum, numRepetit, secciones, resaltar, respLista = RESP_VO, onAddResp, onAddRespActivo, onEditResp, onDeleteResp, onUpdEntrada, onUpdTema, onAddEntrada, onAddFoto, onDelFoto, onEditFoto, onDelEntrada, onMover, onReordenar, onDel, modoSeleccionOrden, puntosOrdenDia, onToggleSeleccionOrden }) {
  const isMobile = useIsMobile();
  const [abierto, setAbierto] = useState(false);
  const [editEnt, setEditEnt] = useState(null);
  const [txtEdit, setTxtEdit] = useState('');
  const [confirmFoto, setConfirmFoto] = useState(null);
  const [confirmDelEntrada, setConfirmDelEntrada] = useState(null); // id de l'entrada a eliminar
  const [openResp, setOpenResp] = useState(null);   // id entrada amb el selector de resp obert
  const [gestResp, setGestResp] = useState(null);   // id entrada des d'on s'ha obert el modal de gestió de la llista
  const [openEstado, setOpenEstado] = useState(null); // id entrada amb el selector d'estado obert
  const [showAdmin, setShowAdmin] = useState(false); // controls poc freqüents

  const ult = t.entradas[t.entradas.length - 1] || { texto: '', nueva: false, estado: 'P' };
  const ultEsNueva = !!ult.nueva;
  const tituloDisplay = t.titulo || ult.texto || 'Sin título';
  const NUM = { fontVariantNumeric: 'tabular-nums', letterSpacing: '0.01em' };

  // Marca en groc el fragment del títol que coincideix amb la cerca activa
  function resaltarCoincidencia(text, query) {
    if (!query) return text;
    const norm = normTxt(text);
    const q = normTxt(query);
    const idx = norm.indexOf(q);
    if (idx === -1 || !q) return text;
    return (
      <>
        {text.slice(0, idx)}
        <mark style={{ background: '#FEF3DB', color: 'inherit', borderRadius: 2, padding: '0 1px' }}>{text.slice(idx, idx + q.length)}</mark>
        {text.slice(idx + q.length)}
      </>
    );
  }

  return (
    <div style={{ background: '#fff', border: `1px solid ${abierto ? '#D8D7D1' : '#EDECE7'}`, borderRadius: 10, marginBottom: 5, overflow: 'hidden', transition: 'border-color .15s' }}>

      {/* ── Capçalera del tema ─────────────────────────────────────── */}
      <div onClick={() => setAbierto(v => !v)}
        style={{ padding: isMobile ? '9px 12px' : '9px 13px', cursor: 'pointer' }}>

        {/* Línia 1 — identificador, títol i estat */}
        <div style={{ display: 'flex', alignItems: 'center', gap: 9 }}>
          <span style={{ ...NUM, fontSize: 11.5, fontWeight: 700, color: numRepetit ? '#C47610' : '#8A8A85', flexShrink: 0, minWidth: 32 }}>{t.num}</span>
          {numRepetit && (
            <span title="Este número está repetido en otro tema del acta. Corrígelo en «Numeración, orden y sección» o con «Restaurar numeración de temas»."
              style={{ flexShrink: 0, display: 'inline-flex', alignItems: 'center', marginLeft: -5 }}>
              <Icon name="warning" size={11} style={{ color: '#C47610' }} />
            </span>
          )}
          <span style={{ flex: 1, fontSize: 13.5, fontWeight: 600, color: '#141412', lineHeight: 1.35, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{resaltarCoincidencia(tituloDisplay, resaltar)}</span>

          {/* Activitat — recompte discret + punts d'estat sòlids */}
          {t.entradas.length > 0 && (
            <span style={{ display: 'flex', alignItems: 'center', gap: 5, flexShrink: 0 }}>
              <span style={{ ...NUM, fontSize: 10, fontWeight: 600, color: '#BFBEB9' }}>{t.entradas.length}</span>
              <span style={{ display: 'flex', alignItems: 'center', gap: 2.5 }}>
                {t.entradas.slice(isMobile ? -3 : -5).map((en, i, arr) => {
                  const c = DOT_COLOR_VO[en.estado] || DOT_COLOR_VO.P;
                  const ultim = i === arr.length - 1;
                  return <span key={en.id} style={{
                    width: ultim ? 7 : 5.5, height: ultim ? 7 : 5.5, borderRadius: '50%',
                    background: c, flexShrink: 0,
                    boxShadow: ultim ? `0 0 0 2.5px ${c}1F` : 'none',
                  }} />;
                })}
              </span>
            </span>
          )}

          {t.entradas.some(en => en.revisar) && (
            <Icon name="warning" size={13} title="Tiene seguimientos marcados para revisar" style={{ color: '#C47610', flexShrink: 0 }} />
          )}
          {ultEsNueva
            ? <Pill label="Nueva" bg="#F2F1ED" color="#52524E" />
            : <Pill label={est.label} bg={est.bg} color={est.color} />}
          <Icon name="chevronRight" size={11} style={{ color: '#C4C3BE', flexShrink: 0, transition: 'transform .2s', transform: abierto ? 'rotate(90deg)' : 'none' }} />
        </div>

        {/* Línia 2 — què es va dir l'últim cop */}
        {!abierto && ult.texto && ult.texto !== tituloDisplay && (
          <div style={{ paddingLeft: 41, marginTop: 3, fontSize: 12, color: '#9B9B97', lineHeight: 1.4, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
            {ult.texto}
          </div>
        )}
      </div>

      {abierto && (
        <div className="fade" style={{ borderTop: '1px solid #F2F1ED' }}>

          {/* ── Títol del tema — el camp protagonista ──────────────── */}
          <div style={{ padding: isMobile ? '10px 12px 6px' : '11px 13px 7px' }}>
            <input value={t.titulo||''} onChange={e => onUpdTema(t.id, 'titulo', e.target.value)}
              placeholder="Títol del tema"
              style={{ fontWeight: 600, fontSize: 14, padding: '7px 10px', border: '1px solid #EDECE7', background: '#FAFAF8' }} />
          </div>

          {/* ── Seguiments ────────────────────────────────────────── */}
          <div style={{ padding: isMobile ? '0 12px' : '0 13px' }}>
            {t.entradas.map(en => {
              const esNueva = !!en.nueva;
              const resps = Array.isArray(en.resp) ? en.resp : (en.resp ? [en.resp] : []);
              const e = ESTADOS_VO[en.estado] || est;
              const editant = editEnt === en.id;

              const oculta = !!en.oculta;
              const revisar = !!en.revisar;

              const seleccionado = puntosOrdenDia?.has(en.id);
              return (
                <div key={en.id} style={{ display: 'flex', gap: 10, marginBottom: 14, opacity: oculta ? .45 : 1 }}>
                  {/* Checkbox per a la "orden del día" — només visible en mode selecció */}
                  {modoSeleccionOrden && (
                    <input type="checkbox" checked={!!seleccionado} onChange={() => onToggleSeleccionOrden(en.id)}
                      title="Marcar este punto para la orden del día"
                      style={{ width: 16, height: 16, flexShrink: 0, marginTop: 2, cursor: 'pointer' }} />
                  )}
                  {/* Rail d'estat — mateix color que el PDF */}
                  <div style={{ width: 3, borderRadius: 2, background: esNueva ? '#D8D7D1' : e.color, opacity: esNueva ? 1 : .45, flexShrink: 0 }} />

                  <div style={{ flex: 1, minWidth: 0 }}>
                    {/* Franja de metadades */}
                    <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap', marginBottom: 5 }}>
                      <input type="date" value={en.fecha||''} onChange={ev => onUpdEntrada(t.id, en.id, 'fecha', ev.target.value)}
                        title="Fecha de inicio de este seguimiento"
                        style={{ ...NUM, width: 'auto', fontSize: 11, color: '#52524E', fontWeight: 500, padding: '2px 5px', borderRadius: 5, border: '1px solid #E5E4DF' }} />
                      {en.estado === 'R' && (
                        <>
                          <span style={{ fontSize: 11, color: '#C4C3BE' }}>→</span>
                          <input type="date" value={en.fin||''} onChange={ev => onUpdEntrada(t.id, en.id, 'fin', ev.target.value)}
                            title="Fecha de fin de este seguimiento"
                            style={{ ...NUM, width: 'auto', fontSize: 11, color: '#52524E', fontWeight: 500, padding: '2px 5px', borderRadius: 5, border: '1px solid #E5E4DF' }} />
                        </>
                      )}
                      <button onClick={() => onUpdEntrada(t.id, en.id, 'nueva', !esNueva)}
                        title={esNueva ? 'Marcado como Nueva — haz clic para desmarcar' : 'Marcar como Nueva (saldrá en blanco y negrita en el PDF)'}
                        style={{ fontSize: 9.5, padding: '1px 6px', borderRadius: 4, cursor: 'pointer',
                          border: `1px solid ${esNueva ? '#6B6B66' : '#E5E4DF'}`,
                          background: esNueva ? '#F2F1ED' : '#fff',
                          color: esNueva ? '#6B6B66' : '#C4C3BE', fontWeight: 700, letterSpacing: '.04em' }}>
                        N
                      </button>
                      {isMobile ? (
                        <button onClick={() => setOpenEstado(openEstado === en.id ? null : en.id)}
                          title="Cambiar estado"
                          style={{ fontSize: 9.5, padding: '1px 6px', borderRadius: 4, cursor: 'pointer',
                            border: `1px solid ${e.color}35`, background: e.bg, color: e.color, fontWeight: 700, letterSpacing: '.04em' }}>
                          {e.label}
                        </button>
                      ) : (
                        <select value={en.estado} onChange={ev => onUpdEntrada(t.id, en.id, 'estado', ev.target.value)}
                          style={{ width: 'auto', fontSize: 11, padding: '2px 5px', borderRadius: 5, border: `1px solid ${e.color}35`, background: e.bg, color: e.color, fontWeight: 600 }}>
                          {Object.entries(ESTADOS_VO).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
                        </select>
                      )}

                      {/* Responsables: només els triats + botó per obrir */}
                      {resps.map(r => (
                        <span key={r} onClick={() => onUpdEntrada(t.id, en.id, 'resp', resps.filter(x => x !== r))}
                          title="Quitar responsable"
                          style={{ ...NUM, fontSize: 10, fontWeight: 700, padding: '2px 6px', borderRadius: 4, background: '#1C1C1A', color: '#fff', cursor: 'pointer', letterSpacing: '.03em' }}>{r}</span>
                      ))}
                      <button onClick={() => setOpenResp(openResp === en.id ? null : en.id)}
                        title="Asignar responsable"
                        style={{ fontSize: 10, padding: '2px 7px', borderRadius: 4, border: '1px dashed #DEDDD8', background: 'transparent', color: '#9B9B97', cursor: 'pointer' }}>
                        {resps.length ? '+' : '+ resp'}
                      </button>
                      <button onClick={() => onUpdEntrada(t.id, en.id, 'oculta', !oculta)}
                        title={oculta ? 'Oculto en el PDF — haz clic para volver a mostrarlo' : 'Ocultar este seguimiento en el PDF'}
                        style={{ background: 'none', border: 'none', cursor: 'pointer', color: oculta ? '#B8860B' : '#C4C3BE', padding: '2px 4px', display: 'inline-flex' }}>
                        <Icon name={oculta ? 'eyeOff' : 'eye'} size={13} />
                      </button>
                      <button onClick={() => onUpdEntrada(t.id, en.id, 'revisar', !revisar)}
                        title={revisar ? 'Marcado para revisar — haz clic para desmarcar' : 'Marcar para revisar (recordatorio: falta completar, revisar o añadir algo a este punto)'}
                        style={{ background: revisar ? '#FEF3DB' : 'none', border: 'none', borderRadius: 4, cursor: 'pointer', color: revisar ? '#C47610' : '#C4C3BE', padding: '2px 4px', display: 'inline-flex' }}>
                        <Icon name="warning" size={13} />
                      </button>

                      <span style={{ marginLeft: 'auto', display: 'flex', gap: 2, flexShrink: 0 }}>
                        <button onClick={() => { setEditEnt(en.id); const draft = llegirEsborrany(`voEntText:${en.id}`); setTxtEdit(draft !== null ? draft : en.texto); }} title="Editar texto"
                          style={{ background:'none', border:'none', cursor:'pointer', color:'#C4C3BE', padding:'2px 4px', display: 'inline-flex' }}>✏️</button>
                        <button onClick={() => setConfirmDelEntrada(en.id)} title="Eliminar seguimiento"
                          style={{ background:'none', border:'none', cursor:'pointer', color:'#D4D3CE', fontSize:15, lineHeight:1, padding:'0 3px' }}>×</button>
                      </span>
                    </div>

                    {/* Selector de responsables desplegat */}
                    {openResp === en.id && (
                      <div className="fade" style={{ display: 'flex', flexWrap: 'wrap', gap: 4, padding: '7px 8px', background: '#FAFAF8', borderRadius: 7, marginBottom: 6, alignItems: 'center' }}>
                        {respLista.map(r => {
                          const actiu = resps.includes(r);
                          return (
                            <button key={r} onClick={() => onUpdEntrada(t.id, en.id, 'resp', actiu ? resps.filter(x=>x!==r) : [...resps, r])}
                              style={{ ...NUM, padding: '3px 9px', borderRadius: 5, fontSize: 11, fontWeight: actiu?700:500,
                                border: `1px solid ${actiu?'#1C1C1A':'#E5E4DF'}`, background: actiu?'#1C1C1A':'#fff', color: actiu?'#fff':'#6B6B66', cursor:'pointer' }}>{r}</button>
                          );
                        })}
                        <button onClick={() => setGestResp(en.id)} title="Añadir, editar o eliminar responsables de esta obra"
                          style={{ marginLeft: 'auto', background: 'none', border: 'none', cursor: 'pointer', color: '#9B9B97', fontSize: 13, padding: '2px 5px', flexShrink: 0 }}>⚙️</button>
                      </div>
                    )}

                    {/* Modal de gestió de la llista de responsables d'aquesta obra */}
                    {gestResp === en.id && (
                      <ModalResponsables activos={resps} lista={respLista}
                        onChange={nous => onUpdEntrada(t.id, en.id, 'resp', nous)}
                        onAdd={onAddResp} onAddYActivar={codigo => onAddRespActivo(codigo, secId, t.id, en.id)}
                        onEdit={onEditResp} onDelete={onDeleteResp}
                        onClose={() => setGestResp(null)} />
                    )}

                    {/* Selector d'estado desplegat */}
                    {openEstado === en.id && (
                      <div className="fade" style={{ display: 'flex', gap: 4, padding: '7px 8px', background: '#FAFAF8', borderRadius: 7, marginBottom: 6 }}>
                        {Object.entries(ESTADOS_VO).map(([k, v]) => (
                          <button key={k} onClick={() => { onUpdEntrada(t.id, en.id, 'estado', k); setOpenEstado(null); }}
                            style={{ padding: '4px 10px', borderRadius: 5, fontSize: 11, fontWeight: en.estado===k?700:500, cursor: 'pointer',
                              border: `1px solid ${en.estado===k?v.color:'#E5E4DF'}`, background: en.estado===k?v.bg:'#fff', color: en.estado===k?v.color:'#6B6B66' }}>
                            {v.label}
                          </button>
                        ))}
                      </div>
                    )}

                    {/* Text del seguiment — el contingut mana */}
                    {editant ? (
                      <div>
                        <TA autoFocus value={txtEdit} onChange={ev => { setTxtEdit(ev.target.value); desarEsborrany(`voEntText:${en.id}`, ev.target.value); }}
                          style={{ minHeight: isMobile ? 120 : 96, fontSize: 13, lineHeight: 1.65, marginBottom: 7 }} />
                        <div style={{ display: 'flex', gap: 6 }}>
                          <Btn sm primary onClick={() => { onUpdEntrada(t.id, en.id, 'texto', txtEdit.trim()); esborrarEsborrany(`voEntText:${en.id}`); setEditEnt(null); }}>Guardar</Btn>
                          <Btn sm onClick={() => setEditEnt(null)}>Cancelar</Btn>
                        </div>
                      </div>
                    ) : (
                      <div style={{ fontSize: 13, color: '#18180F', lineHeight: 1.65, whiteSpace: 'pre-wrap', wordBreak: 'break-word' }}>
                        {en.texto || <span style={{ color: '#C5C4BE', fontStyle: 'italic' }}>Sin texto</span>}
                      </div>
                    )}

                    {/* Fotos */}
                    <div style={{ display: 'flex', flexWrap: 'wrap', gap: 5, marginTop: 8 }}>
                      {(en.fotos||[]).map(ft => (
                        <div key={ft.id} style={{ position: 'relative', width: 68, height: 51 }}>
                          <img src={fotoSrc(ft)} alt="" onClick={() => onEditFoto(t.id, en.id, ft)}
                            style={{ width: '100%', height: '100%', objectFit: 'cover', borderRadius: 5, display: 'block', cursor: 'pointer' }} />
                          <button onClick={() => setConfirmFoto({ eId: en.id, fId: ft.id })}
                            style={{ position: 'absolute', top: 2, right: 2, background: 'rgba(0,0,0,.55)', color: '#fff', border: 'none', borderRadius: '50%', width: 15, height: 15, cursor: 'pointer', fontSize: 9, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>×</button>
                        </div>
                      ))}
                      <button onClick={() => onAddFoto(t.id, en.id)}
                        style={{ width: 68, height: 51, borderRadius: 5, border: '1.5px dashed #E5E4DF', background: '#FAFAF8', cursor: 'pointer', fontSize: 16, color: '#C5C4BE', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>+</button>
                    </div>
                  </div>
                </div>
              );
            })}

            <NuevaEntrada onAdd={txt => onAddEntrada(t.id, txt)} draftKey={t.id} />
          </div>

          {/* ── Peu administratiu — poc freqüent, discret ──────────── */}
          <div style={{ borderTop: '1px solid #F2F1ED', marginTop: 10 }}>
            <button onClick={() => setShowAdmin(v => !v)}
              style={{ width: '100%', display: 'flex', alignItems: 'center', gap: 6, padding: '8px 13px', background: 'none', border: 'none', cursor: 'pointer', fontSize: 11, color: '#A5A5A0' }}>
              <Icon name="chevronRight" size={9} style={{ transition: 'transform .2s', transform: showAdmin ? 'rotate(90deg)' : 'none' }} />
              Numeración, orden y sección
            </button>
            {showAdmin && (
              <div className="fade" style={{ display: 'flex', alignItems: 'center', gap: 7, flexWrap: 'wrap', padding: '0 13px 11px' }}>
                <input value={t.num} onChange={e => onUpdTema(t.id, 'num', e.target.value)}
                  style={{ ...NUM, width: 62, fontSize: 12, padding: '4px 7px', fontWeight: 600 }} />
                <button onClick={() => onReordenar(-1)} title="Subir"
                  style={{ border:'1px solid #E5E4DF', borderRadius:6, background:'#fff', cursor:'pointer', color:'#6B6B66', fontSize:12, padding:'4px 9px' }}>↑</button>
                <button onClick={() => onReordenar(1)} title="Bajar"
                  style={{ border:'1px solid #E5E4DF', borderRadius:6, background:'#fff', cursor:'pointer', color:'#6B6B66', fontSize:12, padding:'4px 9px' }}>↓</button>
                {secciones && secciones.length > 1 && (
                  <select value={secId} onChange={e => onMover(e.target.value)}
                    style={{ width: 'auto', maxWidth: isMobile ? 150 : 200, fontSize: 11, padding: '4px 7px', borderRadius: 6 }}>
                    {secciones.map(s => <option key={s.id} value={s.id}>{s.codigo} {s.titulo}</option>)}
                  </select>
                )}
                <span style={{ marginLeft: 'auto' }}><Btn sm danger onClick={onDel}>Eliminar tema</Btn></span>
              </div>
            )}
          </div>
        </div>
      )}
      {confirmFoto && <ConfirmMini titulo="Eliminar foto" texto="Vas a eliminar esta foto del seguimiento." onSi={() => { onDelFoto(t.id, confirmFoto.eId, confirmFoto.fId); setConfirmFoto(null); }} onNo={() => setConfirmFoto(null)} />}
      {confirmDelEntrada && <ConfirmMini titulo="Eliminar seguimiento" texto="Vas a eliminar este punto de seguimiento. Esta acción no se puede deshacer." onSi={() => { onDelEntrada(t.id, confirmDelEntrada); setConfirmDelEntrada(null); }} onNo={() => setConfirmDelEntrada(null)} />}
    </div>
  );
}

// Captura ràpida: tria secció + títol, sense haver de navegar-hi
// Formulari complet per crear un tema nou — secció, títol, text, estat, responsable i fotos
function QuickAddTema({ secciones, obraId, fechaDefault, nextNum, respLista = RESP_VO, onAddResp, onEditResp, onDeleteResp, onAdd, onCancel }) {
  const isMobile = useIsMobile();
  const [secId, setSecId] = useState(secciones[0]?.id || '');
  const [titulo, setTitulo, clearTitulo] = useDraftState(`quickAddTemaTitulo:${obraId}`, '');
  const [texto, setTexto, clearTexto] = useDraftState(`quickAddTemaTexto:${obraId}`, '');
  const [estado, setEstado] = useState('P');
  const [resp, setResp] = useState([]);
  const [openResp, setOpenResp] = useState(false);
  const [fotos, setFotos] = useState([]);
  const [pujantFoto, setPujantFoto] = useState(false);
  const [editandoFoto, setEditandoFoto] = useState(null);
  const [fecha, setFecha] = useState(fechaDefault || '');
  const [esNueva, setEsNueva] = useState(true);
  // Número de tema: es proposa el següent lliure de la secció, però es pot sobreescriure
  // a mà (per exemple per encaixar-lo entre temes d'una acta antiga) — deixa de recalcular-se
  // en tocar la secció un cop l'usuari l'ha editat.
  const [numTema, setNumTema] = useState(() => nextNum(secciones.find(s => s.id === secId)));
  const [numTocado, setNumTocado] = useState(false);
  useEffect(() => {
    if (!numTocado) setNumTema(nextNum(secciones.find(s => s.id === secId)));
  }, [secId]);

  function afegirFotos() {
    setPujantFoto(true);
    pickFiles('image/*', f => { setFotos(prev => [...prev, f]); setPujantFoto(false); }, obraId);
  }
  function treureFoto(id) { setFotos(prev => prev.filter(f => f.id !== id)); }

  return (
    <Modal title="Nuevo tema" onClose={onCancel} footer={
      <>
        <Btn onClick={onCancel}>Cancelar</Btn>
        <Btn primary disabled={!titulo.trim()} onClick={() => { onAdd(secId, { titulo: titulo.trim(), texto: texto.trim(), estado, resp, fotos, fecha, nueva: esNueva, num: numTema.trim() }); clearTitulo(); clearTexto(); }}>Añadir tema</Btn>
      </>
    }>
      <div style={{ display: 'flex', gap: 10, marginBottom: 13 }}>
        <div style={{ flex: 1 }}>
          <Field label="Sección">
            <select value={secId} onChange={e => setSecId(e.target.value)}>
              {secciones.map(s => <option key={s.id} value={s.id}>{s.codigo} · {s.titulo}</option>)}
            </select>
          </Field>
        </div>
        <div>
          <Field label="Número">
            <input value={numTema} onChange={e => { setNumTema(e.target.value); setNumTocado(true); }}
              title="Número del tema — por defecto el siguiente libre de la sección, editable"
              style={{ width: 70, fontWeight: 600, fontVariantNumeric: 'tabular-nums' }} />
          </Field>
        </div>
      </div>

      <Field label="Título del tema">
        <input autoFocus={!isMobile} value={titulo} onChange={e => setTitulo(e.target.value)}
          placeholder="P. ej. Replanteo escaleras" style={{ fontWeight: 600, fontSize: 14 }} />
      </Field>

      <Field label="Descripción / primer seguimiento">
        <TA value={texto} onChange={e => setTexto(e.target.value)}
          placeholder="Qué se ha observado..." style={{ minHeight: isMobile ? 100 : 80, fontSize: 13, lineHeight: 1.6 }} />
      </Field>

      <div style={{ display: 'flex', alignItems: 'center', gap: 6, marginBottom: 13 }}>
        <input type="date" value={fecha||''} onChange={e => setFecha(e.target.value)}
          title="Fecha de este seguimiento"
          style={{ width: 'auto', fontSize: 11, color: '#52524E', fontWeight: 500, padding: '2px 5px', borderRadius: 5, border: '1px solid #E5E4DF' }} />
        <button onClick={() => setEsNueva(v => !v)}
          title={esNueva ? 'Marcado como Nueva — haz clic para desmarcar' : 'Marcar como Nueva (saldrá en blanco y negrita en el PDF)'}
          style={{ fontSize: 9.5, padding: '1px 6px', borderRadius: 4, cursor: 'pointer',
            border: `1px solid ${esNueva ? '#6B6B66' : '#E5E4DF'}`,
            background: esNueva ? '#F2F1ED' : '#fff',
            color: esNueva ? '#6B6B66' : '#C4C3BE', fontWeight: 700, letterSpacing: '.04em' }}>
          N
        </button>
      </div>

      <div style={{ display: 'flex', flexDirection: isMobile ? 'column' : 'row', gap: isMobile ? 14 : 10, marginBottom: 13 }}>
        <div style={{ flex: 1, minWidth: isMobile ? '100%' : 140 }}>
          <label style={{ display: 'block', fontSize: 12, fontWeight: 500, color: '#52524E', marginBottom: 5 }}>Estado</label>
          <div style={{ display: 'flex', gap: 5 }}>
            {Object.entries(ESTADOS_VO).map(([k, v]) => (
              <button key={k} onClick={() => setEstado(k)}
                style={{ flex: 1, padding: '9px 4px', borderRadius: 7, fontSize: 11.5, fontWeight: estado===k?700:500, cursor: 'pointer',
                  border: `1px solid ${estado===k ? v.color : '#E5E4DF'}`, background: estado===k ? v.bg : '#fff', color: estado===k ? v.color : '#8A8A85' }}>
                {v.label}
              </button>
            ))}
          </div>
        </div>
        <div style={{ flex: 1, minWidth: isMobile ? '100%' : 140 }}>
          <label style={{ display: 'block', fontSize: 12, fontWeight: 500, color: '#52524E', marginBottom: 5 }}>Responsable</label>
          <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap', alignItems: 'center' }}>
            {respLista.map(r => {
              const actiu = resp.includes(r);
              return (
                <button key={r} onClick={() => setResp(actiu ? resp.filter(x=>x!==r) : [...resp, r])}
                  style={{ padding: '6px 10px', borderRadius: 6, fontSize: 11, fontWeight: actiu?700:500, cursor: 'pointer',
                    border: `1px solid ${actiu?'#18180F':'#E5E4DF'}`, background: actiu?'#18180F':'#fff', color: actiu?'#fff':'#8A8A85' }}>
                  {r}
                </button>
              );
            })}
            <button onClick={() => setOpenResp(true)} title="Añadir, editar o eliminar responsables de esta obra"
              style={{ marginLeft: 'auto', background: 'none', border: 'none', cursor: 'pointer', color: '#9B9B97', fontSize: 14, padding: '2px 5px', flexShrink: 0 }}>⚙️</button>
          </div>
        </div>
      </div>
      {openResp && (
        <ModalResponsables activos={resp} lista={respLista}
          onChange={setResp} onAdd={onAddResp} onEdit={onEditResp} onDelete={onDeleteResp}
          onClose={() => setOpenResp(false)} />
      )}

      <div>
        <label style={{ display: 'block', fontSize: 12, fontWeight: 500, color: '#52524E', marginBottom: 5 }}>Fotos</label>
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
          {fotos.map(f => (
            <div key={f.id} style={{ position: 'relative', width: 68, height: 51 }}>
              <img src={fotoSrc(f)} alt="" onClick={() => setEditandoFoto(f)}
                style={{ width: '100%', height: '100%', objectFit: 'cover', borderRadius: 6, display: 'block', cursor: 'pointer' }} />
              <button onClick={() => treureFoto(f.id)}
                style={{ position: 'absolute', top: 2, right: 2, background: 'rgba(0,0,0,.55)', color: '#fff', border: 'none', borderRadius: '50%', width: 16, height: 16, cursor: 'pointer', fontSize: 10, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>×</button>
            </div>
          ))}
          <button onClick={afegirFotos} disabled={pujantFoto}
            style={{ width: 68, height: 51, borderRadius: 6, border: '1.5px dashed #E5E4DF', background: '#FAFAF8', cursor: 'pointer', fontSize: 11, color: '#9B9B97', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
            {pujantFoto ? '…' : '+ foto'}
          </button>
        </div>
        {editandoFoto && (
          <EditorFoto foto={editandoFoto} obraId={obraId}
            onSave={fn => { setFotos(prev => prev.map(f => f.id === fn.id ? fn : f)); setEditandoFoto(null); }}
            onClose={() => setEditandoFoto(null)} />
        )}
      </div>
    </Modal>
  );
}
function NuevaEntrada({ onAdd, draftKey }) {
  const isMobile = useIsMobile();
  const [open, setOpen] = useState(false);
  const [txt, setTxt, clearTxt] = useDraftState(draftKey ? `voNovaEntrada:${draftKey}` : null, '');
  if (!open) return (
    <button onClick={() => setOpen(true)}
      style={{ display: 'flex', alignItems: 'center', gap: 7, width: '100%', marginBottom: 12, padding: '9px 11px', fontSize: 12.5, color: '#6B6B66', background: '#FAFAF8', border: '1.5px dashed #E5E4DF', borderRadius: 8, cursor: 'pointer' }}>
      <span style={{ fontSize: 14, color: '#C5C4BE', lineHeight: 1 }}>+</span>
      Añadir seguimiento de esta visita
    </button>
  );
  return (
    <div className="fade" style={{ display: 'flex', gap: 10, marginBottom: 12 }}>
      <div style={{ width: 3, borderRadius: 2, background: '#D8D7D1', flexShrink: 0 }} />
      <div style={{ flex: 1 }}>
        <TA autoFocus value={txt} onChange={e => setTxt(e.target.value)}
          placeholder="Qué se ha tratado en esta visita…"
          style={{ minHeight: isMobile ? 120 : 96, fontSize: 13, lineHeight: 1.65, marginBottom: 7 }} />
        <div style={{ display: 'flex', gap: 6 }}>
          <Btn sm primary disabled={!txt.trim()} onClick={() => { onAdd(txt); clearTxt(); setOpen(false); }}>Añadir seguimiento</Btn>
          <Btn sm onClick={() => { clearTxt(); setOpen(false); }}>Cancelar</Btn>
        </div>
      </div>
    </div>
  );
}

// ── Generador PDF Acta VO ────────────────────────────────────────────────────
const TEXTOS_VO = {
  ca: {
    titulo:    n => `ACTA DE VISITA D'OBRA N.\u00ba ${n}`,
    fecha:     'DATA',
    lugar:     'LLOC',
    fase:      'FASE',
    equipo:    'EQUIP T\u00c8CNIC I DADES DE CONTACTE',
    colRol:    'ROL', colEmp: 'EMPRESA', colNom: 'NOM', colEmail: 'EMAIL', colTel: 'TEL.', colAsis: 'ASSISTIT',
    sec0:      'ESTAT DE L\'OBRA (FOTOGRAFIES)',
    colDesc:   'DESCRIPCI\u00d3', colEst: 'Estat', colIni: 'Inici', colFi: 'Fi', colRes: 'Res.',
    nota:      'NOTA: La present acta s\'entendr\u00e0 com a conforme en cas de no manifestar comentaris en el termini de 48 hores despr\u00e9s de la seva difusi\u00f3.',
    conforme:  'Conforme, signatura i data:',
    firmas:    ['PROMOTOR', 'DIRECCI\u00d3 D\'OBRA', 'DIRECCI\u00d3 D\'EXECUCI\u00d3\nCOORD. SEGURETAT', 'CONTRACTISTA'],
    pie:       ['Plaat Arquitectura T\u00e8cnica', 'Barcelona \u2013 Madrid', 'www.plaat.es'],
  },
  es: {
    titulo:    n => `ACTA DE VISITA DE OBRA N.\u00ba ${n}`,
    fecha:     'FECHA',
    lugar:     'LUGAR',
    fase:      'FASE',
    equipo:    'EQUIPO T\u00c9CNICO Y DATOS DE CONTACTO',
    colRol:    'ROL', colEmp: 'EMPRESA', colNom: 'NOMBRE', colEmail: 'EMAIL', colTel: 'TEL.', colAsis: 'ASISTIDO',
    sec0:      'ESTADO DE LA OBRA (FOTOGRAF\u00cdAS)',
    colDesc:   'DESCRIPCI\u00d3N', colEst: 'Estado', colIni: 'Inicio', colFi: 'Fin', colRes: 'Res.',
    nota:      'NOTA: La presente acta se entender\u00e1 como conforme en caso de no manifestar comentarios en el plazo de 48 horas tras su difusi\u00f3n.',
    conforme:  'Conforme, firma y fecha:',
    firmas:    ['PROMOTOR', 'DIRECCI\u00d3N DE OBRA', 'DIRECCI\u00d3N DE EJECUCI\u00d3N\nCOORD. SEGURIDAD', 'CONTRATISTA'],
    pie:       ['Plaat Arquitectura T\u00e9cnica', 'Barcelona \u2013 Madrid', 'www.plaat.es'],
  },
};

async function generarActaVO(obra, vo, idioma = 'ca') {
  if (!window.jspdf) {
    await new Promise((res, rej) => {
      const s = document.createElement('script');
      s.src = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
      s.onload = res; s.onerror = () => rej(new Error('No se pudo cargar jsPDF'));
      document.head.appendChild(s);
    });
  }
  const { jsPDF } = window.jspdf;
  const T = TEXTOS_VO[idioma] || TEXTOS_VO.ca;
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
  const PW = 210, PH = 297, M = 14, CW = PW - M * 2;
  const LW = 0.25; // line width uniforme para todos los bordes
  const NEGRO = [0,0,0], GRIS = [217,217,217], GRIS_H = [232,232,228];
  const C_P = [255,235,200], C_R = [200,240,200], C_I = [210,228,255];
  const num = String(vo.num).padStart(2,'0');
  const fecha = new Date().toLocaleDateString('es-ES');
  let y = 0;

  // ── Helpers ─────────────────────────────────────────────────────────────────
  function setLW() { doc.setLineWidth(LW); doc.setDrawColor(...NEGRO); }
  function rectF(x,yy,w,h,fill) { if(fill){ doc.setFillColor(...fill); doc.rect(x,yy,w,h,'F'); } setLW(); doc.rect(x,yy,w,h); }
  // Texto envuelto con padding y alineación
  function wText(x, yy, w, h, txt, opts={}) {
    if (txt===null || txt===undefined || txt==='') return;
    const sz = opts.size||8; const bold = opts.bold||false; const center = opts.center||false;
    doc.setFont('helvetica', bold ? 'bold':'normal'); doc.setFontSize(sz); doc.setTextColor(0,0,0);
    const ll = doc.splitTextToSize(String(txt), w - 3.5);
    if (center) {
      const bh = ll.length*(sz*0.352645+0.5);
      let ty = yy + h/2 - bh/2 + sz*0.352645;
      ll.forEach(l => { doc.text(l, x+w/2, ty, {align:'center'}); ty += sz*0.352645+0.5; });
    } else {
      let ty = yy + 3 + sz*0.352645;
      ll.forEach(l => { doc.text(l, x+2, ty); ty += sz*0.352645+0.5; });
    }
  }
  // Calcula altura necesaria para un texto en ancho w (fuente activa)
  function calcH(txt, w, sz) {
    if (!txt) return 0;
    doc.setFontSize(sz||8);
    return doc.splitTextToSize(String(txt), w-3.5).length * ((sz||8)*0.352645+0.5);
  }
  function rowH(pairs, minH=7) { // pairs = [{txt,w,sz}]
    return Math.max(minH, Math.max(...pairs.map(p=>calcH(p.txt,p.w,p.sz||8)))+4);
  }
  function checkbox(cx, yy, h, checked) {
    const s=4, x=cx-s/2, y2=yy+h/2-s/2;
    setLW(); doc.rect(x,y2,s,s);
    if (checked) { doc.setLineWidth(0.5); doc.line(x+0.7,y2+s/2,x+s*0.4,y2+s*0.85); doc.line(x+s*0.4,y2+s*0.85,x+s-0.5,y2+0.5); setLW(); }
  }
  function checkPage(h) { if (y+h > PH-18) { doc.addPage(); cabecera(); pie(); y=20; } }
  function cabecera() {
    doc.setFont('helvetica','bold'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
    doc.text(T.titulo(num), M, 10);
    doc.setFontSize(22); doc.text('Plaat.', PW-M, 12, {align:'right'});
  }
  function pie() {
    doc.setFont('helvetica','normal'); doc.setFontSize(7); doc.setTextColor(0,0,0);
    doc.text(T.pie[0], M, PH-8); doc.text(T.pie[1], PW/2, PH-8, {align:'center'}); doc.text(T.pie[2], PW-M, PH-8, {align:'right'});
  }

  cabecera(); pie(); y=18;

  // ── 1. Título ────────────────────────────────────────────────────────────
  rectF(M, y, CW, 9, GRIS);
  doc.setFont('helvetica','bold'); doc.setFontSize(12); doc.setTextColor(0,0,0);
  doc.text(T.titulo(num), M+3, y+6.2);
  y += 9;

  // Fecha / Lugar / Fase
  [[ T.fecha, fecha], [T.lugar, vo.lugar||'Obra'], [T.fase, vo.fase||'']].forEach(([k,v]) => {
    const h = Math.max(8, calcH(v, CW-42)+4);
    checkPage(h); rectF(M,y,42,h,GRIS); rectF(M+42,y,CW-42,h,null);
    wText(M,y,42,h,k,{bold:true,size:9}); wText(M+42,y,CW-42,h,v,{size:9});
    y+=h;
  });
  y+=5;

  // ── 2. Equipo técnico ────────────────────────────────────────────────────
  // Cabecera equipo (sin fila extra de columnas negras — solo título)
  checkPage(10);
  rectF(M,y,CW,8,GRIS);
  doc.setFont('helvetica','bold'); doc.setFontSize(9); doc.setTextColor(0,0,0);
  doc.text(T.equipo, M+2, y+5.3); y+=8;

  // Anchos: Rol 38 | Empresa 26 | Nombre 28 | Email 44 | Tel 24 | Asist 22 = 182
  const eW=[38,26,28,44,24,22]; const ex=[M]; eW.forEach((w,i)=>ex.push(ex[i]+w));
  // Cabecera columnas (fila con fondo gris claro)
  checkPage(6);
  [T.colRol,T.colEmp,T.colNom,T.colEmail,T.colTel,T.colAsis].forEach((t,i)=>{
    rectF(ex[i],y,eW[i],6,GRIS_H);
    doc.setFont('helvetica','bold'); doc.setFontSize(6.5); doc.setTextColor(80,80,75);
    doc.text(t, ex[i]+eW[i]/2, y+4, {align:'center'});
  }); y+=6;

  (vo.equipo||[]).forEach(rol=>{
    const ps=(rol.personas&&rol.personas.length)?rol.personas:[{empresa:'',nombre:'',email:'',tel:'',asistio:false}];
    const rowHs=ps.map(p=>rowH([{txt:p.nombre,w:eW[2]},{txt:p.email,w:eW[3]},{txt:p.tel,w:eW[4]}],7));
    const rolH=rowHs.reduce((a,b)=>a+b,0);
    checkPage(rolH);
    rectF(ex[0],y,eW[0],rolH,GRIS); wText(ex[0],y,eW[0],rolH,rol.nombre||'',{bold:true,size:7.5,center:true});
    // Empresa: span hasta que cambie
    let py=y, gi=0;
    while(gi<ps.length){
      let gj=gi;
      while(gj+1<ps.length&&(ps[gj+1].empresa||'')===(ps[gi].empresa||''))gj++;
      const gh=rowHs.slice(gi,gj+1).reduce((a,b)=>a+b,0);
      rectF(ex[1],py,eW[1],gh,null); wText(ex[1],py,eW[1],gh,ps[gi].empresa||'',{size:7.5,center:true});
      py+=gh; gi=gj+1;
    }
    py=y;
    ps.forEach((p,pi)=>{
      const rh=rowHs[pi];
      rectF(ex[2],py,eW[2],rh,null); wText(ex[2],py,eW[2],rh,p.nombre||'',{size:7.5});
      rectF(ex[3],py,eW[3],rh,null); wText(ex[3],py,eW[3],rh,p.email||'',{size:7.5});
      rectF(ex[4],py,eW[4],rh,null); wText(ex[4],py,eW[4],rh,p.tel||'',{size:7.5});
      rectF(ex[5],py,eW[5],rh,null); checkbox(ex[5]+eW[5]/2,py,rh,!!p.asistio);
      py+=rh;
    });
    y+=rolH;
  }); y+=6;

  // ── 3. Sección 0: Estado de la obra ────────────────────────────────────
  const eo=vo.estadoObra||{};
  if(eo.descripcion||(eo.fotos||[]).length>0){
    checkPage(14);
    rectF(M,y,16,8,GRIS); rectF(M+16,y,CW-16,8,GRIS);
    doc.setFont('helvetica','bold'); doc.setFontSize(9); doc.setTextColor(0,0,0);
    doc.text('0',M+8,y+5.3,{align:'center'}); doc.text(T.sec0,M+19,y+5.3);
    y+=8;
    if(eo.descripcion){
      doc.setFontSize(8.5); const dl=doc.splitTextToSize(eo.descripcion,CW-4);
      const dh=Math.max(10,dl.length*4.2+5); checkPage(dh);
      rectF(M,y,CW,dh,null);
      doc.setFont('helvetica','normal');
      // Text justificat: cada línia excepte l'última s'estira fins a CW-4
      dl.forEach((l, li) => {
        const isLast = li === dl.length - 1;
        if (isLast || l.trim() === '') {
          doc.text(l, M+2, y+5 + li*(8.5*0.3528+0.5));
        } else {
          const words = l.split(' ');
          if (words.length <= 1) { doc.text(l, M+2, y+5 + li*(8.5*0.3528+0.5)); }
          else {
            const totalW = CW-6;
            const lineW = doc.getTextWidth(l);
            const spaceExtra = (totalW - lineW) / (words.length - 1);
            let cx = M+2;
            words.forEach((w, wi) => {
              doc.text(w, cx, y+5 + li*(8.5*0.3528+0.5));
              cx += doc.getTextWidth(w) + doc.getTextWidth(' ') + spaceExtra;
            });
          }
        }
      });
      y+=dh+2;
    }
    const fotos=eo.fotos||[], fW=(CW-4)/2;
    for(let fi=0;fi<fotos.length;fi+=2){
      const pair=[fotos[fi],fotos[fi+1]].filter(Boolean);
      const dims=pair.map(f=>{try{const pr=doc.getImageProperties(f.url||f.data);const r=pr.height/pr.width;const h=Math.min(fW*r,72);return{w:h/r,h};}catch(e){return{w:fW,h:56};}});
      const rh=Math.max(...dims.map(d=>d.h)); checkPage(rh+4);
      pair.forEach((f,pi)=>doc.addImage(f.url||f.data,'JPEG',M+pi*(fW+4),y,dims[pi].w,dims[pi].h));
      y+=rh+4;
    } y+=4;
  }

  // ── 4. Secciones de temas ────────────────────────────────────────────────
  // Anchos: Núm 16 | Desc variable | Estado 16 | Inicio 18 | Fin 18 | Res 14
  const cN=16, cE=16, cIn=18, cFi=18, cR=14, cD=CW-cN-cE-cIn-cFi-cR;
  const cx=[M,M+cN,M+cN+cD,M+cN+cD+cE,M+cN+cD+cE+cIn,M+cN+cD+cE+cIn+cFi];

  (vo.secciones||[]).forEach(sec=>{
    const activos=(sec.temas||[]).filter(t=>!(t.resuelto&&t.resueltoEnActa&&t.resueltoEnActa<vo.num));
    if(!activos.length) return;
    checkPage(18);
    // Fila cabecera sección: Núm | Título (span todo ancho restante)
    rectF(M,y,cN,8,GRIS); rectF(M+cN,y,CW-cN,8,GRIS);
    doc.setFont('helvetica','bold'); doc.setFontSize(9); doc.setTextColor(0,0,0);
    doc.text(sec.codigo,M+cN/2,y+5.3,{align:'center'}); doc.text(sec.titulo,M+cN+2,y+5.3);
    y+=8;
    // Sub-cabecera: celdas individuales para cada columna
    const subH=6;
    rectF(M,y,cN,subH,GRIS_H);
    rectF(M+cN,y,cD,subH,GRIS_H);   doc.setFont('helvetica','bold'); doc.setFontSize(7); doc.setTextColor(0,0,0); doc.text(T.colDesc,M+cN+cD/2,y+4,{align:'center'});
    rectF(M+cN+cD,y,cE,subH,GRIS_H);   doc.text(T.colEst, M+cN+cD+cE/2, y+4,{align:'center'});
    rectF(M+cN+cD+cE,y,cIn,subH,GRIS_H); doc.text(T.colIni, M+cN+cD+cE+cIn/2,y+4,{align:'center'});
    rectF(M+cN+cD+cE+cIn,y,cFi,subH,GRIS_H); doc.text(T.colFi, M+cN+cD+cE+cIn+cFi/2,y+4,{align:'center'});
    rectF(M+cN+cD+cE+cIn+cFi,y,cR,subH,GRIS_H); doc.text(T.colRes,M+cN+cD+cE+cIn+cFi+cR/2,y+4,{align:'center'});
    y+=subH;

    activos.forEach(t=>{
      const fW2=(cD-5)/2;
      const ed=t.entradas.map(en=>{
        const esNueva=en.actaNum===vo.num;
        const estado=esNueva?'N':(en.estado||'P');
        const fill=esNueva?null:(estado==='R'?C_R:estado==='I'?C_I:C_P);
        doc.setFontSize(8); const lines=doc.splitTextToSize(en.texto||'',cD-3.5);
        const textH=lines.length*(8*0.352645+0.5)+4;
        const fotos=en.fotos||[]; const fotoRows=[]; let fotosH=0;
        for(let i=0;i<fotos.length;i+=2){
          const pair=[fotos[i],fotos[i+1]].filter(Boolean);
          const dims=pair.map(f=>{try{const pr=doc.getImageProperties(f.url||f.data);const r=pr.height/pr.width;const h=Math.min(fW2*r,38);return{w:h/r,h};}catch(e){return{w:fW2,h:30};}});
          const rh=Math.max(...dims.map(d=>d.h));
          fotoRows.push({pair,dims,rh}); fotosH+=rh+2;
        }
        const h=Math.max(7,textH+(fotosH>0?fotosH+2:0));
        return{en,esNueva,estado,fill,lines,textH,fotoRows,h};
      });
      const temaH=ed.reduce((a,e)=>a+e.h,0);
      checkPage(temaH);

      // Fondo color por entrada
      let ey=y;
      ed.forEach(e=>{if(e.fill){doc.setFillColor(...e.fill);doc.rect(M+cN,ey,CW-cN,e.h,'F');}ey+=e.h;});

      // Num centrado en el bloque del tema
      doc.setFont('helvetica','bold'); doc.setFontSize(8); doc.setTextColor(0,0,0);
      doc.text(t.num,M+cN/2,y+ed[0].h/2+1.2,{align:'center'});

      ey=y;
      ed.forEach(e=>{
        const bold=e.esNueva;
        doc.setFont('helvetica',bold?'bold':'normal'); doc.setFontSize(8); doc.setTextColor(0,0,0);
        let ty=ey+3+8*0.352645;
        e.lines.forEach(l=>{doc.text(l,M+cN+2,ty);ty+=8*0.352645+0.5;});
        let fy=ey+e.textH;
        e.fotoRows.forEach(row=>{row.pair.forEach((f,pi)=>{const src=f.url||f.data;if(src)try{doc.addImage(src,'JPEG',M+cN+2+pi*(fW2+1),fy,row.dims[pi].w,row.dims[pi].h);}catch(e){}});fy+=row.rh+2;});
        const midY=ey+Math.min(e.h,e.textH)/2+1.2;
        doc.setFont('helvetica','bold'); doc.setFontSize(8);
        doc.text(e.estado,M+cN+cD+cE/2,midY,{align:'center'});
        const isR=e.en.estado==='R'&&!e.esNueva;
        doc.setFont('helvetica',bold?'bold':'normal'); doc.setFontSize(7.5);
        doc.text(isR?'':fmtFechaCorta(e.en.fecha),M+cN+cD+cE+cIn/2,midY,{align:'center'});
        doc.text(isR?fmtFechaCorta(e.en.fin||e.en.fecha):'',M+cN+cD+cE+cIn+cFi/2,midY,{align:'center'});
        doc.setFont('helvetica','bold'); doc.setFontSize(8);
        doc.text(e.en.resp||'',M+cN+cD+cE+cIn+cFi+cR/2,midY,{align:'center'});
        ey+=e.h;
      });

      // Bordes del tema: solo exteriores + líneas verticales de columnas (sin horizontales intermedias)
      setLW();
      cx.forEach(x=>doc.line(x,y,x,y+temaH));
      doc.line(M+CW,y,M+CW,y+temaH);
      doc.line(M,y,M+CW,y); doc.line(M,y+temaH,M+CW,y+temaH);
      y+=temaH;
    }); y+=5;
  });

  // ── 5. NOTA + Firmas ──────────────────────────────────────────────────────
  checkPage(36); y+=4;
  doc.setFont('helvetica','italic'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
  const notaL=doc.splitTextToSize(T.nota,CW); doc.text(notaL,M,y); y+=notaL.length*4.2+4;
  doc.setFont('helvetica','normal'); doc.text(T.conforme,M,y); y+=8;
  const fw=CW/4;
  T.firmas.forEach((f,i)=>{
    setLW(); doc.rect(M+i*fw,y,fw,26);
    doc.setFont('helvetica','bold'); doc.setFontSize(7); doc.setTextColor(0,0,0);
    doc.text(doc.splitTextToSize(f,fw-4),M+i*fw+2,y+4.5);
  });

  const total=doc.getNumberOfPages();
  for(let p=1;p<=total;p++){doc.setPage(p);pie();}

  // Nom del fitxer: NomObra_ActaVO_XX_CA/ES.pdf
  const nomObra = (obra.nombre||'Obra').replace(/[^a-zA-Z0-9À-ÿ\s\-_]/g,'').trim().replace(/\s+/g,'_');
  const numStr = String(vo.num).padStart(2,'0');
  const langStr = idioma === 'ca' ? 'CA' : 'ES';
  const fileName = `${nomObra}_ActaVO_${numStr}_${langStr}.pdf`;

  const pdfBlob = doc.output('blob');
  const url = URL.createObjectURL(pdfBlob);

  // Intentar descàrrega amb nom (funciona a Chrome/Firefox/Edge)
  // iOS Safari no suporta a.download — obre en nova pestanya com a fallback
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  if (typeof a.download !== 'undefined') {
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  } else {
    window.open(url, '_blank');
  }
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}


function fmtFechaCorta(iso) {
  if (!iso) return '';
  const d = new Date(iso);
  return `${String(d.getDate()).padStart(2,'0')}/${String(d.getMonth()+1).padStart(2,'0')}/${String(d.getFullYear()).slice(2)}`;
}

// Justifica UNA línia (ja retallada amb splitTextToSize) perquè ocupi exactament `totalWidth`,
// com un processador de textos de veritat: primer estira els espais entre paraules (fins a un
// màxim raonable, per no obrir forats grans) i, si encara falta ample per omplir, reparteix la
// resta com a un lleuger espaiat entre lletres (tracking) de tota la línia. Així cap línia
// justificada es queda curta — ni es veuen buits enormes entre paraules quan n'hi ha poques.
function justificarLinia(doc, line, x, ty, totalWidth, isLast, opts = {}) {
  const trimmed = (line || '').trim();
  const words = trimmed.split(/\s+/).filter(Boolean);
  if (isLast || words.length <= 1 || !words.length) { doc.text(line, x, ty, opts); return; }

  const spaceW = doc.getTextWidth(' ');
  const MAX_WORD_EXTRA = spaceW * 0.5; // com a molt, mig espai extra entre paraules
  const lineW = doc.getTextWidth(words.join(' '));
  const totalExtra = totalWidth - lineW;
  if (totalExtra <= 0.01) { doc.text(words.join(' '), x, ty, opts); return; }

  const numGaps = words.length - 1;
  const extraPerGap = Math.min(MAX_WORD_EXTRA, totalExtra / numGaps);

  let cx = x;
  words.forEach((w, wi) => {
    doc.text(w, cx, ty, opts);
    cx += doc.getTextWidth(w) + (wi < numGaps ? spaceW + extraPerGap : 0);
  });
}

// Dibuixa un array de línies (ja embolicades amb splitTextToSize) justificant-les totes
// excepte l'última — vegeu justificarLinia() per l'algorisme.
function dibuixarLiniesJustificades(doc, lines, x, yStart, lineHeight, totalWidth, opts = {}) {
  lines.forEach((line, i) => {
    justificarLinia(doc, line, x, yStart + i * lineHeight, totalWidth, i === lines.length - 1, opts);
  });
}

// Logo Plaat comprimit (PNG escala de grisos, 515×152px, ~10KB) — compartit entre tots els
// generadors de PDF amb format brandbook (Acta VO, Informe de control de formigó...).
const PLAAT_LOGO_B64 = 'iVBORw0KGgoAAAANSUhEUgAAAgMAAACYCAAAAABcjrUiAAAdLUlEQVR42u1deYCUxZV/71X1wDAMAwIDcgsoihjucHjifQSDhBBdgzF47MYVNcYjyq5BsxqMurreRo0r6w1oCEHiAYiCCkiAhAAigsCAnMMxwDB8VfX2j0Hoqu6Z/q5hepiuv5im+3tf1fvVu+sVMhzRwbhr0C48TFSo3tMYITdqccgjTtGUlFl/t84xod5hABKYLAd0IseE+ocBZuCkPzjHhFoelFuCHAZyS5DDQG4JcvZAKHWcc+aOKgyEY6dhBkTMYeGowMDe4IJAJORBFWIMUg4HdR4DffYE9u0SDfMLW7Zvf0LXTo0IQEMOBnUcA2srQv9WtD351DP6FABozJmWdRkDDQ6EsQgREFivWzcdOpw5/NzGYHIORt0dWFgW/reIqBmg48iru/tFAeOOLjusWHH/+bmckZ+FM7ZPH+OaUaTX0opJ0tqHev/kcyKVi/rW5GYV1ohz20TOFxgDRAfemnjF2O6gRY5XNSQFcOPX4vAeQ929eXzSM46ckTFI5rUpt9/ZUMkcu2pkaPn6bdYHk35kYttw8ZhyrFnsHTfoM6lz+qCmjHdK4KEhY3XEYnuWRrn4zEcFmhy7asgm5OQB2YgBYEXq1p9VUA4EdW3EKVMMJCZcWEo6t6r1FwPAnvzo/G9FThLUMVPD/cCX51mlRlJy4SUfHmNyQcM6jQG/klygSbffVWLRsA8SuchfHcYA8q0n6up2Mao9qvTbktUbNAChSZUGXuKT0a/m4gR1GgNX9PPzs/I1C2fMWgcgdBoQvNb7tlzEsC7rgp0qM/8Q87t3H1U26+UpGlJ9QSV/fdrAHAjqsF8gZOYhiI3ShZdOXjAKU0OWzHp0OeQChke7b4gkBWvTe8LcU3VKVaGWy+/POYj1Ij6AgoweNPs+YPchmh7+MhcvrA8YAAASmv5z2jGuPmCsGIs5ZVA/MAAgQF00q53rTmp6Z6HIxYzrCQYApfreB63dyCCZ3+XWtt5gAECqE/+U7xiGGqeuzJmF9QcDIL0BzzjagMWBFyGHgfqDAUh4P7vKCQoZeKNc5szC+oMBEOa/W9kmgRHrPsoJgvqEATLN73NyhYjv5Fa3PmEAhPn5iY4g4BkVIqcM6hEG0CR+aQsCg2uW5ZRBfcIACB7ZQqP9ydxc4ii+wdmPATRNh4MTMv7siPUrYaOVUlobYyr/ZfjIUjY1TZl31Nwc4iv44eF/MLZ3uJTpCBSVGQOU5gQm65puj8FsQKRpxVIjjTnwi5qTBLFhgHBgy63JiSKGb7YWc03vQpZEAGUbvilZv3XHvj0GGhYUtWjXsXO7phLAGKL0P3PfPRRlJIAdG9auK9m+c+9e4PyCZs07dujcvqCaxhyulEhfaZMiS3TeP2fap3eM1hnYUQsYQFPUb3ry2QLG3euLjahRCSAFwOr58xat+tbhKhZ363/agGMpPTMw6lsZFgLM8vmfL1m91V38NicNOL1/MwCdjsH+VG9qYc/ay53DO42EyD45AIb6T7eWm/S6vjWIAA2C9Lzp7y+pAAAgOmQ3IQDrzZs/fqRo0CVDOwJoBwWMazdYXiuf0jiIzmJDBOWfTp2xzAAcLMZPolxS8gEUn3rZBcXAqTtg2U6LMvXKS7eSiyuSX4epbPYftlhigOHvzb3qQBBsSoUOAmey4lBD8UQb+RIeZ8/9luHSZsmmooD+zkk6n9QM84pxpwAACClS9jqikAIACke+a9iZkcdjnG/PCzJnxcwLf9X5IOUUewBJSAKAlqPnMBv7uZpPd3bgWtapK7Tv2Oi2e5ApxVkEfpx74HRLjWkBEDDj2WnlgMKwTutJaQAkKHvrrf5jrpBslzoJlCqJa0GEgBbCTHl6BgNRFZQZAJBg6x//ePZNPxSOEEpgUlkFcl56ygm0BT+SdiMt1b9yoCnFeNYMobihQ7q0hixBTTT97HMnlUtiVY0vxlqjoAVXfX8SknIYFe4QL2sBbw4c/iFLMhkp48xhQ2YK1NUQ5qo8Dkc0pLZ4ybS3oZYwUNTY+WhPjQQINIovhl48iwQqk5lphsSiH1+yRLKJhfIHgy9fQAL8UGZBH50zar0w2R4pi/NkYCLf4jnDnhoRAmLnrYP/QsL47HdhNIl3Bz7Akc9DsxElo87/TJDx+SRtBL7S90VCXX8wkNeo5uObBsT0/o96wgRYV6PF/rHnrhIqohCgCf1eoVTVXN1vWG699ifbI1KuSxgwqsYxoEndfvEqGXRnaZSzBk+N1ClHiZ0//dlmaQKqFIXyrUELpKovGPD2u4Ih7rdVYu25D4fpgsdKbL300QiqWcmFp74qMDgvWcmvznozq0EQJwb277V2PjqxhxggIOee+nHgrfidBKFbbxdhG/koOfHMZSHliKJ9lz+RzSCIMWeEpa4N2CRebaDk5FHlVetWRKiM2HDaW5IMyod3P6dDpXOU/J9bwA9lhrSU8abdY7P3PH6MGIAtnnO4qEXMUuCla6qy7pHQWIIeBRiHHawSf6BnVIg4u5b3jqvKCiVMQ9m4SyP+I+/2rAVBnBj4CiwOMbSLFwIvXEdpW9+hMEYDyOKWxUWJoj1e2fYtW/coAJBsGwBe4tlj7lchKI+7N70eIDIGAPKKW7Vskte4zNu9bcvWcgUAjsJiI+845hrlV/Gmux2E3WhM9bGa2sEAwGKbNkP7GGNESr55XVqbjlAraNFvcN/j2xQcYvaWdf+cP2+ZArB558kHOl6/Xwal/Lv0EBCgDbT9/qDenY/N/+6zik1rl8yfv1IBUvLLshbXdzjvgE8juYJ15h1X/f9yrWCAwC5zQJOIEQNazhhFaSBAYKDVJcMHNq/UvMwAQJho23bQtbDs/XfmKrCAo8W/9xgcFAIv3p0OAsJoOO6HP+jf5DBlRGrQseMZ4C15709faIsyM1+xoJMvIQAN/lLhKFWd9/rjyec3yTwwxKtWqnQPYu3HlTc0vKnQYjlBh/LUlGDIvKHmL49JMysUAH2e28rM2lP68HOMVp7HzLz4l63sQg2CTtu8MRb0EeZXM2fFM9J1CScCOPuNMmZWKZQVM/Pc0Y1tygIGe96ZyR8h5K9LzRumH09bryzgXY5vxIYBz7xhp44FnJdmguEwYHRZjzQlGQKgz0TNrFTaR2jPMG++rxiSu/tKuJzv8I8BzWtbpmkOLADO+ZCZvbSUjfaY+etfFlgFLBLu5XN8YUArZ+xXjzgYmKQqVHXD1AYGFI9wywfGppYPhMSAx/+SqrVQQMsnvMpSgipZ6DFvuBGT34zg7jMtkVIdBoxSg1PBhwSd32Q21VJWzMtHJosCpLx7uyZT9i8HPH7UwcDbYcs8ahADxmy0VQEImJbmUaEwoPjFVAgQwvC1nPFtjcc8u2dy682Uqo9qMODxr9NQBrihlHUmytpjfrt9NRZXtmAgrjihxpfLrDOmqJt+P6YopKE1t6TEBYSRj03uoCCTu4+S1Rmf/kIffheW5N8SnfOgTKXc7M2nminKRJmk0ZfNH6YOww9lVvbujAkDTHuftn13wkEtTDxTZvxFmdvaRuji927Wxo9bg1I3evo5cfgonDK+Ce+/nl1nROqT54xUvgqwSKjW7/ynPiR5ODuv+4kJA5qeWu/UP/HQmI6aafHae25jG6G7fjxECZ9vL1hdP7UweBdlQ+OXu500pDp1dnfld0NLo+97HrP8buCYpLXYON6BgCq4FEQ8UmD3nalS4PgPugWIvaL0LpwWGASGvv49pUDg7Peaa/+UidS1r1N2XwocEwbwph02nwjPa6tjmbmhR0qczUi6w/udgoXfE97pf2kYcD8yji0nG31Cff9PBYEOTaD0Rr5sBB7tGPDkC5Md04n5+nhe0NCGxxyDEKHwz52CZmAS3hmvmkBJQy0WTHRqUUl3mlKoKSjlKx9R4ijHgEp8fqOjsIl7nMcxqYJHdtubEYWZ0DN4Ei7hDX8gUBdlhHuN21cjf3Lr4J2YE96t12RzJ/cYMKDkyssqnDwt8m0ylkpKps1/dCrHSN0xLMySSnXX0AD7UdPf/uoIINKP9wmzo6V+qqeioxgDSn55/ibHdCJzwuXxiAGNz++y25kI3e/+UF3Rkfj54iDu6qOO1Bd6xLWh9jNig5fzstcujIoBo+WnZ611HSjk+xrEYhGy2Pe8HXdASDwvw60n6VaP+Q6KGbH+bVsAITd/MmRMjVTPsZqOTgywIvHM2ZsoxXs/faSJRQEanL7OljGkx/QKK1elvuI8vyLEwCv7bAFE5oFWYRkp9J3dsvaWpyjvZRTK1SNuSLnSECHxREyCD+FFe8+Taf0f4Q+0I/zeb9NEoSbYMS6he18T+mYOhAa/y9pLnsJigI0yJLf/tu/k1KtNhR7bMx7JZ2jtR+wI5DubhQ9Bk+71Y38CSuNnK2xsM/xWhA/4CT1scLbe7ZKyIMbHCR4GIiRY/srLG9LcaCTU4LiUn6Ep5VZVNpl210YxNpHvmujLX2F4y76mR+gBl0TqqIF3DYU6goFG5Kvobf+Kj6Z9fADSVNuSaf6qjClbRPBnuzKO1L81juJqkz7loqk+av1ZHpjupjt+BVE0ujAX9lianRd7pKzn4oSXAe3lpVtWrfjnGgCQaZriIMJrnWKSekwbP7c4gapwdESfk/99qg9GGLFotaXjSHceGo2ykf86pk5gwMANvn/JJs1+QqGeOz+uoJgRn+y1dI1QPzg2Gr4IhnRdlZkVDB+yo4RGNYw2LQEj7i7LyttdKHUfZxxCSkGg0pVbI6nx18cWF2WYZVthBkZFXETUeSN8GMIEM+0iaS1/EtGPRt36AshK9zDlpXzUHmmlqjiAjajH3xlfaFyYz2xVYNqegRGXEWFY5lPLTDsWW5SJ+54UteaKefjRGCNyecbm8RghYLBkpbUbBZxXEDX8KKB354zcNLC0lOzzs5dC1PyHwLMaazzKMSB14cQxKs7Ta//Yb3GC4UKOrFB13hkZZ83wN/s7Gs+NXAyE5ti+WakM4nsnIvW92SPizJEyLLGLwHX+IKToTz3Lx0msRfbcuN0p0ZfKwOlwNMsBlMb865zeOs40OcI/nL+7tY9eCE3QT2QSyQKWO60U+uVHF+MIA4GPWgygZNVtyrOF8bamJVhlrRlB7xjaOyF0bpthOzLuWWcbo9AvBu4h9GiYjQZBHBggyarongWXao5V2zHuKXFidb3jwKtpeHwmDMDGbY4U7x2DFEdo2x6ORgygIKOajFl0b6GOuXCSYUupw4mT4lhCA90yYuBblWyMopFd4sCAkZ2yEQOR9DcisdbQ+crRnUBT3Fkxhq0H0OZEx3iWsGtGyiUOoZZtY0Efdf3gaMEAAiAiGMMGWgy5/IIC0FgTedHNdmMTaNYqDk4gtM+o3DfZx+j1sQXxZP87ZKFJGA4DfLAPRsNug887vQWAoppAAIOtlJFbNo7nya0zYmCb83cxxGPuHpuNjkE4XZDXpGmrLiee0qMTAGigmqqb3mHtRoRmFEc9FkJTMhmSNzucX7SOydltUQfkAJnnB2Su1ssrKCiq/KFCqsHiGLfXXdOYdlHjvP0ZeFVWQ5Sb1gk5cPIpPiW1BkSs2ZMTLgYKY9qNjTJgAKDc4VWTmGbUoE5gYJ/xk6BHwCNwcMZzeRfTc/MyzjCl50BM6MsXOvtKCFKbbBBnTV4DU23RmKzNTHR314gEgjpSP5AblTLbHhVH82TrFAbiqsbL1L6cU7ROPBhg2G+ysJosqzHQ2FnBspg4sS8jS0UNyYEKzsmBYMPdjWUxRdv3HMj0jSYOpV0xzWgXYA4DAb1pe+yMZQUZdmYwztnxBRm2x0R5Sw4DAb2C5mBXkpV68WjTTRmn3dz5e3NMvNuUw0DA0dLBwNad8dgDazNyotj5xWZDsaBvTc4vCCgHisk6s4Zl38YTIvgqI+W2Dvo27YxnsVdlY5wwqzHQygrNMPHqOJaQnGLBdKOt0/hi5/oYKDN5X+cwEHA0O9ZJHP4zFk7sW5nhMQRtCpPrBZj4yzgow/qSHAaCyQEtjnMuTl0Ug0nF8NXGjKZl83YO+hbFwDwDfz8gchgIyK3uDgYWe9HX0MDnnOEpqEVXh/L8WFbqUzjazxnFP3rZphl+szL6dkT4yAf6elrcMrB4R3THQMBsyMUJg77b96xT4iz0x5GvL2ex7+OMiQeEftZ3mEoXRs5WGFyzBEwOAwF37AntrEQ2w/TIXf4Mf7qRMmOgV0NjX840PfIWNvx+hczJgaBGYcO+jkievSWyQYCTMk+auP1JDuV3I7ccJpwER/P9BTVlFJ5tm2Zi9/SIR8BZlE3xIZA1nmadbjW0Yl5EyoZWfYImh4HAL3e22/ZsQsQ31jB1k8jMCYTzbcuDYEJELWTglQqRkwOBX45PPNkyCDTOXhrt2CnB0/6+dlpzyyDQMGl7pI5SLPa9lJUWYbb7hpoutt9Q6Ccx2gM/mUs+QIS66VnW0SmWpRMiSXKNb64T8WEA6w0GEEbYHNP4akm0Bm/3+1s+hpF2yxODT5RHCBEwHXgwzjIyVW8wILhPb6srIIs94yMspRYz3yNfukTAha2sXgGG1rxA4dWQpv/9Mgp43TnvidHFyPKaUo2j7H2r6YXloVnBoO/wKUVRNfmRXVXI+EBpaC4a2nlvJDHQyJGPe+qNHAABVxRZ25Gx4lcYXgw8u1D4BBDCtTbHDW0aFwED92yMpMOKnH2/pf5gAHXxFXaLWC2m/58IJwiMXHO3b0YI03uIcSg/NSfkBT1aznlKRPBn3LI6gHUxWoXZfr4A+aaE3QDb0C3hDGw2cM1u/wKZ4VcpD7hubyiBbrBstImmv1ugXdi0qh5hgMxJI4yjl0uvMmHaFCp5z6wA+1iYC/rbRy+NWHEDhTHIDf3bV5H8QoRWjZKLWgys2ElcXzAAwGOdTvhazr45hGBViUm/lSoQ5+5JEekTHkt4gSl78vevRbvlDaG4DViFTdsXsak3GBDm5KudHiBKPvmw9AIzYu5VwRwKaX5wpnMGW4tfTgoMAi/x2p0RL/pLaYpFMBXrsBwI2mkUeVyR035Ei9tfSAS7Q1wlvvhheUCfmuEhstUuG7pyWkAQeIlpV5GOyDADbgZ10r7wyQejVXLb8SOPgbx8S6pBWYZDP2Ta3uNggI247gkZxCZQ8vMLA8f7he5/rSMIGA4MnxIEfqwSk4ebyAEdhIFWssGI9RPCJk40k5BSCuLvkFnoiIWZrLgGh+GKLsnAQyjcwqb6nyivr3sIFAnGsu831Yr/3LhKuCPMr+JJWm9v44otAnqGjV/KyvDTWJUJj5C/jrXPZdtsH4EkbLNd6xAM0Mz89dsP3//wpJUH/+IjjQFm7mNxg+C9TCuq+G95bv9LFDBiG3vGD0GP+UGwgecPA6z47ZQuHYgwpsIfZeOxdzMkXbRtV0EFwABrvsBu/ydgBKvgIFDMb5zTsFIgn/ayZlUbGFB8kbWpJYzkAxmZOD61YYqE499nH7xQmkuGQzU3nleDAVZ8XSoIBAxY5Isy8z8GQ9XdW4NgwOPnHFko4Fb2uQmSX2n5EAAQUkoBAKcuZVULGPD4RntVSXzIFdpk+NHFqSAQADdsYvZ0tXpEM7/U2lo+gmL0iwGj9vRIbUYkoeE9uzMwwCjD+x8sSH5tRCoOiwHDm5o4tZQCfrqD2VMmCARmHQPyICqRJBTNYlUbGHjWZidi8ZzKC3KUqpIVZlvnVH1OCK0f2smsqloG7THzrCHgCJ77dhQmq4PqMMCalxWmejIEcMKL+6umbLTHzJN6uZRfX5GsiIJggBX/3N0GArpMKK80mJyhqprMfAuUIKHxQtZHHAOav0BXHze4fUlFRpOgII1TKQA6/ddaZtaeMsbmgvKYWb97MdjSWMDpvLupbwyw4ilpxDlKgJOf2MLMyt2IBynvfW2QQ1nCVbycwmNgsaDU6Z9w1+ztvu1xvatzikI5YY/GwjLbEZs5pGavZGXc3825xhoZsEu7hgBAz7avoi+wklN/iKm1WEgaCi8ecVaLSqfn8DwIAGDZn99YAmhFhsi0WtB+2wk7kvxR5Pn9q5mzkk+Okan+PaGG4qE/HtTEpoxIAMB/mzxxFRDYF6X2nJu/vGeSJ4yc/2V7351XtfiX193wKIEBaNGlTXGRdTLOtL8x/RPuGu9GSqUaf+eR9wsUX+32Njxs8S6tcl94/FJa84oEALQc+sjHm62vH1gz5bZ+4uB/J2MmMZu5tJl/OcDs8TiQVVFud/kz8+yNuP/Lt248BQCcXUvQYhXzMhFWDrA2XzdKXQBK92bQLZ27bXhr05TjGYQddx+BTpMp46f/6+xn1ogIgCyq3o5SXa2uo9RgiwEk2Dp1KhR16NShVdMiCd6uHRvWrS4pBwBpjCs2Xj7DSwQMFanf7H0ojSQwgMKUvPEGNO/UvmOrokIBFbtKS9auKfEAQDqXABM3mNwlKGX7CbrzuDtSEh7GADrBTBC6WVoxIKftTMmzGFw7oxbiA+ZAj/Sd7hHEsmr2hccvYhWBHhSp20HIFH8QBTzGngkoB9h4PO6gdkkjDHxRJsK32dNR5AAbZc721WNcQP90csDj0Wmaywq8uRZyRiZxe6jLAKQa/Xaj9DfXs1aMlRFQISoDoaiVm7JH0vffHOLiNRT6N4+b9M3rjS/KxPzGZVGvfEOE/2sX4bQTwVdpwuvMK2sBA8Jc2TfUVKQaNqNTlSvJlZkQrSsTIpxmDfRjd4diBAo15p0iHZqyMHkTR0a/9Y9MmylNwlvsCOVpP99WG7ljFs9KCCcJBs49X4W84lCYxCs3h2WEVMPm9FQiHGWpW07/URwXPwrdZ2rTCNcHpv9l49rAgND9HtIyFAh0m7+OIxPityh1+w+uDM8IqXvMvV6Ho6x6fTIknrs/hTpjZmclw5WRGUh3KRNih1qpIRHqlpu8ULegCQO/+aiX4qACUbC66LMzojBCmILnJh0XivLVn3SL6+5PqXt/OlRxKBQwDEj3KQ+sBb+AmY3iO1JFUwa/4JB5W35/E4AgECIB+Q8eSjUH9gsOv/T2myQEur2LCFq+xN9NKppfcCgR9VQLAEmB/QLNy9IEPLHwm9rBABvNLxYBCgyOAVbMX11NAH43AwmA8xez0RwNA8yKecFQcF+7espXfMOHgslxYICN5vU3NwGgKmFQBQZY86Up+07CKK4lDDAr/nIkAAgpDsWufGKAjce84PIEgMjMDBQCoPsrzF5SvCwsBtgo5pkXAYAkH5QJYNBfkytdYsEAs2Je/etOlZEIQamdWarCgDJ/TzgrhqLhVwaKKHlImnWEMMCKee7VLb4TmUREghLL/K2JVsx/v6kVwKFEaHo2kASAE5/cy8klN4ZLm5M4PGdBC/zPWWvmOaOaZKQsJAAMfI0typqXJZIoCyoIhQE2irlsys+7Hp6nNRI0IH1pluL/gYSVWUjA06xSAm8fHCkMsNbMm978xcDWDQ9TX+q7rkYzb3n+nDwAICnS7EokIQCAzn293Ck6M7w9z/7u50HmrDTz2kcGUjWUpQCA/GF/YYey5qXOd9eGwkDlJuCKRS+MOadbs7xUCPaoojxP8V3JOlQg3MWK8SNlp/D6NOMj1kPPsACAPdtK93iVxHGA//tEDQuAlR9On7f1u2KCg1dvIiAwMwBQr0sv+x6AdhmlPvWsvGH/JoHmrEEALH33rwt3V1pVNmUDAJDXf9iwrgBuRSruncfJeUMxsGHY1WZTmQbWu3buqtjHNhOb9K8y+fjMbfuAABgBNTQYf4sWUMtXq7Dh8DdlsxYIULpk/oLlJe4lVFB4XM/TTzsJgA3Fj2ljJAB8u2jeohXfppwAbtql72mDun6H8JpcPDZVpTGqxq9Y/rs/HSwXyP/B2J5aAKBKSSYecRwkRbGDUjeGCADUxtXfrN64uXRvOQI2KmzVtssJx3cgAFDp10hHn/NByvs3rPn6m01bSvftR8CCotbtuh5/fFsAYJ2Wsns4KDpKGNLV2FdXDgEr3/3k6/IGnU675ORKQfX/G9JzoxtSvssAAAAASUVORK5CYII=';

// ── ACTA VO v2 — FORMAT PLAAT BRANDBOOK 2026 ─────────────────────────────────
async function generarActaVO_v2(obra, vo, idioma = 'ca', opcions = {}) {
  if (!window.jspdf) {
    await new Promise((res, rej) => {
      const s = document.createElement('script');
      s.src = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
      s.onload = res; s.onerror = () => rej(new Error('No es pot carregar jsPDF'));
      document.head.appendChild(s);
    });
  }
  const { jsPDF } = window.jspdf;
  const esCA = idioma === 'ca';

  // ── Textos bilingues ──────────────────────────────────────────────────────
  const T = {
    tipusDoc:    esCA ? 'ACTA DE VISITA D\'OBRA' : 'ACTA DE VISITA DE OBRA',
    acta:        esCA ? 'ACTA' : 'ACTA',
    data:        esCA ? 'DATA' : 'FECHA',
    lloc:        esCA ? 'LLOC' : 'LUGAR',
    fase:        esCA ? 'FASE' : 'FASE',
    equip:       esCA ? 'Equip tècnic i dades de contacte' : 'Equipo técnico y datos de contacto',
    pm:          esCA ? 'PROJECT MANAGER (PM)' : 'PROJECT MANAGER (PM)',
    do:          esCA ? 'DIRECCIÓ D\'OBRA (DO)' : 'DIRECCIÓN DE OBRA (DO)',
    deo:         esCA ? 'DIRECCIÓ D\'EXECUCIÓ (DEO)' : 'DIRECCIÓN DE EJECUCIÓN (DEO)',
    atEst:       esCA ? 'ASSISTÈNCIA TÈCNICA ESTRUCTURES' : 'ASISTENCIA TÉCNICA ESTRUCTURAS',
    atInst:      esCA ? 'ASSISTÈNCIA TÈCNICA INSTAL·LACIONS' : 'ASISTENCIA TÉCNICA INSTALACIONES',
    css:         esCA ? 'COORDINACIÓ DE SEGURETAT (CSS)' : 'COORDINACIÓN DE SEGURIDAD (CSS)',
    ec:          esCA ? 'CONTRACTISTA (EC)' : 'CONTRATISTA (EC)',
    estat0:      esCA ? 'ESTAT DE L\'OBRA (FOTOGRAFIES)' : 'ESTADO DE LA OBRA (FOTOGRAFÍAS)',
    trabajosCurso: esCA ? 'TREBALLS EN CURS' : 'TRABAJOS EN CURSO',
    pctEjecutado:  esCA ? '% EXECUTAT' : '% EJECUTADO',
    desc:        esCA ? 'DESCRIPCIÓ' : 'DESCRIPCIÓN',
    es:          'ES',
    inici:       esCA ? 'INICI' : 'INICIO',
    fi:          esCA ? 'FI' : 'FIN',
    res:         esCA ? 'RES.' : 'RES.',
    nota:        esCA
      ? 'NOTA: La present acta s\'entendrà com a conforme en cas de no manifestar comentaris en el termini de 48 hores després de la seva difusió.'
      : 'NOTA: La presente acta se entenderá como conforme en caso de no manifestar comentarios en el plazo de 48 horas tras su difusión.',
    llegenda:    esCA
      ? 'Estat: (R) Resolt; (P) Pendent; (N) Nou; (INF) Informatiu'
      : 'Estado: (R) Resuelto; (P) Pendiente; (N) Nuevo; (INF) Informativo',
    conforme:    esCA ? 'Conforme, signatura i data' : 'Conforme, firma y fecha',
    promotor:    esCA ? 'PROMOTOR' : 'PROMOTOR',
    pm_f:        esCA ? 'PROJECT MANAGER' : 'PROJECT MANAGER',
    do_f:        esCA ? 'DIRECCIÓ D\'OBRA' : 'DIRECCIÓN DE OBRA',
    deo_f:       esCA ? 'DIRECCIÓ D\'EXECUCIÓ\nCOORDINADOR DE SEGURETAT' : 'DIRECCIÓN EJECUCIÓN OBRA\nCOORDINADOR DE SEGURIDAD',
    ec_f:        esCA ? 'CONTRACTISTA' : 'CONTRATISTA',
    peu:         'Plaat Arquitectura Tècnica  |  Barcelona - Madrid  |  plaat.es',
    peuAlt:      esCA ? 'Acta de visita d\'obra' : 'Acta de visita de obra',
    hitosContractuales: esCA ? 'SEGUIMENT FITES CONTRACTUALS' : 'SEGUIMIENTO HITOS CONTRACTUALES',
    plazosEsenciales:   esCA ? 'TERMINIS ESSENCIALS' : 'PLAZOS ESENCIALES',
    plazosIntermedios:  esCA ? 'TERMINIS INTERMEDIS' : 'PLAZOS INTERMEDIOS',
    planning:    'PLANNING CONTRACTUAL',
    fechaPrevista: esCA ? 'DATA PREVISTA' : 'FECHA PREVISTA',
    fechaReal:   esCA ? 'DATA REAL' : 'FECHA REAL',
    retrasoDias: esCA ? 'RETARD (DIES)' : 'RETRASO (DÍAS)',
    contrataciones: esCA ? 'SEGUIMENT CONTRACTACIONS' : 'SEGUIMIENTO CONTRATACIONES',
    empresa:     'EMPRESA',
    nif:         'NIF',
    actividad:   esCA ? 'ACTIVITAT' : 'ACTIVIDAD',
    contacto:    esCA ? 'CONTACTE' : 'CONTACTO',
    telefono:    esCA ? 'TELÈFON' : 'TELÉFONO',
    correo:      esCA ? 'CORREU' : 'CORREO',
    clima:       'CLIMA',
    dia:         esCA ? 'DIA' : 'DÍA',
    temp:        'TEMP.',
    prec:        esCA ? 'PREC.' : 'PREC.',
    firmanInformados: esCA ? 'Signen com a informats' : 'Firman como informados',
  };

  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });

  // ── Mides brandbook ───────────────────────────────────────────────────────
  const PW = 210, PH = 297;
  const ML = 15, MR = 15, MT = 12.5, MB = 15;
  const CW = PW - ML - MR; // 180mm
  const NEGRO = [0,0,0], BLANC = [255,255,255], GRIS15 = [217,217,217];
  const C_P = [255,246,215], C_R = [230,246,236], C_I = [235,243,255], C_A = [252,194,191];

  const num = String(vo.num).padStart(2,'0');
  const dataAvui = (() => {
    // Usa la data triada per l'usuari (vo.fechaActa, format YYYY-MM-DD); si no n'hi ha, avui
    const iso = vo.fechaActa;
    const d = iso ? new Date(iso + 'T12:00:00') : new Date();
    const dd = String(d.getDate()).padStart(2,'0');
    const mm = String(d.getMonth()+1).padStart(2,'0');
    const yyyy = d.getFullYear();
    return `${dd}-${mm}-${yyyy}`;
  })();
  let y = 0;
  let pagActual = 1;

  // ── Helpers ───────────────────────────────────────────────────────────────
  const LW = 0.25; // línies horitzontals taules: 0.25pt (la meitat de 0.5pt)
  function setLW(w) { doc.setLineWidth(w || LW); doc.setDrawColor(0,0,0); }

  function text(x, yy, txt, opts = {}) {
    if (txt === null || txt === undefined || txt === '') return;
    doc.setFont('helvetica', opts.bold ? 'bold' : opts.italic ? 'italic' : 'normal');
    doc.setFontSize(opts.size || 9);
    doc.setTextColor(0,0,0);
    doc.text(String(txt), x, yy, { align: opts.align || 'left', baseline: 'middle' });
  }

  function wrappedH(txt, w, sz) {
    if (!txt) return 0;
    doc.setFontSize(sz || 8.5);
    return doc.splitTextToSize(String(txt), w - 3).length * ((sz || 8.5) * 0.3528 + 0.6);
  }

  function wrappedText(x, yy, w, h, txt, opts = {}) {
    if (!txt) return;
    doc.setFont('helvetica', opts.bold ? 'bold' : opts.italic ? 'italic' : 'normal');
    doc.setFontSize(opts.size || 8.5);
    doc.setTextColor(0,0,0);
    const lines = doc.splitTextToSize(String(txt), w - 3);
    const lh = (opts.size || 8.5) * 0.3528 + 0.6;
    const totalH = lines.length * lh;
    if (opts.center) {
      let ty = yy + h/2 - totalH/2 + lh * 0.8;
      lines.forEach(l => { doc.text(l, x + w/2, ty, { align: 'center', baseline: 'middle' }); ty += lh; });
    } else {
      let ty = yy + Math.max(3, h/2 - totalH/2) + lh * 0.8;
      lines.forEach(l => { doc.text(l, x + 2, ty, { baseline: 'middle' }); ty += lh; });
    }
  }

  function fillRect(x, yy, w, h, fill) {
    if (fill) { doc.setFillColor(...fill); doc.rect(x, yy, w, h, 'F'); }
    setLW(); doc.rect(x, yy, w, h, 'S');
  }

  function hLine(yy) { setLW(); doc.line(ML, yy, ML + CW, yy); }

  function checkPage(h) {
    if (y + h > PH - MB - 12) {
      doc.addPage();
      pagActual++;
      dibuixarCapçalera(false); // ja assigna y = MT + 12 + 9 internament
      dibuixarPeu();
      // NO sobreescriure y — dibuixarCapçalera(false) ja ha posat el valor correcte
    }
  }

  // Logo Plaat PNG en base64
  // Logo carregat via fetch a la funció dibuixarCapçalera

  function dibuixarCapçalera(primeraPag = true) {
    const nomObra = obra.nombre || '';
    const localitzacio = (obra.emplazamiento || obra.direccion || '').toUpperCase();
    const promotor = (obra.propiedad || obra.cliente || '').toUpperCase();

    // Nom obra Arial 14p minúscules — sense línies ni recuadres
    doc.setFont('helvetica', 'normal'); doc.setFontSize(14);
    doc.setTextColor(0,0,0);
    doc.text(nomObra, ML, MT + 5);

    // Localització Arial 7p MAJ
    doc.setFontSize(7); doc.setFont('helvetica', 'normal');
    doc.text(localitzacio, ML, MT + 9);

    // Promotor Arial 7p MAJ
    doc.text(promotor, ML, MT + 12.5);

    // Logo PNG real — 12mm alçada, 15mm marge dret
    // Ratio PNG: 414×128 = 3.234375
    const logoH = 11;
    const logoW = logoH * (515/152); // ratio comprimit
    const xLogoPlaat = PW - MR - logoW;
    try {
      doc.addImage(PLAAT_LOGO_B64, 'PNG', xLogoPlaat, MT + 0.5, logoW, logoH);
    } catch(e) {
      doc.setFont('helvetica','bold'); doc.setFontSize(20);
      doc.setTextColor(0,0,0);
      doc.text('Plaat.', PW - MR, MT + 8, { align:'right' });
    }

    // Logo d'una altra empresa (opcional, per obra) — a l'esquerra del de PLAAT, amb
    // un marge de separació. S'ajusta sempre dins d'una caixa fixa de 26×11mm (mateixa
    // alçada que el de PLAAT) sense sobrepassar-la, així mai xoca amb res ni trenca el
    // format encara que la imatge pujada tingui una proporció molt diferent.
    if (obra.logoClienteB64) {
      try {
        const propsCli = doc.getImageProperties(obra.logoClienteB64);
        const boxW = 26, gap = 6;
        let w2 = boxW, h2 = boxW * (propsCli.height / propsCli.width);
        if (h2 > logoH) { h2 = logoH; w2 = logoH * (propsCli.width / propsCli.height); }
        const x2 = xLogoPlaat - gap - w2;
        const y2 = MT + 0.5 + (logoH - h2) / 2;
        doc.addImage(obra.logoClienteB64, 'PNG', x2, y2, w2, h2);
      } catch(e) { /* logo guardat il·legible: s'ometria sense trencar la resta del PDF */ }
    }

    // Banda negra TIPUS DOCUMENT — SOLO PÀGINA 1
    if (primeraPag) {
      const bandaY = MT + 12 + 9;
      doc.setFillColor(0,0,0);
      doc.rect(ML, bandaY, CW, 8, 'F');
      doc.setFont('helvetica', 'bold'); doc.setFontSize(12);
      doc.setTextColor(255,255,255);
      // Centrat perfecte: mig de la banda
      doc.text(T.tipusDoc, ML + CW/2, bandaY + 4, { align: 'center', baseline: 'middle' });
      doc.setTextColor(0,0,0);
      y = bandaY + 8 + 4;
    } else {
      y = MT + 12 + 9; // 12mm capçalera + 9mm separació (igual que pàg 1 sense banda negra)
    }
  }

  // ── Peu de pàgina brandbook — SENSE línia superior ────────────────────────
  function dibuixarPeu() {
    const peuY = PH - MB + 1;
    const boldPart = esCA ? 'Plaat Arquitectura Tècnica' : 'Plaat Arquitectura Técnica';
    const normalPart = '  |  Barcelona - Madrid  |  plaat.es';
    doc.setFont('helvetica','bold'); doc.setFontSize(6.5); doc.setTextColor(0,0,0);
    doc.text(boldPart, ML, peuY);
    const boldW = doc.getTextWidth(boldPart);
    doc.setFont('helvetica','normal'); doc.setFontSize(6.5);
    doc.text(normalPart, ML + boldW, peuY);
    // Dreta: numeració correcta sense solapament
    // S'escriu al final un cop el doc té totes les pàgines
    // Per ara deixem un placeholder que s'actualitza al final
    doc.setFont('helvetica','normal'); doc.setFontSize(6.5);
    doc.text(`${T.peuAlt}  |  ${pagActual}`, PW - MR, peuY, { align: 'right' });
  }

  // ── PÀGINA 1 ──────────────────────────────────────────────────────────────
  dibuixarCapçalera(true);
  dibuixarPeu();

  // ── FILA ACTA / DATA / LLOC / FASE ───────────────────────────────────────
  // Alçada 0.5cm = 5mm. 0.5pt. MAJÚSCULES. FASE dreta.
  const filaH = 5;
  setLW(LW); doc.line(ML, y, ML+CW, y); // línia superior fina 0.25pt

  const filaY = y + filaH/2;
  // Les tres primeres parelles s'escriuen des de l'esquerra
  // FASE s'escriu alineat a la dreta
  const tresParelles = [
    [T.acta.toUpperCase(), String(num).toUpperCase()],
    [T.data.toUpperCase(), dataAvui.toUpperCase()],
    [T.lloc.toUpperCase(), (vo.lloc || 'OBRA').toUpperCase()],
  ];
  doc.setFontSize(7.5);
  let fx = ML + 3;
  tresParelles.forEach(([label, val]) => {
    doc.setFont('helvetica','bold'); doc.setTextColor(0,0,0);
    doc.text(label, fx, filaY, { baseline:'middle' });
    fx += doc.getTextWidth(label) + 2;
    doc.setFont('helvetica','normal');
    doc.text(val, fx, filaY, { baseline:'middle' });
    fx += doc.getTextWidth(val) + 8;
  });
  // FASE alineat a la dreta — si el text és massa llarg, va a sota de ACTA
  doc.setFontSize(7.5);
  const faseLabel = T.fase.toUpperCase();
  const faseVal   = (vo.fase || '').toUpperCase();
  const faseLabelW2 = doc.getTextWidth(faseLabel);
  const faseValW2   = doc.getTextWidth(faseVal);
  const faseFullW   = faseLabelW2 + 2 + faseValW2 + 3;
  // Espai disponible a la dreta (des de fx fins al marge dret)
  const espaiDreta = ML + CW - fx - 5;
  const filaH2 = faseFullW > espaiDreta ? filaH * 2 : filaH; // si solapa, doblar alçada
  // Redibuxar la fila amb l'alçada correcta (les línies ja s'han dibuixat, reescrivim)
  if (filaH2 > filaH) {
    // Cobrir text anterior amb blanc i redibuixar fila més alta
    doc.setFillColor(255,255,255);
    doc.rect(ML-1, y-1, CW+2, filaH+2, 'F');
    // Redibuxar tres parelles a la primera línia
    let fx2 = ML + 3;
    tresParelles.forEach(([label, val]) => {
      doc.setFont('helvetica','bold'); doc.setTextColor(0,0,0);
      doc.text(label, fx2, y + filaH/2, { baseline:'middle' });
      fx2 += doc.getTextWidth(label) + 2;
      doc.setFont('helvetica','normal');
      doc.text(val, fx2, y + filaH/2, { baseline:'middle' });
      fx2 += doc.getTextWidth(val) + 8;
    });
    // FASE a la segona línia, alineat a l'esquerra sota ACTA
    const acteValW = doc.getTextWidth(String(num));
    const acteX = ML + 3 + doc.getTextWidth(T.acta.toUpperCase()) + 2;
    doc.setFont('helvetica','bold');
    doc.text(faseLabel, ML + 3, y + filaH + filaH/2, { baseline:'middle' });
    doc.setFont('helvetica','normal');
    doc.text(faseVal, ML + 3 + faseLabelW2 + 2, y + filaH + filaH/2, { baseline:'middle' });
    setLW(LW); doc.line(ML, y, ML+CW, y);
    setLW(LW); doc.line(ML, y + filaH2, ML+CW, y + filaH2);
    y += filaH2 + 5;
  } else {
    // FASE normal a la dreta
    let rfx = ML + CW - 3;
    doc.setFont('helvetica','normal'); doc.setTextColor(0,0,0);
    doc.text(faseVal, rfx, filaY, { baseline:'middle', align:'right' });
    rfx -= faseValW2 + 2;
    doc.setFont('helvetica','bold');
    doc.text(faseLabel, rfx, filaY, { baseline:'middle', align:'right' });
    setLW(LW); doc.line(ML, y + filaH, ML+CW, y + filaH);
    y += filaH + 5;
  }

  // ── TAULA EQUIP TÈCNIC — format Word exacte ──────────────────────────────
  // Columnes ajustades per evitar solapaments:
  // ROL: 52mm | EMP: 14mm | NOM: 28mm | EMAIL: 58mm | TEL: resta (~28mm)
  // Columnes desplaçades 5mm a l'esquerra, 3mm extra entre empresa i nom
  // Empresa torna a posició original (xEmp=ML+50)
  // Nom/Email/Tel desplaçats 5mm a l'esquerra respecte l'original
  const eRol=50, eEmp=17, eGapEN=3, eNom=27, eEmail=50, eAS=8, eTel=CW-eRol-eEmp-eGapEN-eNom-eEmail-eAS;
  const xRol=ML, xEmp=ML+eRol, xNom=ML+eRol+eEmp+eGapEN, xEmail=ML+eRol+eEmp+eGapEN+eNom, xTel=ML+eRol+eEmp+eGapEN+eNom+eEmail, xAS=ML+eRol+eEmp+eGapEN+eNom+eEmail+eTel;
  // Empresa: text i línia 15mm més a l'esquerra (evita solapament amb el nom)
  const xEmpText = xEmp - 15;
  const equipRols = vo.equipo || [];
  const RH = 6; // alçada fila persona

  checkPage(10);

  // Títol "Equipo técnico y datos de contacto" — SENSE línia superior, SENSE fons
  // Alçada 7mm + 2mm espai = 9mm total
  doc.setFont('helvetica','normal'); doc.setFontSize(9); doc.setTextColor(0,0,0);
  doc.text(T.equip, ML + 2, y + 4.5, { baseline:'middle' });
  // "AS." centrada a la columna eAS
  const asXTit = xAS + eAS / 2;
  doc.setFont('helvetica','bold'); doc.setFontSize(7.5);
  doc.text('AS.', asXTit, y + 4.5, { align:'center', baseline:'middle' });
  y += 9; // 7mm alçada text + 2mm espai sota

  // Grups de rol: els detectem per nom
  const GRUP_PM  = (n) => n && n.toUpperCase().includes('PROJECT MANAGER');
  const GRUP_DF  = (n) => n && (n.toUpperCase().includes('OBRA (DO)') || n.toUpperCase().includes('FACULTATIVA'));
  const GRUP_DEO = (n) => n && (n.toUpperCase().includes('EJECUCIÓN') || n.toUpperCase().includes('EXECUCIÓ') ||
                                n.toUpperCase().includes('ESTRUCTURA') || n.toUpperCase().includes('INSTALACION') ||
                                n.toUpperCase().includes('SEGURIDAD') || n.toUpperCase().includes('SEGURETAT'));
  const GRUP_EC  = (n) => n && (n.toUpperCase().includes('CONTRATISTA') || n.toUpperCase().includes('CONTRACTISTA'));

  // Fila de grup (gris, sense recuadre — solo text bold sobre línia horitzontal)
  function dibuixaFilaGrup(textGrup) {
    checkPage(6);
    const gh = 5.5;
    doc.setFillColor(...GRIS15);
    doc.rect(ML, y, CW, gh, 'F');
    // SENSE rect de contorn — seguint format Word (sense línies que rodegen la fila de grup)
    doc.setFont('helvetica','bold'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
    doc.text(textGrup.toUpperCase(), ML + 2, y + gh/2, { baseline:'middle' });
    y += gh;
  }

  // Fila de persona (seguint format Word)
  // - Línies de separació: NO abracen tot l'ample
  //   · Primera persona d'un rol: línia des de xEmp fins a ML+CW
  //   · Persones addicionals del mateix rol: línia des de xNom fins a ML+CW
  // - Primera persona: ROL (bold) + EMPRESA + NOM + EMAIL + TEL
  // - Persones addicionals: [buit ROL] + [buit EMPRESA] + NOM + EMAIL + TEL
  // isLastOfGroup: l'última persona de l'últim rol d'un grup NO té línia inferior
  // (per no solapar amb la fila grisa del grup següent)
  function dibuixaFilaRol(rol, persones, isLastOfGroup = false) {
    // ROL — nom del rol calculat UN COP per a tot el bloc (no per persona).
    // Format ORIGINAL intacte: mida de lletra sempre 7.5 i alçada de fila SEMPRE
    // RH (no es toca mai), exactament com en el format ja validat.
    const rolLH7 = 7.5*0.3528+0.5;
    const rolMaxW = xEmpText - xRol - 2;
    const rolLines7 = doc.splitTextToSize(rol.nombre||'', rolMaxW);
    const rowH = RH;
    const yInici = y;

    persones.forEach((p, pi) => {
      const isFirst = pi === 0;
      const isLastPer = pi === persones.length - 1;
      const mateixaEmpresa = pi > 0 && (p.empresa||'') === (persones[pi-1]?.empresa||'');
      checkPage(rowH);
      const midY = y + RH/2;

      // ROL — bold, sols primera persona; la 1a línia comença exactament a midY
      // (igual que l'empresa/nom) i la resta flueixen cap avall
      if (isFirst && rolLines7.length > 0) {
        doc.setFont('helvetica','bold'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
        let ry = midY;
        rolLines7.forEach(l => { if(l) { doc.text(l, xRol+2, ry, {baseline:'middle'}); ry+=rolLH7; } });
      }

      // EMPRESA — primera persona o si és nova empresa
      if (isFirst || !mateixaEmpresa) {
        doc.setFont('helvetica','normal'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
        doc.text(p.empresa||'', xEmpText+1, midY, {baseline:'middle'}); // empresa centrada verticalment
      }

      // NOM
      doc.setFont('helvetica','normal'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
      doc.text(p.nombre||'', xNom+2, midY, {baseline:'middle'});

      // EMAIL
      doc.setFontSize(7);
      const emailStr = p.email||'';
      const emailLines = doc.splitTextToSize(emailStr, eEmail-3);
      if (emailLines.length > 1) {
        const eLH = 7*0.3528+0.4;
        let ey = midY - (emailLines.length*eLH)/2 + eLH*0.8;
        emailLines.forEach(l => { doc.text(l, xEmail+2, ey, {baseline:'middle'}); ey+=eLH; });
      } else {
        doc.text(emailStr, xEmail+2, midY, {baseline:'middle'});
      }

      // TEL — truncat per no sortir dels marges
      doc.setFontSize(7.5);
      const telStr = doc.splitTextToSize(p.tel||'', eTel-3)[0] || '';
      doc.text(telStr, xTel+2, midY, {baseline:'middle'});

      // Tic/Creu d'assistència — sutil, sense recuadre
      const asistio = p.asistio === true;
      doc.setFont('helvetica', 'normal'); doc.setFontSize(9); doc.setTextColor(0,0,0);
      // Tic/guió d'assistència — centrat horitzontalment a la columna AS
      // jsPDF no suporta emoji → usar símbols ASCII compatibles
      // Tic/guió centrat a la columna AS (eAS=8mm reservada)
      const asX = xAS + eAS / 2;
      if (asistio) {
        // Tic en negre
        doc.setLineWidth(0.5); doc.setDrawColor(0, 0, 0);
        doc.line(asX - 0.8, midY + 0.2, asX - 0.1, midY + 1.0);
        doc.line(asX - 0.1, midY + 1.0, asX + 1.2, midY - 0.8);
        doc.setLineWidth(LW); doc.setDrawColor(0,0,0);
      } else {
        // Creu (x) — igual que el format definitiu del Word
        doc.setLineWidth(0.5); doc.setDrawColor(0, 0, 0);
        doc.line(asX - 0.9, midY - 0.9, asX + 0.9, midY + 0.9);
        doc.line(asX - 0.9, midY + 0.9, asX + 0.9, midY - 0.9);
        doc.setLineWidth(LW); doc.setDrawColor(0,0,0);
      }

      // Línia INFERIOR — NO si és l'última persona del grup (evita solapament amb fila grisa)
      const omitirLinia = isLastOfGroup && isLastPer;
      if (!omitirLinia) {
        setLW(LW);
        const xIniLinia = (!isFirst && mateixaEmpresa) ? xNom : xEmpText;
        doc.line(xIniLinia, y + rowH, ML+CW, y + rowH);
      }

      y += rowH;
    });

    // Si aquest és el darrer rol del grup i el seu nom ha fet wrap a més línies
    // de les que caben a la fila estàndard, el text pot haver quedat per sota
    // del bloc de persones i xocar amb la fila grisa del grup següent (p.ex.
    // "INGENIERÍA INSTALACIONES (DOI)"). NO es toca la mida de lletra ni
    // l'alçada de CAP fila de contacte (format ja validat) — simplement es
    // desplaça cap avall tot el que ve a partir de la fila grisa (inclosa),
    // només quan cal, l'espai mínim imprescindible perquè mai hi hagi solapament.
    if (isLastOfGroup && rolLines7.length > 0) {
      const rolBottomY = yInici + RH/2 + (rolLines7.length - 1) * rolLH7 + rolLH7 * 0.5;
      if (rolBottomY > y) {
        const yAbans = y;
        checkPage(rolBottomY - y);
        // Si checkPage ha saltat de pàgina, y ja apunta al capçal de la nova
        // pàgina — NO sobreescriure'l amb rolBottomY (coordenada de l'anterior).
        if (y === yAbans) y = rolBottomY;
      }
    }
  }

  // Dibuixar tota la taula d'equip — usant rol.grupo (editable)
  if (equipRols.length > 0) {
    // Agrupar per rol.grupo mantenint l'ordre de la llista
    const grups = [];
    const grupVistPDF = new Set();
    equipRols.forEach(r => {
      const g = r.grupo || '';
      if (!grupVistPDF.has(g)) { grupVistPDF.add(g); grups.push(g); }
    });

    grups.forEach((g, gi) => {
      const rols = equipRols.filter(r => (r.grupo||'') === g);
      const hiHaSeguent = gi < grups.length - 1;
      if (g) dibuixaFilaGrup(g);
      rols.forEach((r, ri) => {
        const isLast = ri === rols.length - 1 && hiHaSeguent;
        dibuixaFilaRol(r, r.personas?.length ? r.personas : [{}], isLast);
      });
    });
  } else {
    y += 8;
  }

  // Línia inferior tanca la taula equip — 0.5pt per marcar el tancament
  setLW(0.5); doc.line(ML, y, ML+CW, y);
  y += 6;

  // NOTA 48h + LLEGENDA
  checkPage(10);
  setLW(0.3);
  doc.setFont('helvetica','normal'); doc.setFontSize(7); doc.setTextColor(0,0,0);
  const notaLines = doc.splitTextToSize(T.nota, CW);
  doc.text(notaLines, ML, y + 3); y += notaLines.length * 3.5 + 3;
  doc.setFont('helvetica','normal'); doc.setFontSize(7);
  // Llegenda amb paraules subratllades com a SUBRAYADOR (fons de color)
  // Colors brandbook: Pendent RGB(255,246,215) | Resolt RGB(230,246,236) | Informatiu RGB(235,243,255)
  const llegY = y + 0.5;
  const lh7 = 7 * 0.3528 + 0.3; // line height 7pt
  const llegHigh = lh7 + 1; // alçada del subrayat
  doc.setTextColor(0,0,0);
  let lx = ML;

  function subrayat(text, bgColor) {
    const tw = doc.getTextWidth(text);
    // Fons de color (subrayador)
    doc.setFillColor(...bgColor); doc.rect(lx, llegY - lh7 + 0.5, tw, llegHigh, 'F');
    // Text en negre per sobre
    doc.setTextColor(0,0,0); doc.setFont('helvetica','normal'); doc.setFontSize(7);
    doc.text(text, lx, llegY);
    lx += tw;
  }

  const prefixLleg = esCA ? 'Estat: (R) ' : 'Estado: (R) ';
  const wordResolt  = esCA ? 'Resolt'      : 'Resuelto';
  const sep1        = '; (P) ';
  const wordPendent = esCA ? 'Pendent'     : 'Pendiente';
  const sep2        = '; (N) ' + (esCA ? 'Nou' : 'Nuevo') + '; (INF) ';
  const wordInfo    = esCA ? 'Informatiu'  : 'Informativo';

  doc.text(prefixLleg, lx, llegY); lx += doc.getTextWidth(prefixLleg);
  subrayat(wordResolt, [230,246,236]);   // Resolt — verd brandbook
  doc.text(sep1, lx, llegY); lx += doc.getTextWidth(sep1);
  subrayat(wordPendent, [255,246,215]);  // Pendent — groc brandbook
  doc.text(sep2, lx, llegY); lx += doc.getTextWidth(sep2);
  subrayat(wordInfo, [235,243,255]);     // Informatiu — blau brandbook
  y += 6;

  // ── SECCIÓ 0: ESTAT DE L'OBRA ─────────────────────────────────────────────
  // Format Word: cabecera gris amb Nº | Títol, sense recuadres
  // Fotos: 2 per fila, amb descripció de text
  const eo = vo.estadoObra || {};
  const ubicacionsEo = eo.ubicacions || (eo.fotos?.length ? [{ id:'leg', nom:'', fotos: eo.fotos }] : []);
  const totalFotesEo = ubicacionsEo.reduce((a, u) => a + (u.fotos?.length || 0), 0);

  if (eo.descripcion || totalFotesEo > 0) {
    // Calcular alçada de la capçalera + descripció + primer bloc (títol+fila) — NO de tot el
    // contingut, que amb moltes ubicacions/fotos podria no cabre mai en una sola pàgina; la resta
    // de blocs es parteixen a dins del bucle d'ubicacions/fotos més avall.
    const altCapEo = 5.5;
    const altDescEo = eo.descripcion ? Math.max(10, eo.descripcion.split('\n').length * 4.2 + 5) : 0;
    const primeraUbEo = ubicacionsEo.find(u => (u.fotos||[]).length || u.nom);
    let altPrimerBlocEo = 0;
    if (primeraUbEo) {
      if (primeraUbEo.nom) altPrimerBlocEo += 6;
      if ((primeraUbEo.fotos||[]).length) altPrimerBlocEo += 37.5 + 4; // fH0 + GAP0
    }
    const altMinim0 = altCapEo + altDescEo + altPrimerBlocEo;

    // Si ni la capçalera + el primer bloc caben, saltar de pàgina sencera ABANS de la capçalera
    if (y + altMinim0 > PH - MB - 12) {
      doc.addPage(); pagActual++;
      dibuixarCapçalera(false); dibuixarPeu();
    }

    // Capçalera secció 0
    const eoH = 5.5;
    doc.setFillColor(...GRIS15);
    doc.rect(ML, y, CW, eoH, 'F');
    doc.setFont('helvetica','bold'); doc.setFontSize(8); doc.setTextColor(0,0,0);
    doc.text('A', ML + 2, y + eoH/2, { baseline:'middle' });
    doc.text(T.estat0, ML + 2 + 3 + doc.getTextWidth('A'), y + eoH/2, { baseline:'middle' });
    y += eoH;

    // Text de descripció — amb prefix "A.1" al davant, igual que al Word, i JUSTIFICAT
    if (eo.descripcion) {
      doc.setFont('helvetica','normal'); doc.setFontSize(8.5); doc.setTextColor(0,0,0);
      const prefixA1 = 'A.1';
      const prefixW = doc.getTextWidth(prefixA1) + 2;
      const ampleDisponible = CW - 4 - prefixW;
      const dl = doc.splitTextToSize(eo.descripcion, ampleDisponible);
      const lh85_A1 = 4.2;
      const dh = Math.max(10, dl.length * lh85_A1 + 5);
      // Prefix "A.1" a l'esquerra
      doc.setFont('helvetica','bold');
      doc.text(prefixA1, ML + 2, y + 4, { baseline:'alphabetic' });
      doc.setFont('helvetica','normal');
      dibuixarLiniesJustificades(doc, dl, ML + 2 + prefixW, y + 4, lh85_A1, ampleDisponible);
      y += dh - 3;
    }

    // Fotos — 5cm × 3.75cm, 3 per fila, centrades horitzontalment
    const GAP0 = 4;
    const fW0 = 50;   // 5cm
    const fH0 = 37.5; // 3.75cm
    // Ample total d'una fila de 3: 3×50 + 2×4 = 158mm → centrar dins de CW=180mm
    // Offset = (180 - 158) / 2 = 11mm
    const xCenterOffset3 = (CW - (3 * fW0 + 2 * GAP0)) / 2; // offset per 3 fotos
    const xCenterOffset2 = (CW - (2 * fW0 + 1 * GAP0)) / 2; // offset per 2 fotos
    const xCenterOffset1 = (CW - fW0) / 2;                   // offset per 1 foto

    function dibuixaFilaFotos(filaPair) {
      const n = filaPair.length;
      const xOff = n === 3 ? xCenterOffset3 : n === 2 ? xCenterOffset2 : xCenterOffset1;
      filaPair.forEach((f, pi) => {
        const src = f.url || f.data;
        if (!src) return;
        try {
          const x = ML + xOff + pi * (fW0 + GAP0);
          doc.addImage(src, 'JPEG', x, y, fW0, fH0);
        } catch(e) {}
      });
      y += fH0 + GAP0;
    }

    ubicacionsEo.forEach(ub => {
      const fotsUb = ub.fotos || [];
      if (!fotsUb.length && !ub.nom) return;
      if (ub.nom) {
        // Salt de pàgina si el títol de la ubicació + la seva primera fila no caben junts
        // (evita que el títol quedi sol al final de la pàgina, sense cap foto a sota)
        const altTitolMesPrimeraFila = 6 + (fotsUb.length ? fH0 + GAP0 : 0);
        if (y + altTitolMesPrimeraFila > PH - MB - 12) {
          doc.addPage(); pagActual++;
          dibuixarCapçalera(false); dibuixarPeu();
        }
        doc.setFont('helvetica','bold'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
        doc.text(ub.nom.toUpperCase(), ML + 2, y + 3.5, { baseline:'middle' });
        y += 6;
      }
      for (let fi = 0; fi < fotsUb.length; fi += 3) {
        // Salt de pàgina abans de cada fila de fotos si no hi cap entera a la pàgina actual
        if (y + fH0 + GAP0 > PH - MB - 12) {
          doc.addPage(); pagActual++;
          dibuixarCapçalera(false); dibuixarPeu();
        }
        const triple = [fotsUb[fi], fotsUb[fi+1], fotsUb[fi+2]].filter(Boolean);
        dibuixaFilaFotos(triple);
      }
    });
    y += 2;
  }

  // ── SECCIÓ B: TREBALLS EN CURS ────────────────────────────────────────────
  const trabajos = vo.trabajosEnCurso || [];
  if (trabajos.length > 0) {
    const bH = 5.5;
    const altTotalB = bH + trabajos.length * 5.5 + 4;
    if (y + altTotalB > PH - MB - 12) { doc.addPage(); pagActual++; dibuixarCapçalera(false); dibuixarPeu(); }

    doc.setFillColor(...GRIS15);
    doc.rect(ML, y, CW, bH, 'F');
    doc.setFont('helvetica','bold'); doc.setFontSize(8); doc.setTextColor(0,0,0);
    doc.text('B', ML + 2, y + bH/2, { baseline:'middle' });
    doc.text(T.trabajosCurso, ML + 2 + 3 + doc.getTextWidth('B'), y + bH/2, { baseline:'middle' });
    doc.text(T.pctEjecutado, ML + CW - 2, y + bH/2, { align:'right', baseline:'middle' });
    y += bH + 2;
    setLW(LW); doc.line(ML, y, ML + CW, y); // línia superior de la primera fila

    trabajos.forEach((tr, i) => {
      const rh = 5.5;
      doc.setFont('helvetica','normal'); doc.setFontSize(8); doc.setTextColor(0,0,0);
      const codi = tr.codigo ?? `B.${i + 1}`;
      doc.setFont('helvetica','bold');
      doc.text(codi, ML + 2, y + rh/2, { baseline:'middle' });
      // El codi és ara text lliure (editable a mà, no només un número curt): l'ample reservat
      // ha de créixer si cal, en lloc de quedar-se fix a 14mm i xocar amb la descripció.
      const codiW = doc.getTextWidth(codi);
      doc.setFont('helvetica','normal');
      doc.text(tr.descripcion || '', ML + 2 + Math.max(14, codiW + 4), y + rh/2, { baseline:'middle' });
      doc.text(tr.porcentaje ? `${tr.porcentaje}%` : '', ML + CW - 2, y + rh/2, { align:'right', baseline:'middle' });
      setLW(LW); doc.line(ML, y + rh, ML + CW, y + rh);
      y += rh;
    });
    y += 4;
  }

  // Seccions de temes tractats
  const cNum=14, cEs=9, cIni=15, cFi=15, cRes=10, cDesc=CW-cNum-cEs-cIni-cFi-cRes;
  const LW_THIN = 0.25; // línies horitzontals a la meitat de 0.5pt
  // Marge vertical (superior i inferior) entre el contingut d'un tema i les línies que el
  // delimiten — abans 3mm, reduït per generar menys pàgines. Igual a dalt (títol/número) i
  // a baix (últim text o última foto), perquè quedi simètric.
  const PAD_V_TEMA = 1.5;

  (vo.secciones||[]).forEach(sec => {
    const actius=(sec.temas||[]).filter(t=>!(t.resuelto&&t.resueltoEnActa&&t.resueltoEnActa<vo.num));
    if (!actius.length) return;

    const secH = 5.5;
    // Salt de pàgina: calcular alçada real del primer tema per no quedar la secció sola
    const primerTema = actius[0];
    let altPrimerTema = 12; // mínim
    if (primerTema) {
      const lhCalc = 8.5*0.3528+0.6;
      (primerTema.entradas||[]).filter(en => !en.oculta).forEach((en, pi2) => {
        const ls = doc.splitTextToSize(en.texto||'', cDesc-3);
        const tOff = (pi2===0 && primerTema.titulo) ? lhCalc+2 : 0;
        const fots = (en.fotos||[]);
        const fotRows = Math.ceil(fots.length/2);
        altPrimerTema += ls.length*lhCalc + 5 + tOff + fotRows*42;
      });
    }
    // Si la secció + primer tema no caben, saltar de pàgina sencera
    if (y + secH + 5 + altPrimerTema > PH - MB - 12) {
      doc.addPage(); pagActual++;
      dibuixarCapçalera(false); dibuixarPeu();
    }
    doc.setFillColor(...GRIS15);
    doc.rect(ML, y, CW, secH, 'F');
    // SENSE rect de contorn ni línies — igual que DF/Contratista/Estat obra
    doc.setFont('helvetica','bold'); doc.setFontSize(8); doc.setTextColor(0,0,0);
    doc.text(sec.codigo||'', ML + 2, y + secH/2, { baseline:'middle' });
    doc.text(sec.titulo||'', ML + 2 + 3 + doc.getTextWidth(sec.codigo||''), y + secH/2, { baseline:'middle' });
    // Textos de columnes alineats a la dreta de la fila grisa (ES / INICI / FI / RES)
    doc.setFontSize(6.5);
    [[ML+cNum+cDesc, cEs, T.es], [ML+cNum+cDesc+cEs, cIni, T.inici],
     [ML+cNum+cDesc+cEs+cIni, cFi, T.fi], [ML+cNum+cDesc+cEs+cIni+cFi, cRes, T.res]
    ].forEach(([x,w,t]) => {
      doc.text(t, x+w/2, y + secH/2, { align:'center', baseline:'middle' });
    });
    y += secH + 3; // espai entre capçalera grisa i primer tema (sense línia)

    // Textos de columnes ES/INICI/FI/RES dins de la fila grisa (sense fila blanca separada)
    // Ja s'han afegit a la fila grisa de secció anterior

    actius.forEach((t, tIdx) => {
      const fW3=(cDesc-5)/2;
      // Els seguiments marcats com a ocults no surten al PDF (però es mantenen a l'app)
      const entradesOrdenades = (t.entradas || []).filter(en => !en.oculta);
      // Color de fons de cada fila: el del seu PROPI estat (no el de l'última entrada del tema) —
      // així un punt ja resolt es manté en verd encara que el tema s'hagi reobert més tard amb un
      // punt pendent nou; cada fila és independent, igual que ja passa amb Inici/Fi/Responsable.
      const colorPerEstat = (es) => es==='R' ? C_R : es==='I'||es==='INF' ? C_I : es==='A' ? C_A : C_P;

      const respLH = 7.5*0.3528+0.4;
      const lh85 = 8.5*0.3528+0.6;
      const GAP = 2;          // espai entre files de fotos consecutives (mai després de l'última)
      const GAP_FY = PAD_V_TEMA; // espai text->primera foto, igual al marge final després de l'última
      // Alçada d'un bloc (text + opcionalment fotos) amb un cert nombre de línies, files de fotos
      // i responsables — es fa servir tant per mesurar l'entrada sencera com, a partirEntrada(),
      // per mesurar només el tros que cap a l'espai restant d'una pàgina.
      function calcAlturaBloc(nLinies, fotoRowsArr, nResps, titolHInicial) {
        const textH = nLinies*lh85 + PAD_V_TEMA + titolHInicial + PAD_V_TEMA;
        const respsH = nResps ? (PAD_V_TEMA + titolHInicial + nResps*respLH + PAD_V_TEMA) : 0;
        let fotosH = 0;
        fotoRowsArr.forEach((row, i) => { fotosH += row.rh; if (i < fotoRowsArr.length - 1) fotosH += GAP; });
        const h = Math.max(textH, respsH) + fotosH + (fotoRowsArr.length > 0 ? PAD_V_TEMA : 0);
        return { textH, h };
      }

      const ed = entradesOrdenades.map((en, pi) => {
        const esNova = !!en.nueva;
        const resps = Array.isArray(en.resp) ? en.resp : (en.resp ? [en.resp] : []);
        // Cal fixar el pes de la font (negreta/normal) ABANS de mesurar/embolicar el text: si es
        // deixa l'estat previ (negreta, heretat de la capçalera de secció), les línies es tallen
        // massa curtes per a les entrades normals (més estretes), forçant després un justificat
        // amb forats més grans dels necessaris.
        doc.setFont('helvetica', esNova ? 'bold' : 'normal');
        doc.setFontSize(8.5);
        const lines = doc.splitTextToSize(en.texto||'', cDesc-3);
        const titolOffset = (pi === 0 && t.titulo) ? lh85 + 2 : 0;
        const fotos=en.fotos||[]; const fotoRows=[];
        for(let i=0;i<fotos.length;i+=2){
          const pair=[fotos[i],fotos[i+1]].filter(Boolean);
          const dims=pair.map(f=>{try{const pr=doc.getImageProperties(f.url||f.data);const r=pr.height/pr.width;const h=Math.min(fW3*r,38);return{w:h/r,h};}catch(e){return{w:fW3,h:28};}});
          const rh=Math.max(...dims.map(d=>d.h));
          fotoRows.push({pair,dims,rh});
        }
        const { textH, h } = calcAlturaBloc(lines.length, fotoRows, resps.length, titolOffset);
        return{en,esNova,resps,lines,textH,fotoRows,h,lh:lh85,titolOffset,esContinuacio:false};
      });

      // Número i títol del tema, i dades compartides per tot el bloc (independents de si es parteix o no)
      const titolTema = t.titulo || '';
      const tituloLH = lh85;
      const yTopPagina = MT + 12 + 9; // y just sota la capçalera d'una pàgina nova

      // Parteix una entrada que no cap sencera a l'espai restant: torna un fragment "primera" (el
      // que es dibuixa ara, amb data/responsable/badge com una entrada normal) i un "resta" (el
      // que continua a la pàgina següent, sense repetir-los). El tall només pot caure entre línies
      // de text o entre files de fotos — mai a mitges d'una línia o d'una imatge. Torna null si ni
      // així hi cap res d'útil (en aquest cas cal passar de pàgina sencera).
      function partirEntrada(e, disponible) {
        // La columna de responsables es independent del nombre de línies de text i no es parteix
        // mai (sempre va sencera al primer fragment) — si per si sola ja no hi cap, cap "k" de
        // línies de text farà que el fragment hi càpiga, així que cal descartar-ho d'entrada.
        const respsHFull = e.resps.length ? (PAD_V_TEMA + e.titolOffset + e.resps.length * respLH + PAD_V_TEMA) : 0;
        if (respsHFull > disponible) return null;
        const nLines = e.lines.length;
        let k = 0;
        while (k < nLines && calcAlturaBloc(k + 1, [], 0, e.titolOffset).textH <= disponible) k++;
        if (k === 0 && nLines > 0) return null;
        const textFits = k === nLines;
        let j = 0;
        if (textFits && e.fotoRows.length) {
          const altTextAbansFotos = calcAlturaBloc(nLines, [], 0, e.titolOffset).textH - PAD_V_TEMA;
          const restant = disponible - altTextAbansFotos - GAP_FY;
          while (j < e.fotoRows.length) {
            const candidates = e.fotoRows.slice(0, j + 1);
            let alt = 0;
            candidates.forEach((row, i) => { alt += row.rh; if (i < candidates.length - 1) alt += GAP; });
            if (alt + PAD_V_TEMA > restant) break;
            j++;
          }
        }
        const totFotos = j === e.fotoRows.length;
        if (k === nLines && totFotos) return null; // càpiga tot: no cal partir
        if (k === 0 && j === 0) return null; // ni una línia ni una fila de fotos hi caben

        const primeraLines = e.lines.slice(0, k);
        const primeraFotos = textFits ? e.fotoRows.slice(0, j) : [];
        const pCalc = calcAlturaBloc(primeraLines.length, primeraFotos, e.resps.length, e.titolOffset);
        const primera = { ...e, lines: primeraLines, fotoRows: primeraFotos, textH: pCalc.textH, h: pCalc.h };

        const restaLines = e.lines.slice(k);
        const restaFotos = textFits ? e.fotoRows.slice(j) : e.fotoRows;
        const rCalc = calcAlturaBloc(restaLines.length, restaFotos, 0, 0);
        const resta = { ...e, lines: restaLines, fotoRows: restaFotos, resps: [], textH: rCalc.textH, h: rCalc.h, titolOffset: 0, esContinuacio: true };

        return { primera, resta };
      }

      // Si un tema té molts punts de seguiment, es dibuixa per trossos que omplen tant com poden
      // la pàgina actual. Quan un punt de seguiment sol no hi cap sencer, es parteix amb
      // partirEntrada() (entre línies de text, o abans/entre les seves fotos) en lloc de saltar-lo
      // sencer a la pàgina següent, per no deixar un espai buit gran a la pàgina anterior.
      let idxEntrada = 0;
      let esPrimerTros = true;
      while (idxEntrada < ed.length) {
        const disponible0 = PH - MB - 12 - y;
        if (ed[idxEntrada].h > disponible0) {
          const frag = partirEntrada(ed[idxEntrada], disponible0);
          if (frag) {
            ed.splice(idxEntrada, 1, frag.primera, frag.resta);
          } else if (y > yTopPagina + 0.01) {
            doc.addPage(); pagActual++;
            dibuixarCapçalera(false); dibuixarPeu();
            continue;
          }
          // Si ni així hi cap (ni a l'inici d'una pàgina nova), es deixa desbordar — mateix cas
          // extrem que ja existia abans de poder partir entrades.
        }
        const disponible = PH - MB - 12 - y;
        let finTros = idxEntrada, trosH = 0;
        while (finTros < ed.length && (finTros === idxEntrada || trosH + ed[finTros].h <= disponible)) {
          trosH += ed[finTros].h;
          finTros++;
        }
        // Si encara queda espai i la següent entrada no hi cap sencera, partir-la per aprofitar
        // el que quedi de pàgina al màxim en lloc de deixar-la tota per a la pàgina següent.
        if (finTros < ed.length) {
          const frag = partirEntrada(ed[finTros], disponible - trosH);
          if (frag && frag.primera.h > 0) {
            ed.splice(finTros, 1, frag.primera, frag.resta);
            trosH += frag.primera.h;
            finTros++;
          }
        }

        const yTros = y;
        // Fons de color independent per cada punt de seguiment: en blanc (sense fill) si el punt
        // és nou, o el color del seu propi estat (P/R/I/A) si no ho és — així un punt nou dins
        // d'un tema ja existent ressalta en blanc igual que un tema totalment nou, sense pintar
        // els punts vells, i cada punt vell conserva el color del seu propi estat.
        {
          let fillY = yTros;
          for (let pi = idxEntrada; pi < finTros; pi++) {
            const e = ed[pi];
            if (!e.esNova) {
              doc.setFillColor(...colorPerEstat(e.en.estado));
              doc.rect(ML, fillY, CW, e.h, 'F');
            }
            fillY += e.h;
          }
        }

        // Número i títol — només al primer troç (a la resta el tema ja s'identifica per continuïtat)
        if (esPrimerTros) {
          doc.setFont('helvetica','bold'); doc.setFontSize(8.5); doc.setTextColor(0,0,0);
          doc.text(t.num||'', ML+cNum/2, yTros + PAD_V_TEMA + tituloLH*0.8, { align:'center', baseline:'middle' });
          if (titolTema) {
            doc.setFont('helvetica','bold'); doc.setFontSize(8.5); doc.setTextColor(0,0,0);
            doc.text(titolTema, ML+cNum+2, yTros + PAD_V_TEMA + tituloLH*0.8, { baseline:'middle' });
          }
        }

        let ey=yTros;
        for (let pi = idxEntrada; pi < finTros; pi++) {
          const e = ed[pi];
          // Text narratiu — negreta si l'entrada pertany a l'acta actual, normal si és històric
          doc.setFont('helvetica', e.esNova?'bold':'normal');
          doc.setFontSize(8.5); doc.setTextColor(0,0,0);
          const titolH = e.titolOffset;
          let ty = ey + PAD_V_TEMA + e.lh*0.8 + titolH;
          e.lines.forEach(l => {
            if (ty < ey + e.h - 1) {
              const isLastLine = l === e.lines[e.lines.length - 1];
              justificarLinia(doc, l, ML+cNum+2, ty, cDesc-3, isLastLine, {baseline:'middle'});
            }
            ty += e.lh;
          });
          // Inici/Fi/Responsable/badge d'estat — només al primer fragment d'una entrada (si s'ha
          // partit entre pàgines, el fragment de continuació ("resta") no els repeteix).
          if (!e.esContinuacio) {
            // Inici/Fi — independent per punt de seguiment, alineat amb la primera línia del seu
            // propi text (abans eren úniques per tot el tema, alineades amb el títol; ara cada punt
            // de seguiment porta la seva pròpia data d'inici i de fi, igual que el responsable).
            doc.setFont('helvetica','normal'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
            const iniciFiY = ey + PAD_V_TEMA + e.lh*0.8 + titolH;
            doc.text(e.en.fecha ? fmtFechaCorta(e.en.fecha) : '', ML+cNum+cDesc+cEs+cIni/2, iniciFiY, { align:'center', baseline:'middle' });
            doc.text(e.en.estado === 'R' && e.en.fin ? fmtFechaCorta(e.en.fin) : '', ML+cNum+cDesc+cEs+cIni+cFi/2, iniciFiY, { align:'center', baseline:'middle' });
            // Responsable — independent per punt de seguiment, alineat amb la primera línia del seu propi text
            if (e.resps.length) {
              doc.setFont('helvetica','bold'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
              let respY = ey + PAD_V_TEMA + e.lh*0.8 + titolH;
              e.resps.forEach(r => { doc.text(r, ML+cNum+cDesc+cEs+cIni+cFi+cRes/2, respY, { align:'center', baseline:'middle' }); respY += respLH; });
            }
            // ES — independent per punt de seguiment, alineat amb la primera línia del seu propi
            // text (abans era un únic estat per tot el tema, alineat amb el títol; ara cada punt
            // mostra el seu propi estat P/R/I, igual que Inici/Fi/Responsable i el color de fons).
            // Els punts nous d'aquesta acta mostren 'N' (o 'N/R'/'N/I' si ja venen marcats
            // com a resolts o informatius) en lloc de l'estat, per destacar-los igual que ja feien abans.
            const badgeY = ey + PAD_V_TEMA + e.lh*0.8 + titolH;
            doc.setFont('helvetica','bold');
            if (e.esNova) {
              const badgeTxt = e.en.estado === 'R' ? 'N/R' : (e.en.estado === 'I' || e.en.estado === 'INF') ? 'N/I' : 'N';
              doc.setFontSize(8.5); doc.setTextColor(0,0,0);
              doc.text(badgeTxt, ML+cNum+cDesc+cEs/2, badgeY, { align:'center', baseline:'middle' });
            } else {
              const est = e.en.estado || 'P';
              const colorEst = est==='R' ? [44,94,16] : est==='I'||est==='INF' ? [12,68,124] : [124,74,0];
              doc.setFontSize(8.5); doc.setTextColor(...colorEst);
              doc.text(est, ML+cNum+cDesc+cEs/2, badgeY, { align:'center', baseline:'middle' });
            }
          }
          // Fotos — inline, just sota el paràgraf al qual pertanyen
          let fy = ey + e.textH + GAP_FY;
          e.fotoRows.forEach((row, ri) => {
            row.pair.forEach((f,fi)=>{
              const src=f.url||f.data;
              if(!src) return;
              try {
                const imgW = row.dims[fi].w, imgH = row.dims[fi].h;
                const xSlot = ML+cNum+2 + fi*(fW3+2);
                const xCentered = xSlot + (fW3-imgW)/2;
                doc.addImage(src,'JPEG',xCentered,fy,imgW,imgH);
              } catch(er) {}
            });
            fy += row.rh + (ri < e.fotoRows.length - 1 ? GAP : 0);
          });
          ey+=e.h;
        }

        // SENSE línies verticals — sols línies horitzontals fines. Al primer tema d'una secció, la
        // línia de dalt ja la fa la fila grisa de capçalera; a la resta (o si el tema ve partit d'una
        // pàgina anterior) sí que cal línia de dalt per delimitar el troç.
        if (!(esPrimerTros && tIdx === 0)) { setLW(LW_THIN); doc.line(ML, yTros, ML+CW, yTros); }
        setLW(LW_THIN); doc.line(ML, yTros+trosH, ML+CW, yTros+trosH);

        y = yTros + trosH;
        idxEntrada = finTros;
        esPrimerTros = false;
        if (idxEntrada < ed.length) {
          doc.addPage(); pagActual++;
          dibuixarCapçalera(false); dibuixarPeu();
        }
      }
    });
    y+=4;
  });

  // Numeració dinàmica: aquests 3 apartats sempre van al final, consecutius a l'última secció de temes
  const numBaseFinal = (vo.secciones||[]).length; // ex. 5 seccions de temes → aquests comencen a 6
  const numHitos = String(numBaseFinal + 1);
  const numContrataciones = String(numBaseFinal + 2);
  const numClima = String(numBaseFinal + 3);

  // ── SECCIÓ FITES CONTRACTUALS ────────────────────────────────
  const hitos = vo.hitos || { esenciales: [], intermedios: [] };
  if ((hitos.esenciales||[]).length > 0 || (hitos.intermedios||[]).length > 0) {
    const c6H = 5.5;
    const c6Cod=14, c6Desc=64, cPlan=26, cFP=25, cFR=25, cRD=CW-c6Cod-c6Desc-cPlan-cFP-cFR;
    const totalItems = (hitos.esenciales||[]).length + (hitos.intermedios||[]).length;
    const alt6 = c6H + 10 + totalItems * 5.5 + 6;
    if (y + alt6 > PH - MB - 12) { doc.addPage(); pagActual++; dibuixarCapçalera(false); dibuixarPeu(); }

    // Fila títol — igual patró que la taula de temes: codi+títol a l'esquerra, capçaleres a la dreta.
    // 4 columnes de capçalera (Planning contractual / Fecha prevista / Fecha real / Retraso), cap
    // d'elles encaixada al final de la columna de títol (hi xocava quan el títol era llarg).
    doc.setFillColor(...GRIS15);
    doc.rect(ML, y, CW, c6H, 'F');
    doc.setFont('helvetica','bold'); doc.setFontSize(8); doc.setTextColor(0,0,0);
    doc.text(numHitos, ML + 2, y + c6H/2, { baseline:'middle' });
    doc.text(T.hitosContractuales, ML + 2 + 3 + doc.getTextWidth(numHitos), y + c6H/2, { baseline:'middle' });
    // "Planning contractual" és el text més llarg de les 4 capçaleres — si no hi cap a la seva
    // columna a 6.5pt es redueix, i s'aplica la MATEIXA mida a les altres 3 perquè totes quatre
    // quedin visualment iguals (abans només "planning" sortia més petita que la resta).
    doc.setFontSize(6.5);
    const midaCapc = doc.getTextWidth(T.planning) > cPlan - 4 ? 5.3 : 6.5;
    doc.setFontSize(midaCapc);
    [[ML+c6Cod+c6Desc, cPlan, T.planning],
     [ML+c6Cod+c6Desc+cPlan, cFP, T.fechaPrevista],
     [ML+c6Cod+c6Desc+cPlan+cFP, cFR, T.fechaReal],
     [ML+c6Cod+c6Desc+cPlan+cFP+cFR, cRD, T.retrasoDias]]
      .forEach(([x,w,t]) => doc.text(t, x+w/2, y + c6H/2, { align:'center', baseline:'middle' }));
    y += c6H + 5;

    let contadorHito = 1;
    function dibuixaGrupHitos(nomGrup, items) {
      if (!items.length) return;
      doc.setFont('helvetica','bold'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
      doc.text(nomGrup, ML + 2, y + 3.5, { baseline:'middle' });
      setLW(LW_THIN); doc.line(ML, y+5.5, ML+CW, y+5.5);
      y += 5.5;
      items.forEach((it) => {
        const rh = 5.5;
        checkPage(rh);
        doc.setFont('helvetica','bold'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
        doc.text(`${numHitos}.${String(contadorHito).padStart(2,'0')}`, ML+2, y+rh/2, { baseline:'middle' });
        contadorHito++;
        doc.setFont('helvetica','normal');
        doc.text(doc.splitTextToSize(it.descripcion||'', c6Desc-3)[0]||'', ML+c6Cod+2, y+rh/2, { baseline:'middle' });
        doc.text(it.fechaPlanning ? fmtFechaCorta(it.fechaPlanning) : '', ML+c6Cod+c6Desc+cPlan/2, y+rh/2, { align:'center', baseline:'middle' });
        doc.text(it.fechaPrevista ? fmtFechaCorta(it.fechaPrevista) : '', ML+c6Cod+c6Desc+cPlan+cFP/2, y+rh/2, { align:'center', baseline:'middle' });
        doc.text(it.fechaReal ? fmtFechaCorta(it.fechaReal) : '', ML+c6Cod+c6Desc+cPlan+cFP+cFR/2, y+rh/2, { align:'center', baseline:'middle' });
        let retard = '';
        if (it.fechaPrevista && it.fechaReal) {
          const d = Math.round((new Date(it.fechaReal) - new Date(it.fechaPrevista)) / 86400000);
          retard = d > 0 ? `+${d}` : `${d}`;
        }
        doc.setTextColor(...(retard.startsWith('+') ? [138,31,31] : [0,0,0]));
        doc.text(retard, ML+c6Cod+c6Desc+cPlan+cFP+cFR+cRD/2, y+rh/2, { align:'center', baseline:'middle' });
        doc.setTextColor(0,0,0);
        setLW(LW_THIN); doc.line(ML, y+rh, ML+CW, y+rh);
        y += rh;
      });
    }
    dibuixaGrupHitos(T.plazosEsenciales, hitos.esenciales||[]);
    dibuixaGrupHitos(T.plazosIntermedios, hitos.intermedios||[]);
    y += 4;
  }

  // ── SECCIÓ CONTRACTACIONS ────────────────────────────────────────────
  const contrataciones = vo.contrataciones || [];
  if (contrataciones.length > 0) {
    const c7H = 5.5;
    const cEmp=32, cNif=22, cAct=32, cCont=28, cTel=24, cCor=CW-cNum-cEmp-cNif-cAct-cCont-cTel;
    const cols7 = [['empresa',cEmp],['nif',cNif],['actividad',cAct],['contacto',cCont],['telefono',cTel],['correo',cCor]];
    const lh7 = 7*0.3528 + 0.5; // alçada de línia a 7pt

    // Pre-calcular l'alçada real de cada fila (segons quantes línies necessita la columna més llarga)
    const filesCalc = contrataciones.map(c => {
      doc.setFontSize(7);
      const linesPerCol = cols7.map(([camp,w]) => doc.splitTextToSize(c[camp]||'', w-2));
      const maxLines = Math.max(1, ...linesPerCol.map(l => l.length));
      const rh = Math.max(5.5, maxLines*lh7 + 2);
      return { c, linesPerCol, rh };
    });
    const alt7 = c7H*2 + filesCalc.reduce((a,f) => a+f.rh, 0) + 4;
    if (y + alt7 > PH - MB - 12) { doc.addPage(); pagActual++; dibuixarCapçalera(false); dibuixarPeu(); }

    doc.setFillColor(...GRIS15);
    doc.rect(ML, y, CW, c7H, 'F');
    doc.setFont('helvetica','bold'); doc.setFontSize(8); doc.setTextColor(0,0,0);
    doc.text(numContrataciones, ML + 2, y + c7H/2, { baseline:'middle' });
    doc.text(T.contrataciones, ML + 2 + 3 + doc.getTextWidth(numContrataciones), y + c7H/2, { baseline:'middle' });
    y += c7H;

    doc.setFontSize(6.5); doc.setFont('helvetica','bold');
    setLW(LW_THIN); doc.line(ML, y, ML+CW, y);
    [[ML+cNum,cEmp,T.empresa],[ML+cNum+cEmp,cNif,T.nif],[ML+cNum+cEmp+cNif,cAct,T.actividad],
     [ML+cNum+cEmp+cNif+cAct,cCont,T.contacto],[ML+cNum+cEmp+cNif+cAct+cCont,cTel,T.telefono],
     [ML+cNum+cEmp+cNif+cAct+cCont+cTel,cCor,T.correo]]
      .forEach(([x,w,t]) => doc.text(t, x+w/2, y+3, { align:'center', baseline:'middle' }));
    y += 5.5;
    setLW(LW_THIN); doc.line(ML, y, ML+CW, y);

    filesCalc.forEach(({ c, linesPerCol, rh }, i) => {
      checkPage(rh);
      doc.setFont('helvetica','bold'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
      doc.text(`${numContrataciones}.${String(i+1).padStart(2,'0')}`, ML+2, y+rh/2, { baseline:'middle' });
      doc.setFont('helvetica','normal'); doc.setFontSize(7);
      let cx = ML+cNum;
      cols7.forEach(([campo,w], ci) => {
        const lines = linesPerCol[ci];
        const totalH = lines.length * lh7;
        let ty = y + rh/2 - totalH/2 + lh7*0.8;
        lines.forEach(l => { doc.text(l, cx+1, ty, { baseline:'middle' }); ty += lh7; });
        cx += w;
      });
      setLW(LW_THIN); doc.line(ML, y+rh, ML+CW, y+rh);
      y += rh;
    });
    y += 4;
  }

  // ── SECCIÓ CLIMA ────────────────────────────────────────────────────────
  const climaData = vo.clima || [];
  if (climaData.length > 0) {
    const dies = climaData.slice(0, 7);
    const c8H = 5.5;
    const c8Label = 14; // columna d'etiquetes DIA / TEMP. / PREC. (igual patró que cNum)
    const cDia = (CW - c8Label) / dies.length;
    const alt8 = c8H + 6 + 22 + 5.5 + 8.5 + 6;
    if (y + alt8 > PH - MB - 12) { doc.addPage(); pagActual++; dibuixarCapçalera(false); dibuixarPeu(); }

    doc.setFillColor(...GRIS15);
    doc.rect(ML, y, CW, c8H, 'F');
    doc.setFont('helvetica','bold'); doc.setFontSize(8); doc.setTextColor(0,0,0);
    doc.text(numClima, ML + 2, y + c8H/2, { baseline:'middle' });
    doc.text(T.clima, ML + 2 + 3 + doc.getTextWidth(numClima), y + c8H/2, { baseline:'middle' });
    y += c8H + 3;

    // Dia de la setmana COMPLET (calculat automàticament de la data, sense abreujar)
    const DIA_COMPLET = esCA
      ? ['Diumenge','Dilluns','Dimarts','Dimecres','Dijous','Divendres','Dissabte']
      : ['Domingo','Lunes','Martes','Miércoles','Jueves','Viernes','Sábado'];
    function diaComplet(fechaIso) {
      if (!fechaIso) return '';
      const d = new Date(fechaIso + 'T12:00:00');
      return DIA_COMPLET[d.getDay()];
    }

    // Nivell de pluja segons mm (llindars meteorològics estàndard)
    function nivellPluja(mm) {
      const v = parseFloat(mm) || 0;
      if (v <= 0)   return esCA ? 'sense pluja'    : 'sin lluvia';
      if (v <= 2)   return esCA ? 'pluja feble'    : 'lluvia leve';
      if (v <= 10)  return esCA ? 'pluja moderada' : 'lluvia moderada';
      return esCA ? 'pluja forta' : 'lluvia fuerte';
    }

    // Fila DIA — etiqueta a l'esquerra + nom complet del dia damunt la data
    doc.setFont('helvetica','bold'); doc.setFontSize(7); doc.setTextColor(0,0,0);
    doc.text(T.dia, ML+2, y+3.5, { baseline:'middle' });
    dies.forEach((d, i) => {
      const x = ML + c8Label + i*cDia + cDia/2;
      const nomDia = d.fecha ? diaComplet(d.fecha) : '';
      const dataTxt = d.fecha ? fmtFechaCorta(d.fecha) : '';
      doc.setFont('helvetica','bold'); doc.setFontSize(6.5);
      doc.text(nomDia, x, y+2.3, { align:'center', baseline:'middle' });
      doc.setFont('helvetica','normal');
      doc.text(dataTxt, x, y+5, { align:'center', baseline:'middle' });
    });
    y += 8;

    // Icones vectorials — sol / núvol (forma real) / pluja
    function dibuixaIconaClima(cx, cy, tipus) {
      const R = 3;
      if (tipus === 'lluvia') {
        doc.setFillColor(175,185,196);
        doc.circle(cx-2.2, cy-0.3, R*0.75, 'F');
        doc.circle(cx+2.2, cy-0.3, R*0.75, 'F');
        doc.circle(cx, cy-1.4, R*0.95, 'F');
        doc.rect(cx-3.3, cy-0.6, 6.6, 2.2, 'F');
        setLW(0.4); doc.setDrawColor(70,120,200);
        for (let k=-1;k<=1;k++) doc.line(cx+k*2.3, cy+2.2, cx+k*2.3-0.7, cy+4.8);
        doc.setDrawColor(0,0,0);
      } else if (tipus === 'nublado') {
        doc.setFillColor(195,200,206);
        doc.circle(cx-2.2, cy+0.3, R*0.75, 'F');
        doc.circle(cx+2.2, cy+0.3, R*0.75, 'F');
        doc.circle(cx, cy-0.8, R*0.95, 'F');
        doc.rect(cx-3.3, cy-0.1, 6.6, 2.2, 'F');
      } else {
        doc.setFillColor(255,205,70); doc.circle(cx, cy, R*0.72, 'F');
        setLW(0.45); doc.setDrawColor(255,175,45);
        for (let a=0; a<8; a++) {
          const ang = a * Math.PI/4;
          const x1=cx+Math.cos(ang)*(R*0.95), y1=cy+Math.sin(ang)*(R*0.95);
          const x2=cx+Math.cos(ang)*(R*1.6), y2=cy+Math.sin(ang)*(R*1.6);
          doc.line(x1,y1,x2,y2);
        }
        doc.setDrawColor(0,0,0);
      }
    }
    dies.forEach((d, i) => {
      const x = ML + c8Label + i*cDia + cDia/2;
      dibuixaIconaClima(x, y+5, d.condicion || 'soleado');
    });
    y += 12;

    // Fila TEMP — etiqueta a l'esquerra, valors centrats vertical i horitzontalment
    setLW(LW_THIN); doc.line(ML, y, ML+CW, y);
    const tempRH = 5.5;
    doc.setFont('helvetica','bold'); doc.setFontSize(7); doc.setTextColor(0,0,0);
    doc.text(T.temp, ML+2, y+tempRH/2, { baseline:'middle' });
    doc.setFont('helvetica','normal');
    dies.forEach((d, i) => {
      const x = ML + c8Label + i*cDia + cDia/2;
      doc.text(d.temp !== undefined && d.temp !== '' ? `${d.temp} °C` : '', x, y+tempRH/2, { align:'center', baseline:'middle' });
    });
    y += tempRH;
    setLW(LW_THIN); doc.line(ML, y, ML+CW, y);

    // Fila PREC — mm a la línia de dalt, nivell a sota (evita solapaments amb columnes estretes)
    const precRH = 8.5;
    doc.setFont('helvetica','bold'); doc.setFontSize(7);
    doc.text(T.prec, ML+2, y+precRH/2, { baseline:'middle' });
    dies.forEach((d, i) => {
      const x = ML + c8Label + i*cDia + cDia/2;
      const mm = d.precip !== undefined && d.precip !== '' ? d.precip : null;
      if (mm === null) return;
      doc.setFont('helvetica','bold'); doc.setFontSize(6.5); doc.setTextColor(0,0,0);
      doc.text(`${mm} mm`, x, y+3, { align:'center', baseline:'middle' });
      doc.setFont('helvetica','normal'); doc.setFontSize(5.8); doc.setTextColor(90,90,86);
      const nivellLines = doc.splitTextToSize(nivellPluja(mm), cDia - 2);
      doc.text(nivellLines[0] || '', x, y+6.3, { align:'center', baseline:'middle' });
      doc.setTextColor(0,0,0);
    });
    y += precRH;
    setLW(LW_THIN); doc.line(ML, y, ML+CW, y);
    y += 4;
  }

  // ── NOTA + TAULA FIRMES — tot a la mateixa pàgina si és possible ────────────
  const notaFirmes=doc.splitTextToSize(T.nota,CW);
  const altNotaFirmes = 4 + 3 + notaFirmes.length*3.8 + 4 + 8 + 55; // nota+conforme+firmes
  // Si no cap tot, saltar sencer a la pàgina nova
  if (y + altNotaFirmes > PH - MB - 12) {
    doc.addPage(); pagActual++;
    dibuixarCapçalera(false); dibuixarPeu();
  }
  y+=4;
  setLW(0.5); doc.line(ML, y, ML+CW, y); setLW(LW);
  y+=3;
  doc.setFont('helvetica','normal'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
  doc.text(notaFirmes,ML,y); y+=notaFirmes.length*3.8+4;
  doc.setFont('helvetica','normal'); doc.setFontSize(7.5);
  doc.text(T.conforme,ML,y); y+=8;

  // Taula de firmes
  checkPage(55);
  const fH2 = 24; // alçada fila firma
  const lh65 = 6.5*0.3528+0.4;

  // Firmants: [{rol, empresa}] — només els rols que l'usuari ha triat que signin aquesta obra,
  // tal com surten a l'equip tècnic (vo.equipo) de l'obra. "Promotor" és l'únic cas especial,
  // no és un rol de l'equip, ve directament de les dades de la pròpia obra.
  const seleccioFirmes = vo.firmasSeleccionadas || ['promotor', ...(vo.equipo||[]).map(r => r.id)];
  const seleccioInformats = vo.firmasInformadas || [];
  const mapaFirmant = ids => [
    // .toUpperCase() perquè coincideixi amb la capçalera de l'acta (dibuixarCapçalera), que
    // ja mostra el promotor en majúscules — mateixa convenció que la resta de generadors PDF.
    ...(ids.includes('promotor') ? [{ rol: 'PROMOTOR', empresa: (obra.propiedad || obra.cliente || '').toUpperCase() }] : []),
    ...(vo.equipo || [])
      .filter(r => ids.includes(r.id))
      .map(r => {
        const empresa = r.personas?.find(p => p.empresa)?.empresa || '';
        // Quan el nom del rol i l'empresa coincideixen (p.ex. un grup "OTROS ASISTENTES" amb
        // un rol genèric creat amb el mateix nom que la companyia), repetir el mateix text dues
        // vegades al requadre queda estrany — es mostra el grup com a etiqueta principal en lloc
        // del nom del rol, igual que al model de referència de l'obra Conren Tramway.
        // .toUpperCase(): el camp "grupo" només es mostra en majúscules a l'editor via CSS
        // (text-transform), el valor real desat pot tenir minúscules.
        if (r.grupo && empresa.trim().toUpperCase() === r.nombre.trim().toUpperCase() && r.grupo.trim().toUpperCase() !== r.nombre.trim().toUpperCase()) {
          return { rol: r.grupo.toUpperCase(), empresa: r.nombre };
        }
        return { rol: r.nombre, empresa };
      }),
  ];
  const firmants = mapaFirmant(seleccioFirmes);
  const informats = mapaFirmant(seleccioInformats);

  // Dibuixar firma individual centrada
  function dibuixaFirma(fx, fy, fw, firmant) {
    setLW(0.4); doc.line(fx, fy + fH2, fx + fw, fy + fH2);
    const lines1 = doc.splitTextToSize(firmant.rol, fw - 4);
    const lines2 = firmant.empresa ? doc.splitTextToSize(firmant.empresa, fw - 4) : [];
    const totalLines = lines1.length + lines2.length;
    let ty = fy + fH2 - totalLines * lh65 - 1;
    doc.setFont('helvetica','bold'); doc.setFontSize(6.5); doc.setTextColor(0,0,0);
    lines1.forEach(l => { doc.text(l, fx + fw/2, ty, { align:'center' }); ty += lh65; });
    if (lines2.length) {
      doc.setFont('helvetica','normal');
      lines2.forEach(l => { doc.text(l, fx + fw/2, ty, { align:'center' }); ty += lh65; });
    }
  }

  // Files de màxim 3 firmants, generades dinàmicament segons quants n'hi hagi seleccionats
  if (firmants.length > 0) {
    for (let i = 0; i < firmants.length; i += 3) {
      const fila = firmants.slice(i, i+3);
      checkPage(fH2 + 8);
      const fw = CW / fila.length;
      fila.forEach((f, j) => dibuixaFirma(ML + j*fw, y, fw, f));
      y += fH2 + (i+3 >= firmants.length ? 6 : 8);
    }
  }

  // Rols que firmen "com a informats" — separats de la taula de firmants normals, amb la
  // seva pròpia nota, mateix format de quadre de firma.
  if (informats.length > 0) {
    checkPage(8 + fH2 + 8);
    doc.setFont('helvetica','normal'); doc.setFontSize(7.5); doc.setTextColor(0,0,0);
    doc.text(T.firmanInformados, ML, y); y += 8;
    for (let i = 0; i < informats.length; i += 3) {
      const fila = informats.slice(i, i+3);
      checkPage(fH2 + 8);
      const fw = CW / fila.length;
      fila.forEach((f, j) => dibuixaFirma(ML + j*fw, y, fw, f));
      y += fH2 + (i+3 >= informats.length ? 6 : 8);
    }
  }

  // ── PEU FINAL TOTES LES PÀGINES ───────────────────────────────────────────
  const totalPags = doc.getNumberOfPages();
  for (let p=1; p<=totalPags; p++) {
    doc.setPage(p);
    pagActual = p;
    // Reescriure la part dreta del peu amb el total correcte (cobreix el placeholder)
    const peuY2 = PH - MB + 1;
    // Cobrir el text anterior amb blanc
    doc.setFillColor(255,255,255);
    doc.rect(PW/2, peuY2 - 4, PW/2 - MR, 6, 'F');
    // Escriure numeració correcta
    doc.setFont('helvetica','normal'); doc.setFontSize(6.5); doc.setTextColor(0,0,0);
    doc.text(`${T.peuAlt}  |  ${p} de ${totalPags}`, PW - MR, peuY2, { align: 'right' });

    // Vista prèvia: marca d'aigua perquè quedi clar que no és l'acta exportada
    // oficialment (no s'ha incrementat el número ni s'ha arxivat cap versió).
    if (opcions.preview) {
      doc.saveGraphicsState();
      doc.setGState(new doc.GState({ opacity: 0.14 }));
      doc.setFont('helvetica','bold'); doc.setFontSize(52); doc.setTextColor(120,30,30);
      doc.text(esCA ? 'ESBORRANY — NO EXPORTAT' : 'BORRADOR — NO EXPORTADO', PW/2, PH/2, { align: 'center', angle: 35 });
      doc.restoreGraphicsState();
    }
  }

  // Nom del fitxer: NomObra_ActaVO_XX_CA/ES.pdf — es guarda com a propietat del PDF
  // (Document Properties → Title) perquè el botó "Guardar" del visor natiu del navegador
  // (Chrome/Edge) el faci servir com a nom suggerit en lloc d'un nom genèric del blob
  const nomObraFitxer = (obra.nombre||'Obra').replace(/[^a-zA-Z0-9À-ÿ\s\-_]/g,'').trim().replace(/\s+/g,'_');
  const langStr = esCA ? 'CA' : 'ES';
  const fileName = `${nomObraFitxer}_ActaVO_${num}_${langStr}${opcions.preview ? '_PREVIEW' : ''}.pdf`;
  doc.setProperties({ title: fileName });

  // Obrir en nova pestanya (compatible iOS Safari)
  const pdfBlob = doc.output('blob');
  const url = URL.createObjectURL(pdfBlob);
  window.open(url,'_blank');
  // 10 minuts en lloc de 10 segons: si es revoca massa d'hora, el botó de "Guardar" del
  // visor de PDF del navegador falla amb un error de xarxa perquè l'URL ja no existeix.
  setTimeout(()=>URL.revokeObjectURL(url),600000);
}

// ── ORDEN DEL DÍA — PDF senzill amb punts de seguiment marcats manualment ───────────────
// A diferència de l'Acta VO (format oficial complet), aquest és un document de treball:
// es genera a partir de punts de seguiment marcats a mà a la pestanya "Temas" (no temes
// sencers), pensat per enviar-se abans d'una visita amb només els punts a tractar. Per ara
// només es genera el PDF — s'obre en una pestanya nova, igual que l'Acta; l'enviament per
// correu es deixa per a més endavant.
async function generarOrdenDelDia(obra, vo, items) {
  if (!window.jspdf) {
    await new Promise((res, rej) => {
      const s = document.createElement('script');
      s.src = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
      s.onload = res; s.onerror = () => rej(new Error('No es pot carregar jsPDF'));
      document.head.appendChild(s);
    });
  }
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });

  const PW = 210, PH = 297;
  const ML = 15, MR = 15, MT = 12.5, MB = 15;
  const CW = PW - ML - MR;

  let y = 0;
  let pagActual = 1;

  function dibuixarCapçalera() {
    doc.setFont('helvetica', 'normal'); doc.setFontSize(13); doc.setTextColor(0, 0, 0);
    doc.text(obra.nombre || '', ML, MT + 5);
    const logoH = 10, logoW = logoH * (515 / 152);
    try { doc.addImage(PLAAT_LOGO_B64, 'PNG', PW - MR - logoW, MT, logoW, logoH); } catch (e) {}
    y = MT + 14;
    doc.setFont('helvetica', 'bold'); doc.setFontSize(13); doc.setTextColor(0, 0, 0);
    doc.text('ORDEN DEL DÍA', ML, y);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(9); doc.setTextColor(90, 90, 85);
    doc.text(fmtDate(today()), PW - MR, y, { align: 'right' });
    y += 7;
    doc.setDrawColor(0, 0, 0); doc.setLineWidth(0.3); doc.line(ML, y, ML + CW, y);
    y += 7;
  }
  function dibuixarPeu() {
    const peuY = PH - MB + 3;
    doc.setFont('helvetica', 'normal'); doc.setFontSize(6.5); doc.setTextColor(120, 120, 115);
    doc.text('Plaat Arquitectura Técnica  |  Barcelona - Madrid  |  plaat.es', ML, peuY);
    doc.text(String(pagActual), PW - MR, peuY, { align: 'right' });
  }
  function checkPage(h) {
    if (y + h > PH - MB - 6) {
      doc.addPage(); pagActual++;
      dibuixarCapçalera(); dibuixarPeu();
    }
  }

  dibuixarCapçalera(); dibuixarPeu();

  items.forEach(item => {
    checkPage(12);
    doc.setFont('helvetica', 'bold'); doc.setFontSize(10.5); doc.setTextColor(0, 0, 0);
    const cab = `${item.temaNum ? item.temaNum + ' — ' : ''}${item.temaTitulo || ''}`;
    doc.text(cab, ML, y);
    y += 7;
    item.entradas.forEach(en => {
      doc.setFont('helvetica', 'normal'); doc.setFontSize(9.5); doc.setTextColor(0, 0, 0);
      const lines = doc.splitTextToSize(en.texto || '', CW - 5);
      const lh = 9.5 * 0.3528 + 1.1;
      const fecha = fmtFechaCorta(en.fecha);
      const dateH = fecha ? 3.8 : 0;
      checkPage(dateH + lines.length * lh + 4);
      if (fecha) {
        doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.setTextColor(130, 130, 125);
        doc.text(fecha, ML + 4, y);
        y += dateH;
      }
      doc.setFont('helvetica', 'normal'); doc.setFontSize(9.5); doc.setTextColor(0, 0, 0);
      lines.forEach(l => { doc.text(l, ML + 4, y); y += lh; });
      y += 4;
    });
    y += 2;
  });

  const nomObraFitxer = (obra.nombre || 'Obra').replace(/[^a-zA-Z0-9À-ÿ\s\-_]/g, '').trim().replace(/\s+/g, '_');
  const fileName = `${nomObraFitxer}_OrdenDelDia_${today()}.pdf`;
  doc.setProperties({ title: fileName });
  const pdfBlob = doc.output('blob');
  const url = URL.createObjectURL(pdfBlob);
  window.open(url, '_blank');
  setTimeout(() => URL.revokeObjectURL(url), 600000);
}


function DetalleObra({ obra, onBack, onSave, onFlush, isMobile, user, tabInicial }) {
  const [tab, setTab]               = useState(tabInicial || 'inspecciones');
  const [editEstado, setEditEstado] = useState(false);
  // El botó viu dins de ".dash-banner", que té overflow:hidden per retallar el fons
  // decoratiu (arch-grid, anelles...) — si el desplegable és position:absolute es talla
  // just on acaba la capçalera. Es porta a document.body (com Modal/ConfirmMini) i es
  // posiciona a mà a partir del rectangle real del botó.
  const estadoBtnRef = useRef(null);
  const [estadoMenuPos, setEstadoMenuPos] = useState(null);
  function toggleEditEstado() {
    if (!editEstado && estadoBtnRef.current) {
      const r = estadoBtnRef.current.getBoundingClientRect();
      setEstadoMenuPos({ top: r.bottom + 6, right: window.innerWidth - r.right });
    }
    setEditEstado(v => !v);
  }
  const [showCompartir, setShowCompartir] = useState(false);
  const esOwner = obra._rol === 'owner';

  const tabs = [
    { id: 'inspecciones', label: 'Inspecciones',   short: 'Insp.'   },
    { id: 'incidencias',  label: 'Incidencias',    short: 'Incid.'  },
    { id: 'calidad',      label: 'Calidad',         short: 'Calidad' },
    { id: 'actavo',       label: 'Acta VO',         short: 'Acta VO' },
    { id: 'seguimiento',  label: 'Seguimiento',     short: 'Seg.'    },
    { id: 'anotaciones',  label: 'Notas y tareas',  short: 'Notas'   },
  ];

  const accentColor = STATUS_ACCENT[obra.estado] || STATUS_ACCENT.proyecto;
  const e           = ESTADOS_OBRA[obra.estado]  || ESTADOS_OBRA.proyecto;
  const pad         = isMobile ? '12px 14px' : '18px 22px';

  return (
    <>
    <div style={{ display: 'flex', flexDirection: 'column', height: '100%', overflow: 'hidden' }}>

      {/* Header oscuro — mismo estilo que el sidebar */}
      <div className="dash-banner" style={{ background: '#1C1C1A', flexShrink: 0, paddingTop: isMobile ? 'env(safe-area-inset-top)' : 0 }}>
        <div className="arch-grid" style={{ opacity: 0.4 }} />
        <div className="dash-banner-ring db-r1" style={{ opacity: 0.6 }} />
        <div className="dash-beam" />

        {/* Breadcrumb + nombre + estado */}
        <div style={{ position: 'relative', zIndex: 2, display: 'flex', alignItems: 'center', gap: 10, padding: isMobile ? '12px 14px' : '14px 22px 12px', borderBottom: isMobile ? 'none' : '1px solid rgba(255,255,255,0.07)' }}>
          <button onClick={onBack} style={{ fontSize: isMobile ? 14 : 12, color: 'rgba(255,255,255,0.55)', background: 'none', border: 'none', cursor: 'pointer', padding: 0, display: 'flex', alignItems: 'center', gap: 4, flexShrink: 0 }}>
            ←{isMobile ? '' : ' Mis obras'}
          </button>
          {!isMobile && <span style={{ color: 'rgba(255,255,255,0.15)' }}>/</span>}
          <div style={{ flex: 1, minWidth: 0 }}>
            <div style={{ fontSize: 14, fontWeight: 500, color: '#F2F1ED', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{obra.nombre}</div>
            {isMobile && <div style={{ fontSize: 11, color: 'rgba(255,255,255,0.35)', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{obra.cliente}</div>}
          </div>
          {!isMobile && <span style={{ fontSize: 12, color: 'rgba(255,255,255,0.35)', whiteSpace: 'nowrap', flexShrink: 0 }}>{obra.cliente}</span>}

          {/* Estado editable */}
          <div style={{ position: 'relative', flexShrink: 0 }}>
            <button ref={estadoBtnRef} onClick={toggleEditEstado} style={{ fontSize: 11, padding: '3px 10px', borderRadius: 20, background: 'transparent', border: `1px solid ${accentColor}`, color: accentColor, cursor: 'pointer', fontWeight: 600, letterSpacing: '0.05em' }}>
              {e.label.toUpperCase()}
            </button>
            {editEstado && estadoMenuPos && createPortal(
              <>
                <div onClick={() => setEditEstado(false)} style={{ position: 'fixed', inset: 0, zIndex: 99998 }} />
                <div style={{ position: 'fixed', top: estadoMenuPos.top, right: estadoMenuPos.right, background: '#2A2A28', border: '1px solid rgba(255,255,255,0.1)', borderRadius: 10, boxShadow: '0 12px 32px rgba(0,0,0,.4)', padding: 6, zIndex: 99999, minWidth: 160 }}>
                  {Object.entries(ESTADOS_OBRA).map(([k, v]) => (
                    <div key={k} onClick={() => { onSave({ ...obra, estado: k }); setEditEstado(false); }}
                      style={{ padding: '7px 12px', borderRadius: 7, cursor: 'pointer', fontSize: 13, fontWeight: obra.estado === k ? 500 : 400, background: obra.estado === k ? 'rgba(255,255,255,0.08)' : 'transparent', color: STATUS_ACCENT[k] || '#F2F1ED' }}>
                      {v.label}
                    </div>
                  ))}
                </div>
              </>,
              document.body
            )}
          </div>

          {/* Botón compartir */}
          <button onClick={() => setShowCompartir(true)} style={{ flexShrink: 0, padding: '5px 12px', borderRadius: 9, border: '1px solid rgba(255,255,255,0.15)', background: 'rgba(255,255,255,0.07)', color: 'rgba(255,255,255,0.7)', fontSize: 12, cursor: 'pointer', fontWeight: 500, display: 'flex', alignItems: 'center', gap: 5 }}>
            <Icon name="people" size={13} />{!isMobile && ' Compartir'}
          </button>
        </div>

        {/* Tabs arriba — solo escritorio */}
        {!isMobile && (
          <div className="no-scrollbar" style={{ position: 'relative', zIndex: 2, display: 'flex', padding: '0 22px', overflowX: 'auto' }}>
            {tabs.map(t => (
              <button key={t.id} onClick={() => { onFlush?.(); setTab(t.id); }} style={{
                padding: '11px 16px', background: 'none', border: 'none',
                borderBottom: `2px solid ${tab === t.id ? accentColor : 'transparent'}`,
                cursor: 'pointer', fontSize: 13, whiteSpace: 'nowrap', flexShrink: 0,
                fontWeight: tab === t.id ? 500 : 400,
                color: tab === t.id ? '#F2F1ED' : 'rgba(255,255,255,0.32)',
                transition: 'all .15s',
              }}>
                {t.label}
              </button>
            ))}
          </div>
        )}
      </div>

      {/* Contenido */}
      <div style={{ flex: 1, overflowY: 'auto', overflowX: 'hidden', padding: pad, background: '#F2F1ED', minHeight: 0 }}>
        <div key={tab} className="fade">
          {tab === 'inspecciones' && <ModuloInspecciones obra={obra} onSave={onSave} />}
          {tab === 'incidencias'  && <ModuloIncidencias  obra={obra} onSave={onSave} />}
          {tab === 'calidad'      && <ModuloCalidad obra={obra} onSave={onSave} />}
          {tab === 'actavo'       && <ModuloActaVO obra={obra} onSave={onSave} />}
          {tab === 'seguimiento'  && <ModuloSeguimiento obra={obra} onSave={onSave} />}
          {tab === 'anotaciones'  && <ModuloApuntes obra={obra} onSave={onSave} />}
        </div>
      </div>

      {/* Tabs abajo — solo móvil */}
      {isMobile && (
        <div style={{ display: 'flex', background: '#1C1C1A', borderTop: '1px solid rgba(255,255,255,0.08)', flexShrink: 0, paddingBottom: 'env(safe-area-inset-bottom)' }}>
          {tabs.map(t => {
            const activo = tab === t.id;
            return (
              <button key={t.id} onClick={() => { onFlush?.(); setTab(t.id); }} style={{ flex: 1, background: 'none', border: 'none', borderTop: `2px solid ${activo ? accentColor : 'transparent'}`, cursor: 'pointer', padding: '11px 2px 12px', color: activo ? '#F2F1ED' : 'rgba(255,255,255,0.4)', fontSize: 11.5, fontWeight: activo ? 600 : 400, letterSpacing: '0.01em' }}>
                {t.short}
              </button>
            );
          })}
        </div>
      )}
    </div>
    {showCompartir && <ModalCompartir obra={obra} user={user} onClose={() => setShowCompartir(false)} />}
  </>
  );
}

// ─── Fondo arquitectónico animado (login + splash) ──────────────────────────
const FondoArquitectonico = memo(function FondoArquitectonico() {
  return (
    <>
      {/* Auroras de color */}
      <div className="auro auro-1" />
      <div className="auro auro-2" />
      <div className="auro auro-3" />
      {/* Malla técnica desplazándose */}
      <div className="arch-grid" />
      {/* Línea de escaneo */}
      <div className="scan" style={{ top: 0 }} />

      {/* Plano técnico grande girando lento (arriba derecha) */}
      <svg className="arch-shape" style={{ top: '-80px', right: '-80px', width: 380, height: 380, animation: 'rotateSlow 60s linear infinite' }} viewBox="0 0 200 200">
        <circle className="arch-line arch-dash" cx="100" cy="100" r="90" strokeWidth="0.6" />
        <circle className="arch-line" cx="100" cy="100" r="62" strokeWidth="0.5" />
        <circle className="arch-line-accent" cx="100" cy="100" r="34" strokeWidth="0.7" />
        <line className="arch-line" x1="10" y1="100" x2="190" y2="100" strokeWidth="0.4" />
        <line className="arch-line" x1="100" y1="10" x2="100" y2="190" strokeWidth="0.4" />
      </svg>

      {/* Estructura de planos (abajo izquierda) flotando */}
      <svg className="arch-shape" style={{ bottom: '-40px', left: '-30px', width: 320, height: 320, animation: 'floatY 11s ease-in-out infinite' }} viewBox="0 0 200 200">
        <rect className="arch-line" x="30" y="30" width="120" height="120" strokeWidth="0.6" />
        <rect className="arch-line" x="50" y="50" width="120" height="120" strokeWidth="0.5" />
        <rect className="arch-line-accent" x="40" y="40" width="120" height="120" strokeWidth="0.6" />
        <line className="arch-line arch-dash" x1="30" y1="30" x2="170" y2="170" strokeWidth="0.4" />
      </svg>

      {/* Compás / triángulo girando (centro) */}
      <svg className="arch-shape" style={{ top: '38%', left: '18%', width: 200, height: 200, animation: 'rotateSlowRev 48s linear infinite', opacity: 0.7 }} viewBox="0 0 200 200">
        <polygon className="arch-line" points="100,20 180,170 20,170" strokeWidth="0.5" />
        <polygon className="arch-line-accent arch-dash" points="100,55 150,150 50,150" strokeWidth="0.6" />
        <circle className="arch-line" cx="100" cy="20" r="5" strokeWidth="0.6" />
      </svg>

      {/* Acotaciones flotando (derecha) */}
      <svg className="arch-shape" style={{ top: '20%', right: '12%', width: 160, height: 240, animation: 'drift1 14s ease-in-out infinite' }} viewBox="0 0 100 160">
        <line className="arch-line" x1="20" y1="10" x2="20" y2="150" strokeWidth="0.5" />
        <line className="arch-line" x1="15" y1="10" x2="25" y2="10" strokeWidth="0.5" />
        <line className="arch-line" x1="15" y1="150" x2="25" y2="150" strokeWidth="0.5" />
        <line className="arch-line-accent" x1="20" y1="80" x2="80" y2="80" strokeWidth="0.5" />
        <circle className="arch-line-accent" cx="80" cy="80" r="3" strokeWidth="0.6" />
      </svg>

      {/* Hexágono lento (abajo derecha) */}
      <svg className="arch-shape" style={{ bottom: '8%', right: '20%', width: 140, height: 140, animation: 'drift2 18s ease-in-out infinite' }} viewBox="0 0 100 100">
        <polygon className="arch-line" points="50,8 88,29 88,71 50,92 12,71 12,29" strokeWidth="0.6" />
        <polygon className="arch-line-accent arch-dash" points="50,22 76,36 76,64 50,78 24,64 24,36" strokeWidth="0.5" />
      </svg>
    </>
  );
});

// ─── Pantalla de bienvenida (splash al abrir) ───────────────────────────────
function SplashScreen({ saliendo }) {
  const logoSrc = `data:image/png;base64,${LOGO_PLAAT_BLANC_B64}`;
  return (
    <div className={`splash-wrap${saliendo ? ' out' : ''}`}>
      {/* Logo central amb un brillo que recorre les lletres */}
      <div style={{ position: 'relative', textAlign: 'center', zIndex: 3 }}>
        <div className="spl-logo-wrap">
          <img src={logoSrc} alt="Plaat" className="spl-logo-img" />
          <div className="spl-logo-shine" style={{ WebkitMaskImage: `url(${logoSrc})`, maskImage: `url(${logoSrc})` }} />
        </div>
        <div className="splash-bar" style={{ width: 160, margin: '22px auto 0' }} />
        <div className="splash-sub">BIENVENIDO · DEO · ARQUITECTURA TÉCNICA</div>
      </div>
    </div>
  );
}

function LoginScreen() {
  const [email, setEmail]     = useState('');
  const [pass,  setPass]      = useState('');
  const [error, setError]     = useState('');
  const [loading, setLoading] = useState(false);

  async function entrar() {
    if (!email.trim() || !pass) return;
    setLoading(true); setError('');
    try {
      await window.auth.signIn(email.trim(), pass);
      // el cambio de sesión actualiza el estado en App automáticamente
    } catch (e) {
      setError('Correo o contraseña incorrectos.');
      setLoading(false);
    }
  }

  const onKey = e => { if (e.key === 'Enter') entrar(); };

  return (
    <div className="login-bg" style={{ minHeight: '100vh', display: 'flex', alignItems: 'center', justifyContent: 'center', background: 'radial-gradient(circle at 30% 20%, #232320 0%, #1C1C1A 55%, #161614 100%)', padding: 20 }}>
      <style>{CSS}</style>
      <FondoArquitectonico />

      <div className="login-card" style={{ position: 'relative', zIndex: 2, background: 'rgba(255,255,255,0.97)', borderRadius: 18, padding: '38px 32px', width: 380, maxWidth: '100%', boxShadow: '0 30px 80px rgba(0,0,0,0.45), 0 2px 0 rgba(255,255,255,0.05) inset', backdropFilter: 'blur(8px)' }}>
        <div className="login-logo" style={{ fontSize: 28, fontWeight: 700, letterSpacing: '0.1em', color: '#141412', display: 'flex', alignItems: 'baseline', gap: 8 }}>
          PLAAT
          <span style={{ fontSize: 14, fontWeight: 400, color: '#5A7D5A' }}>.</span>
        </div>
        <div className="login-underline" style={{ height: 3, background: 'linear-gradient(90deg, #5A7D5A, #8AA88A)', borderRadius: 2, margin: '8px 0 6px' }} />
        <div style={{ fontSize: 11.5, letterSpacing: '0.18em', color: '#9B9B97', marginBottom: 28, fontWeight: 400 }}>DEO · ARQUITECTURA TÉCNICA</div>

        <div className="login-row r1" style={{ marginBottom: 12 }}>
          <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Correo</label>
          <input type="email" autoFocus value={email} onChange={e => setEmail(e.target.value)} onKeyDown={onKey} placeholder="tu@correo.com" />
        </div>
        <div className="login-row r2" style={{ marginBottom: 18 }}>
          <label style={{ fontSize: 12, fontWeight: 500, color: '#52524E', display: 'block', marginBottom: 5 }}>Contraseña</label>
          <input type="password" value={pass} onChange={e => setPass(e.target.value)} onKeyDown={onKey} placeholder="••••••••" />
        </div>

        {error && <div className="fade" style={{ fontSize: 12, color: '#8A1F1F', background: '#FDECEC', borderRadius: 8, padding: '8px 11px', marginBottom: 14 }}>{error}</div>}

        <div className="login-row r3 shimmer-btn" style={{ borderRadius: 8 }}>
          <Btn primary full onClick={entrar} disabled={loading || !email.trim() || !pass}>
            {loading ? 'Entrando…' : 'Entrar'}
          </Btn>
        </div>

        <div className="login-row r4" style={{ fontSize: 11, color: '#A5A5A0', marginTop: 18, textAlign: 'center', lineHeight: 1.5 }}>
          Acceso restringido al equipo de PLAAT.<br />Si no tienes cuenta, pídela al administrador.
        </div>
      </div>
    </div>
  );
}

// ─── App principal ────────────────────────────────────────────────────────────

export default function App() {
  const isMobile = useIsMobile();
  const [user,       setUser]       = useState(undefined);
  const [obras,      setObras]      = useState([]);
  const [loading,    setLoading]    = useState(true);
  const [nav,        setNav]        = useState('alertas');
  const [obraActiva, setObraActiva] = useState(null);
  const [tabInicialObra, setTabInicialObra] = useState(null);
  const [newVersion, setNewVersion] = useState(false);
  const [xarxa, setXarxa] = useState({ online: true, pendents: 0, sincronitzant: false });
  const desatTimers  = useRef({});
  const desatPendent = useRef({});
  const meuUltimaEscripturaVO = useRef({}); // obraId -> timestamp (ms) de l'última escriptura pròpia a actas_vo — distingeix l'eco del temps real d'un canvi fet des d'una altra sessió
  const userCarregatRef = useRef(null); // id d'usuari pel qual ja s'han carregat les obres

  // No perdre res en tancar la pestanya
  useEffect(() => {
    const abans = () => {
      Object.keys(desatPendent.current).forEach(id => {
        clearTimeout(desatTimers.current[id]);
        const p = desatPendent.current[id];
        if (p) saveUnaObra(p.updated, p.lista, p.anterior).catch(() => {});
      });
      desatPendent.current = {};
    };
    window.addEventListener('beforeunload', abans);
    document.addEventListener('visibilitychange', () => { if (document.hidden) abans(); });
    return () => window.removeEventListener('beforeunload', abans);
  }, [obras]);

  // Estat de connexió i cua de sincronització
  useEffect(() => {
    if (!window.db?.onCanviXarxa) return;
    setXarxa(window.db.estatXarxa());
    return window.db.onCanviXarxa(setXarxa);
  }, []);

  // Detectar nou deployment de la PWA
  useEffect(() => {
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.ready.then(reg => {
        reg.addEventListener('updatefound', () => {
          const newSW = reg.installing;
          if (newSW) {
            newSW.addEventListener('statechange', () => {
              if (newSW.state === 'installed' && navigator.serviceWorker.controller) {
                setNewVersion(true);
              }
            });
          }
        });
        // Comprovar si ja hi ha una actualització pendent
        if (reg.waiting && navigator.serviceWorker.controller) {
          setNewVersion(true);
        }
      });
    }
  }, []);
  const [showNueva,  setShowNueva]  = useState(false);
  const [obraEditar,   setObraEditar]   = useState(null);
  const [obraEliminar, setObraEliminar] = useState(null);
  const [showBackup,   setShowBackup]   = useState(false);
  const [showMapaObras, setShowMapaObras] = useState(false);
  const [splash,       setSplash]       = useState(true);   // pantalla de bienvenida
  const [splashOut,    setSplashOut]    = useState(false);  // fase de desvanecido

  // Splash de bienvenida: dura 3s en total (2.5s fix + 0.5s de fos de sortida)
  useEffect(() => {
    const t1 = setTimeout(() => setSplashOut(true), 2500);
    const t2 = setTimeout(() => setSplash(false), 3000);
    return () => { clearTimeout(t1); clearTimeout(t2); };
  }, []);
  const [importando,   setImportando]   = useState(false);
  const [backupMsg,    setBackupMsg]    = useState('');
  const [driveToken,   setDriveToken]   = useState(null);
  const [backupAuto,   setBackupAuto]   = useState(false); // true mientras hace backup automático

  const GDRIVE_CLIENT_ID = '517770541554-rbp3cnlas227d38svonvc5cpt608cr2p.apps.googleusercontent.com';
  const GDRIVE_SCOPE     = 'https://www.googleapis.com/auth/drive.file';
  const BACKUP_KEY       = 'plaat_last_backup'; // localStorage para recordar fecha

  // ── Lógica Google Drive ───────────────────────────────────────────────────
  function cargarGoogleAPI() {
    return new Promise((res, rej) => {
      if (window.google?.accounts?.oauth2) { res(); return; }
      const s = document.createElement('script');
      s.src = 'https://accounts.google.com/gsi/client';
      s.onload = () => res(); s.onerror = () => rej(new Error('No se pudo cargar Google API'));
      document.head.appendChild(s);
    });
  }

  async function obtenerToken() {
    if (driveToken) return driveToken;
    await cargarGoogleAPI();
    return new Promise((res, rej) => {
      const client = window.google.accounts.oauth2.initTokenClient({
        client_id: GDRIVE_CLIENT_ID,
        scope: GDRIVE_SCOPE,
        callback: (resp) => {
          if (resp.error) { rej(new Error(resp.error)); return; }
          setDriveToken(resp.access_token);
          res(resp.access_token);
        },
      });
      client.requestAccessToken();
    });
  }

  async function subirADrive(token, nombreArchivo, contenidoJson) {
    // 1. Busca o crea carpeta "PLAAT DEO Backups"
    const buscarCarpeta = await fetch(
      `https://www.googleapis.com/drive/v3/files?q=name%3D'PLAAT+DEO+Backups'+and+mimeType%3D'application%2Fvnd.google-apps.folder'+and+trashed%3Dfalse&fields=files(id,name)`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    const resCarpeta = await buscarCarpeta.json();
    let carpetaId;
    if (resCarpeta.files && resCarpeta.files.length > 0) {
      carpetaId = resCarpeta.files[0].id;
    } else {
      const crearCarpeta = await fetch('https://www.googleapis.com/drive/v3/files', {
        method: 'POST',
        headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
        body: JSON.stringify({ name: 'PLAAT DEO Backups', mimeType: 'application/vnd.google-apps.folder' }),
      });
      const nuevaCarpeta = await crearCarpeta.json();
      carpetaId = nuevaCarpeta.id;
    }

    // 2. Sube el archivo JSON
    const metadata = { name: nombreArchivo, mimeType: 'application/json', parents: [carpetaId] };
    const form = new FormData();
    form.append('metadata', new Blob([JSON.stringify(metadata)], { type: 'application/json' }));
    form.append('file', new Blob([contenidoJson], { type: 'application/json' }));
    const subir = await fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}` },
      body: form,
    });
    if (!subir.ok) throw new Error(`Error al subir: ${subir.status}`);
    return await subir.json();
  }

  async function exportarBackup(auto = false) {
    try {
      const timestamp = new Date().toISOString().slice(0, 10);
      const json = JSON.stringify({ version: 2, fecha: new Date().toISOString(), obras }, null, 2);
      const nombreArchivo = `PLAAT_DEO_backup_${timestamp}.json`;

      // Siempre descarga local también
      const blob = new Blob([json], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url; a.download = nombreArchivo;
      document.body.appendChild(a); a.click();
      document.body.removeChild(a); URL.revokeObjectURL(url);

      // Sube a Google Drive
      const token = await obtenerToken();
      await subirADrive(token, nombreArchivo, json);

      // Guarda fecha del último backup
      localStorage.setItem(BACKUP_KEY, new Date().toISOString());

      const kb = Math.round(json.length / 1024);
      setBackupMsg(`✓ Backup guardado en Google Drive y descargado localmente. ${obras.length} obras, ${kb} KB`);
    } catch (e) {
      if (e.message === 'popup_closed_by_user' || e.message?.includes('popup')) {
        setBackupMsg('Cancelado — ventana de Google cerrada.');
      } else {
        // Si falla Drive, al menos la descarga local ya se hizo
        setBackupMsg(`✓ Descargado localmente (Google Drive falló: ${e.message})`);
      }
    }
    setBackupAuto(false);
  }

  // Sesión
  useEffect(() => {
    if (!window.auth) { setUser({ local: true, id: 'local' }); return; }
    window.auth.getUser().then(u => setUser(u || null));
    window.auth.onChange(u => {
      setUser(u || null);
      // Limpiar estado al cambiar de usuario
      if (!u) {
        setObras([]);
        setObraActiva(null);
        setNav('alertas');
        userCarregatRef.current = null;
      }
    });
  }, []);

  // Cargar obras cuando hay usuario
  useEffect(() => {
    if (!user) return;
    const userId = user.id || user.sub || 'local';
    // Supabase revalida la sessió sola cada cop que la pestanya torna a estar visible,
    // i això refa disparar `onChange` encara que sigui el mateix usuari — sense aquest
    // guard, tornar a l'app recarregava totes les obres de zero cada cop (flaix molest).
    if (userCarregatRef.current === userId) return;
    userCarregatRef.current = userId;
    cargarObras(userId);
    // Asegura que este usuario tiene fila en "perfiles" (si no, al compartir una obra con él
    // sale su ID truncado en vez de su nombre/email en la lista de "Con acceso"). Se hace en
    // cada login porque no hay ningún otro sitio donde se cree esta fila.
    if (user.email && !user.local) {
      window.db?.upsertPerfil?.(userId, user.email).catch(() => {});
    }
  }, [user]);



  async function importarBackup(file) {
    setImportando(true); setBackupMsg('');
    try {
      const text = await file.text();
      const data = JSON.parse(text);
      const lista = data.obras || (Array.isArray(data) ? data : []);
      if (!lista.length) { setBackupMsg('El archivo no contiene obras válidas.'); setImportando(false); return; }
      const userId = user?.id || user?.sub || 'local';
      for (const o of lista) {
        await window.db.upsertObra(obraRow(o, userId));
        for (const inc of (o.incidencias || [])) await window.db.upsertModulo('incidencias', { id: inc.id, obra_id: o.id, data: inc, updated_at: now() });
        if (o.actaVO) await window.db.upsertModulo('actas_vo', { id: o.id + '_vo', obra_id: o.id, data: o.actaVO, updated_at: now() });
        for (const acta of (o.actasInsp || [])) await window.db.upsertModulo('actas_insp', { id: acta.id, obra_id: o.id, data: acta, updated_at: now() });
        for (const nota of (o.apuntes || [])) await window.db.upsertModulo('notas', { id: nota.id, obra_id: o.id, data: nota, updated_at: now() });
        if (o.materiales?.length || o.seguimientoCQ?.length || o.materialesCQ?.length || o.certificacionesCQ?.length) await window.db.upsertModulo('calidad', { id: o.id + '_cal', obra_id: o.id, data: { materiales: o.materiales || [], seguimientoCQ: o.seguimientoCQ || [], materialesCQ: o.materialesCQ || [], certificacionesCQ: o.certificacionesCQ || [] }, updated_at: now() });
      }
      await cargarObras(userId);
      localStorage.setItem(BACKUP_KEY, new Date().toISOString());
      setBackupMsg(`✓ Restauradas ${lista.length} obras correctamente.`);
    } catch(e) { setBackupMsg('Error al importar: ' + e.message); }
    setImportando(false);
  }

  // ── Helpers para separar datos por módulo ──────────────────────────────────
  function obraRow(o, userId) {
    return {
      id: o.id,
      user_id: userId,
      data: {
        nombre: o.nombre, cliente: o.cliente, direccion: o.direccion,
        responsable: o.responsable, estado: o.estado, tipo: o.tipo,
        diasVisita: o.diasVisita, emplazamiento: o.emplazamiento,
        propiedad: o.propiedad, proyectista: o.proyectista,
        direccionObra: o.direccionObra, constructora: o.constructora,
        deoFirmante: o.deoFirmante, numActaSeq: o.numActaSeq,
        fechaCFO: o.fechaCFO || '',
        fases: o.fases, disciplinas: o.disciplinas, lotes: o.lotes,
        hormigonModo: o.hormigonModo || 'unico', hormigonBloques: o.hormigonBloques || [],
        creadaEn: o.creadaEn,
        climaLat: o.climaLat, climaLon: o.climaLon,
        geoLat: o.geoLat, geoLon: o.geoLon,
        logoClienteB64: o.logoClienteB64 || '',
        seguimientoNextNum: o.seguimientoNextNum || 1,
        seguimientoTematicas: o.seguimientoTematicas || TEMATICAS_SEG_DEF,
        seguimientoFase: o.seguimientoFase || 'obra',
        seguimientoTematicasPorFase: o.seguimientoTematicasPorFase || null,
        seguimientoDirectorio: o.seguimientoDirectorio || [],
      },
      updated_at: now(),
    };
  }

  function rowToObra(row, modulos) {
    const d = row.data || {};
    return {
      id: row.id,
      nombre: d.nombre, cliente: d.cliente, direccion: d.direccion,
      responsable: d.responsable, estado: normalitzarEstatObra(d.estado), tipo: d.tipo,
      diasVisita: d.diasVisita, emplazamiento: d.emplazamiento,
      propiedad: d.propiedad, proyectista: d.proyectista,
      direccionObra: d.direccionObra, constructora: d.constructora,
      deoFirmante: d.deoFirmante, numActaSeq: d.numActaSeq,
      fechaCFO: d.fechaCFO || '',
      fases: d.fases || [], disciplinas: d.disciplinas || [],
      lotes: d.lotes || [], creadaEn: d.creadaEn,
      hormigonModo: d.hormigonModo || 'unico', hormigonBloques: d.hormigonBloques || [],
      climaLat: d.climaLat, climaLon: d.climaLon,
      geoLat: d.geoLat, geoLon: d.geoLon,
      logoClienteB64: d.logoClienteB64 || '',
      seguimientoNextNum: d.seguimientoNextNum || 1,
      seguimientoTematicas: d.seguimientoTematicas || TEMATICAS_SEG_DEF,
      seguimientoFase: d.seguimientoFase || 'obra',
      seguimientoTematicasPorFase: d.seguimientoTematicasPorFase || null,
      seguimientoDirectorio: d.seguimientoDirectorio || [],
      incidencias: (modulos?.incidencias || []).map(r => r.data),
      actaVO: modulos?.actas_vo?.[0]?.data || null,
      actasInsp: (modulos?.actas_insp || []).map(r => r.data),
      apuntes: (modulos?.notas || []).map(r => r.data),
      materiales: modulos?.calidad?.[0]?.data?.materiales || [],
      seguimientoCQ: modulos?.calidad?.[0]?.data?.seguimientoCQ || [],
      materialesCQ: modulos?.calidad?.[0]?.data?.materialesCQ || [],
      certificacionesCQ: modulos?.calidad?.[0]?.data?.certificacionesCQ || [],
      seguimientoPuntos:    (modulos?.seguimiento_puntos    || []).map(r => r.data),
      seguimientoReuniones: (modulos?.seguimiento_reuniones || []).map(r => r.data),
    };
  }

  // ── Migración automática: storage antiguo → tablas nuevas ─────────────────
  async function migrarSiNecesario(userId) {
    // Migración desactivada — los datos ya están en Supabase.
    return false;
  }

  // Reescriu a Supabase l'estat de les obres que encara tenen un valor antic
  // (MIGRACIO_ESTADOS_OBRA) — fire-and-forget, no bloqueja la càrrega del tauler.
  async function migrarEstatsObra(rows, userId) {
    if (!window.db) return;
    const afectades = rows.filter(r => MIGRACIO_ESTADOS_OBRA[r.data?.estado]);
    for (const r of afectades) {
      try {
        await window.db.upsertObra({ id: r.id, user_id: userId, data: { ...r.data, estado: MIGRACIO_ESTADOS_OBRA[r.data.estado] }, updated_at: now() });
      } catch (e) { console.error('Error migrant estat obra', r.id, e); }
    }
  }

  // ── Cargar todas las obras del usuario ────────────────────────────────────
  // OPTIMIZADO: carga rápida en 2 fases
  // Fase 1 (inmediata): metadatos de obras → mostrar tablero
  // Fase 2 (segundo plano): módulos de cada obra → enriquecer cards
  async function cargarObras(userId) {
    if (!window.db) return;
    setLoading(true);
    try {
      await migrarSiNecesario(userId);
      const rows = await window.db.getObras();
      // FASE 1: mostrar obras inmediatamente con datos básicos
      const obrasParciales = rows.map(row => ({
        ...rowToObra(row, {}),
        _rol: 'deo',
        _cargando: true,
      }));
      setObras(obrasParciales);
      setLoading(false);
      // Reescriu en segon pla, a Supabase, els estats antics ('en_curso'/'pendiente', eliminats
      // a favor de les noves fases d'obra) — en pantalla ja es veuen bé a l'instant perquè
      // rowToObra() els normalitza en llegir; això és només perquè quedin corregits de debò.
      migrarEstatsObra(rows, userId);

      // FASE 2: TODOS los módulos de TODAS las obras en 6 consultas totales
      // (antes: 6 consultas POR obra → con 10 obras eran 60 idas y vueltas)
      const ids = rows.map(r => r.id);
      const [incsAll, vosAll, inspsAll, notasAll, calAll, segPuntosAll, segReunionesAll, roles] = await Promise.all([
        window.db.getModulosBatch('incidencias', ids),
        window.db.getModulosBatch('actas_vo',    ids),
        window.db.getModulosBatch('actas_insp',  ids),
        window.db.getModulosBatch('notas',       ids),
        window.db.getModulosBatch('calidad',     ids),
        // .catch(): mientras no se haya ejecutado la migración SQL que crea estas dos
        // tablas (supabase/migrations/2026-11-20_seguimiento.sql), que fallen no debe
        // tirar abajo la carga de TODAS las obras — se degrada a "sin seguimiento todavía".
        window.db.getModulosBatch('seguimiento_puntos',    ids).catch(() => ({})),
        window.db.getModulosBatch('seguimiento_reuniones', ids).catch(() => ({})),
        window.db.getRolesUsuario(userId),
      ]);
      const obrasCompletas = rows.map(row => ({
        ...rowToObra(row, {
          incidencias: incsAll[row.id]  || [],
          actas_vo:    vosAll[row.id]   || [],
          actas_insp:  inspsAll[row.id] || [],
          notas:       notasAll[row.id] || [],
          calidad:     calAll[row.id]   || [],
          seguimiento_puntos:    segPuntosAll[row.id]    || [],
          seguimiento_reuniones: segReunionesAll[row.id] || [],
        }),
        _rol: roles[row.id] || 'deo',
      }));
      setObras(obrasCompletas);
      setTimeout(() => migrarFotosAntiguas(obrasCompletas), 2000);
      setTimeout(() => migrarSeguimientoGlobalAntiguo(rows, obrasCompletas, userId), 2500);
    } catch (e) { console.error('Error cargando obras:', e); setLoading(false); }
  }

  // ── Migración de fotos antiguas (base64 → Storage) en segundo plano ────────
  async function migrarFotosAntiguas(listaObras) {
    if (!window.db?.subirFoto) return;
    let hayActualizaciones = false;
    const basePublic = `${window._supabaseUrl}/storage/v1/object/public/plaat-fotos/`;

    // Helper: comprova si una URL és signada (caduca) o pública (no caduca)
    const esUrlSignada = url => url && (url.includes('/sign/') || url.includes('token='));
    // Helper: reconstrueix URL pública a partir del path
    const urlPublica = path => path ? basePublic + path : null;

    for (const obra of listaObras) {
      let obraModificada = false;
      const incidenciasNuevas = [];

      for (const inc of (obra.incidencias || [])) {
        let incModificada = false;
        const historialNuevo = await Promise.all((inc.historial || []).map(async h => {
          const adjuntosNuevos = await Promise.all((h.adjuntos || []).map(async a => {
            // Si té path, actualitzar a URL pública
            if (a.path && esUrlSignada(a.url || '')) {
              incModificada = true;
              return { ...a, url: urlPublica(a.path), data: undefined };
            }
            // Si té base64 però no path, pujar a Storage
            if (!a.path && !a.url && a.data && a.data.startsWith('data:image')) {
              try {
                const { path, url } = await window.db.subirFoto(obra.id, a.id || uid(), a.data);
                incModificada = true;
                return { ...a, path, url, data: undefined };
              } catch(e) { return a; }
            }
            return a;
          }));
          return incModificada ? { ...h, adjuntos: adjuntosNuevos } : h;
        }));

        if (incModificada) {
          const incActualizada = { ...inc, historial: historialNuevo };
          await window.db.upsertModulo('incidencias', { id: inc.id, obra_id: obra.id, data: incActualizada, updated_at: now() });
          incidenciasNuevas.push(incActualizada);
          obraModificada = true;
        } else {
          incidenciasNuevas.push(inc);
        }
      }

      // Migrar fotos de Acta VO — regenerar URLs signades caducades
      if (obra.actaVO?.secciones) {
        let voModificado = false;
        const seccionesNuevas = (obra.actaVO.secciones || []).map(sec => ({
          ...sec,
          temas: (sec.temas || []).map(t => ({
            ...t,
            entradas: (t.entradas || []).map(en => ({
              ...en,
              fotos: (en.fotos || []).map(f => {
                // Si té path i URL signada caducada → URL pública
                if (f.path && esUrlSignada(f.url || '')) {
                  voModificado = true;
                  return { id: f.id, path: f.path, url: urlPublica(f.path) };
                }
                // Si té base64 però no path → marcar per pujar (ho ignorem ara, massa lent)
                return f;
              }),
            })),
          })),
        }));

        // Migrar fotos d'estat de l'obra
        const fotosEstat = (obra.actaVO.estadoObra?.fotos || []).map(f => {
          if (f.path && esUrlSignada(f.url || '')) {
            voModificado = true;
            return { id: f.id, path: f.path, url: urlPublica(f.path) };
          }
          return f;
        });

        if (voModificado) {
          const voActualizado = {
            ...obra.actaVO,
            secciones: seccionesNuevas,
            estadoObra: { ...(obra.actaVO.estadoObra || {}), fotos: fotosEstat },
          };
          await window.db.upsertModulo('actas_vo', { id: obra.id + '_vo', obra_id: obra.id, data: voActualizado, updated_at: now() });
          obraModificada = true;
        }
      }

      if (obraModificada) hayActualizaciones = true;
    }

    if (hayActualizaciones) {
      console.log('URLs de fotos migrades a públiques OK');
      const userId = user?.id || user?.sub;
      if (userId) cargarObras(userId);
    }
  }

  // ── Guardar obra: solo la parte que cambió ─────────────────────────────────
  async function saveUnaObra(obra, lista, anterior) {
    if (!window.db || !user) return;
    // PROTECCIÓ CRÍTICA: mai guardar si l'obra encara s'està carregant (Fase 1)
    // En Fase 1 els mòduls són null/buits i sobreescriurien dades reals a Supabase
    if (obra._cargando) {
      console.warn('saveUnaObra bloquejat: obra en fase de càrrega', obra.id);
      return;
    }
    try {
      const userId = user.id || user.sub;
      // Datos generales de la obra — siempre se guarda (es ligero, sin módulos)
      await window.db.upsertObra(obraRow(obra, userId));

      // Si no hay referencia "anterior", guardamos todo (compatibilidad)
      const prev = anterior || {};

      // Incidencias: solo las que cambiaron (comparación por referencia)
      const incActuales = obra.incidencias || [];
      const incAnteriores = prev.incidencias || [];
      const incCambiadas = incActuales.filter(inc => {
        const old = incAnteriores.find(i => i.id === inc.id);
        return !old || old !== inc;
      });
      for (const inc of incCambiadas) {
        await window.db.upsertModulo('incidencias', { id: inc.id, obra_id: obra.id, data: inc, updated_at: now() });
      }

      // Acta VO: solo si cambió respecto a la anterior
      // PROTECCIÓ: mai guardar si l'obra està en fase de càrrega (_cargando)
      // PROTECCIÓ: mai sobreescriure amb null/undefined (significaria que els mòduls no s'han carregat encara)
      if (!obra._cargando && obra.actaVO !== undefined && obra.actaVO !== null && obra.actaVO !== prev.actaVO) {
        // Marcar el moment abans d'enviar: si el temps real ens retorna l'eco
        // d'aquest mateix guardat, no l'hem de confondre amb un canvi extern.
        meuUltimaEscripturaVO.current[obra.id] = Date.now();
        await window.db.upsertModulo('actas_vo', { id: obra.id + '_vo', obra_id: obra.id, data: obra.actaVO, updated_at: now() });
      }

      // Actas Inspección: solo las que cambiaron
      const actasInsp = obra.actasInsp || [];
      const actasAnteriores = prev.actasInsp || [];
      const actasCambiadas = actasInsp.filter(acta => {
        const old = actasAnteriores.find(a => a.id === acta.id);
        return !old || old !== acta;
      });
      for (const acta of actasCambiadas) {
        await window.db.upsertModulo('actas_insp', { id: acta.id, obra_id: obra.id, data: acta, updated_at: now() });
      }

      // Notas/Apuntes: solo las que cambiaron
      const apuntes = obra.apuntes || [];
      const apuntesAnteriores = prev.apuntes || [];
      const apuntesCambiados = apuntes.filter(nota => {
        const old = apuntesAnteriores.find(n => n.id === nota.id);
        return !old || old !== nota;
      });
      for (const nota of apuntesCambiados) {
        await window.db.upsertModulo('notas', { id: nota.id, obra_id: obra.id, data: nota, updated_at: now() });
      }

      // Seguimiento (puntos): solo los que cambiaron
      const segPuntos = obra.seguimientoPuntos || [];
      const segPuntosAnteriores = prev.seguimientoPuntos || [];
      const segPuntosCambiados = segPuntos.filter(p => {
        const old = segPuntosAnteriores.find(x => x.id === p.id);
        return !old || old !== p;
      });
      // try/catch propio: si las tablas `seguimiento_puntos`/`seguimiento_reuniones`
      // todavía no existen (migración SQL pendiente), que no se pueda guardar seguimiento
      // no debe impedir que se guarden el resto de cambios de la obra en este mismo ciclo.
      try {
        for (const p of segPuntosCambiados) {
          await window.db.upsertModulo('seguimiento_puntos', { id: p.id, obra_id: obra.id, data: p, updated_at: now() });
        }
      } catch (e) { console.error('Error guardando puntos de seguimiento:', e); }

      // Seguimiento (reuniones): solo las que cambiaron
      const segReuniones = obra.seguimientoReuniones || [];
      const segReunionesAnteriores = prev.seguimientoReuniones || [];
      const segReunionesCambiadas = segReuniones.filter(r => {
        const old = segReunionesAnteriores.find(x => x.id === r.id);
        return !old || old !== r;
      });
      try {
        for (const r of segReunionesCambiadas) {
          await window.db.upsertModulo('seguimiento_reuniones', { id: r.id, obra_id: obra.id, data: r, updated_at: now() });
        }
      } catch (e) { console.error('Error guardando reuniones de seguimiento:', e); }

      // Calidad: solo si cambió
      const calCambio = obra.materiales !== prev.materiales || obra.seguimientoCQ !== prev.seguimientoCQ || obra.materialesCQ !== prev.materialesCQ || obra.certificacionesCQ !== prev.certificacionesCQ;
      if (calCambio && (obra.materiales !== undefined || obra.seguimientoCQ !== undefined || obra.materialesCQ !== undefined || obra.certificacionesCQ !== undefined)) {
        await window.db.upsertModulo('calidad', { id: obra.id + '_cal', obra_id: obra.id, data: { materiales: obra.materiales || [], seguimientoCQ: obra.seguimientoCQ || [], materialesCQ: obra.materialesCQ || [], certificacionesCQ: obra.certificacionesCQ || [] }, updated_at: now() });
      }
    } catch (e) {
      console.error('Error guardando obra:', e);
      alert('No se pudieron guardar los cambios: ' + e.message);
    }
  }

  async function crearObra(data) {
    const obra = {
      id: uid(), nombre: data.nombre, cliente: data.cliente, direccion: data.direccion,
      responsable: data.responsable, diasVisita: data.diasVisita || [],
      emplazamiento: data.emplazamiento || '', propiedad: data.propiedad || '',
      proyectista: data.proyectista || '', direccionObra: data.direccionObra || '',
      constructora: data.constructora || '', deoFirmante: data.deoFirmante || '',
      fechaCFO: data.fechaCFO || '', logoClienteB64: data.logoClienteB64 || '',
      numActaSeq: 0, estado: 'proyecto',
      disciplinas: [], lotes: [], incidencias: [], apuntes: [],
      materiales: [], seguimientoCQ: [], materialesCQ: [], certificacionesCQ: [], actasInsp: [],
      seguimientoNextNum: 1, seguimientoTematicas: TEMATICAS_SEG_DEF, seguimientoPuntos: [], seguimientoReuniones: [],
      seguimientoFase: 'obra', seguimientoTematicasPorFase: null, seguimientoDirectorio: [],
      creadaEn: now(), _rol: 'owner',
    };
    const lista = [obra, ...obras];
    setObras(lista);
    const userId = user?.id || user?.sub;
    try {
      // RPC atómica: crea obra + registra owner en una sola transacción
      const obraRow = {
        id: obra.id, user_id: userId,
        data: {
          nombre: obra.nombre, cliente: obra.cliente, direccion: obra.direccion,
          responsable: obra.responsable, estado: obra.estado, tipo: obra.tipo,
          diasVisita: obra.diasVisita, emplazamiento: obra.emplazamiento,
          propiedad: obra.propiedad, proyectista: obra.proyectista,
          direccionObra: obra.direccionObra, constructora: obra.constructora,
          deoFirmante: obra.deoFirmante, numActaSeq: obra.numActaSeq,
          fechaCFO: obra.fechaCFO || '', logoClienteB64: obra.logoClienteB64 || '',
          fases: obra.fases, disciplinas: obra.disciplinas, lotes: obra.lotes,
          creadaEn: obra.creadaEn,
        },
        updated_at: now(),
      };
      await window.db.crearObraConOwner(obra.id, obraRow.data);
    } catch(e) {
      console.error('Error creando obra:', e);
      alert('No se pudo guardar la obra: ' + e.message);
    }
    setShowNueva(false);
    setObraActiva(obra);
  }

  // La UI s'actualitza a l'instant; el desat s'agrupa a 700ms.
  // Escriure un paràgraf deixa de ser 200 escriptures a la BD i passa a ser una.
  function actualizarObra(updated) {
    const lista = obras.map(o => o.id === updated.id ? updated : o);
    setObras(lista);
    // Només actualitza obraActiva si ja hi érem — evita navegar-hi sense voler quan
    // s'edita una obra ràpidament des del tauler (p.ex. tocar un dia de visita a la targeta)
    setObraActiva(prev => (prev && prev.id === updated.id) ? updated : prev);

    if (!desatPendent.current[updated.id]) {
      desatPendent.current[updated.id] = { anterior: obras.find(o => o.id === updated.id) };
    }
    desatPendent.current[updated.id].updated = updated;
    desatPendent.current[updated.id].lista   = lista;

    clearTimeout(desatTimers.current[updated.id]);
    desatTimers.current[updated.id] = setTimeout(() => {
      const p = desatPendent.current[updated.id];
      if (!p) return;
      // No esborrem `desatPendent` fins que el guardat acaba: mentre està en curs,
      // `aplicarActaVOFresca` l'ha de seguir veient com a pendent (si no, un canvi
      // extern de temps real que arribi just en aquest interval es podria aplicar
      // a `obraActiva` un instant abans que el nostre propi guardat el torni a
      // sobreescriure — no es perd res a BD, però parpellejaria a la UI).
      saveUnaObra(p.updated, p.lista, p.anterior)
        .catch(e => console.error('Error desant:', e))
        .finally(() => { if (desatPendent.current[updated.id] === p) delete desatPendent.current[updated.id]; });
    }, 700);
  }

  // Desa immediatament tot el que quedi pendent (en sortir d'una obra o tancar)
  function desarPendentsAra() {
    Object.keys(desatPendent.current).forEach(id => {
      clearTimeout(desatTimers.current[id]);
      const p = desatPendent.current[id];
      delete desatPendent.current[id];
      if (p) saveUnaObra(p.updated, p.lista, p.anterior).catch(() => {});
    });
  }

  async function guardarEdicion(datos) {
    const updated = { ...obraEditar, ...datos };
    const anterior = obraEditar;
    const lista = obras.map(o => o.id === obraEditar.id ? updated : o);
    setObras(lista);
    await saveUnaObra(updated, lista, anterior);
    setObraEditar(null);
  }

  async function eliminarObra() {
    const id = obraEliminar.id;
    const lista = obras.filter(o => o.id !== id);
    setObras(lista);
    try {
      await window.db.deleteObra(id);
    } catch (e) { console.error('Error eliminando obra:', e); }
    setObraEliminar(null);
  }

  // ── Realtime: escuchar cambios mientras la app está abierta ───────────────
  useEffect(() => {
    if (!user || !window.db) return;
    const userId = user.id || user.sub;
    const unsub = window.db.subscribeListaObras(async () => {
      const rows = await window.db.getObras();
      const obrasCompletas = await Promise.all(rows.map(async row => {
        const [incs, vos, insps, notas, cal, segPuntos, segReuniones] = await Promise.all([
          window.db.getModulo('incidencias', row.id),
          window.db.getModulo('actas_vo', row.id),
          window.db.getModulo('actas_insp', row.id),
          window.db.getModulo('notas', row.id),
          window.db.getModulo('calidad', row.id),
          window.db.getModulo('seguimiento_puntos', row.id).catch(() => []),
          window.db.getModulo('seguimiento_reuniones', row.id).catch(() => []),
        ]);
        const rol = await window.db.getRolUsuario(row.id, userId);
        return { ...rowToObra(row, { incidencias: incs, actas_vo: vos, actas_insp: insps, notas, calidad: cal, seguimiento_puntos: segPuntos, seguimiento_reuniones: segReuniones }), _rol: rol };
      }));
      setObras(obrasCompletas);
    });
    return unsub;
  }, [user]);

  // Aplica una fila fresca d'`actas_vo` (vinguda d'un fetch o del temps real),
  // sempre en silenci — sense avisos a l'usuari. Si el guardat pendent
  // (debounce de 700ms) d'aquesta obra inclou realment un canvi d'`actaVO`
  // (no només d'un altre camp, com marcar un dia de visita des de la
  // targeta), deixem que guanyi l'edició pròpia en curs (com faria
  // qualsevol app sense edició col·laborativa en viu): no la sobreescrivim
  // ara, i el seu guardat normal seguirà el seu curs tot sol.
  function aplicarActaVOFresca(obraId, fresca) {
    const pendent = desatPendent.current[obraId];
    const pendentTocaVO = pendent && pendent.updated?.actaVO !== undefined && pendent.updated.actaVO !== pendent.anterior?.actaVO;
    if (pendentTocaVO) return;
    setObras(lista => lista.map(o => o.id === obraId ? { ...o, actaVO: fresca.data } : o));
    setObraActiva(prev => (prev && prev.id === obraId) ? { ...prev, actaVO: fresca.data } : prev);
  }

  // Temps real per a l'obra activa: detecta si l'Acta VO ha canviat a
  // Supabase mentre la teníem oberta (p.ex. una altra pestanya o dispositiu
  // que encara tenia una còpia antiga en memòria i ha fet un guardat).
  // Bug real que això corregeix: l'acta Nº42 sortia amb el contingut de la
  // Nº40 — una sessió desactualitzada va sobreescriure en silenci la feina
  // feta per a la Nº41. També refresquem en obrir l'obra, perquè `obras` es
  // carrega sencer un sol cop en entrar a l'app i no es torna a refrescar en
  // navegar-hi.
  useEffect(() => {
    if (!obraActiva?.id || !window.db?.subscribeObra) return;
    const obraId = obraActiva.id;

    (async () => {
      try {
        const rows = await window.db.getModulo('actas_vo', obraId);
        if (rows?.[0]) aplicarActaVOFresca(obraId, rows[0]);
      } catch {}
    })();

    const unsub = window.db.subscribeObra(obraId, async (tabla) => {
      if (tabla !== 'actas_vo') return;
      // Eco del nostre propi guardat (arriba quasi a l'instant): ignorar.
      if (Date.now() - (meuUltimaEscripturaVO.current[obraId] || 0) < 4000) return;
      try {
        const rows = await window.db.getModulo('actas_vo', obraId);
        if (rows?.[0]) aplicarActaVOFresca(obraId, rows[0]);
      } catch {}
    });
    return unsub;
  }, [obraActiva?.id]);

  // Realtime solo para lista de obras (nuevas obras de compañeros)
  // La obra activa NO usa Realtime — se actualiza solo desde estado local
  // Esto evita el bug de "elemento vuelve a aparecer tras borrar"

  // Calcular el contador del badge "Hoy"
  const stats = {
    total: obras.length,
    alertas: calcularAlertas(obras).total,
    incidencias: obras.reduce((s, o) => s + o.incidencias.filter(i => i.estado !== 'resuelta').length, 0),
  };

  // ── Portón de acceso ──
  // Pantalla de bienvenida al abrir la app
  if (splash) {
    return (
      <>
        <style>{CSS}</style>
        <SplashScreen saliendo={splashOut} />
      </>
    );
  }

  if (user === undefined) {
    return (
      <>
        <style>{CSS}</style>
        <div style={{ minHeight: '100vh', display: 'flex', alignItems: 'center', justifyContent: 'center', background: '#1C1C1A', color: 'rgba(255,255,255,0.5)', fontSize: 14 }}>Cargando…</div>
      </>
    );
  }
  if (user === null) {
    return (
      <>
        <style>{CSS}</style>
        <LoginScreen />
      </>
    );
  }

  // Vista detalle de obra
  const UpdateBanner = () => newVersion ? (
    <div style={{ position: 'fixed', top: 0, left: 0, right: 0, zIndex: 9999,
      background: '#1C1C1A', color: '#fff', padding: '10px 18px',
      paddingTop: 'calc(10px + env(safe-area-inset-top))',
      display: 'flex', alignItems: 'center', gap: 12, fontSize: 13 }}>
      <span style={{ flex: 1, display: 'flex', alignItems: 'center', gap: 7 }}><Icon name="refresh" size={14} /> Nueva versión de PLAAT disponible</span>
      <button onClick={() => { setNewVersion(false); window.location.reload(); }}
        style={{ background: '#fff', color: '#1C1C1A', border: 'none', borderRadius: 8,
          padding: '5px 14px', fontWeight: 600, cursor: 'pointer', fontSize: 12 }}>
        Actualizar ahora
      </button>
      <button onClick={() => setNewVersion(false)}
        style={{ background: 'none', border: 'none', color: '#A5A5A0', cursor: 'pointer', fontSize: 18, lineHeight: 1 }}>×</button>
    </div>
  ) : null;

  // Indicador de connexió — només apareix quan cal dir alguna cosa
  const XarxaBanner = () => {
    const { online, pendents, sincronitzant } = xarxa;
    if (online && !pendents && !sincronitzant) return null;
    const offline = !online;
    return (
      <div style={{
        position: 'fixed', bottom: 0, left: 0, right: 0, zIndex: 9998,
        background: offline ? '#1C1C1A' : '#FFF6D7',
        color: offline ? '#F2F1ED' : '#7C4A00',
        borderTop: offline ? 'none' : '1px solid #EBD9A0',
        padding: '9px 16px', display: 'flex', alignItems: 'center', gap: 10,
        fontSize: 12.5, lineHeight: 1.4,
      }}>
        <span style={{
          width: 7, height: 7, borderRadius: '50%', flexShrink: 0,
          background: offline ? '#E24B4A' : '#D48A0C',
          animation: sincronitzant ? 'pulse 1.2s ease-in-out infinite' : 'none',
        }} />
        <span style={{ flex: 1 }}>
          {offline
            ? <>Sin conexión — puedes seguir trabajando. {pendents > 0 && <strong>{pendents} cambio{pendents > 1 ? 's' : ''} en cola.</strong>}</>
            : sincronitzant
              ? <>Sincronizando {pendents} cambio{pendents > 1 ? 's' : ''}…</>
              : <><strong>{pendents} cambio{pendents > 1 ? 's' : ''}</strong> pendiente{pendents > 1 ? 's' : ''} de subir.</>}
        </span>
        {online && !sincronitzant && pendents > 0 && (
          <button onClick={() => window.db?.sincronitzarAra?.()}
            style={{ background: '#7C4A00', color: '#FFF6D7', border: 'none', borderRadius: 7, padding: '4px 12px', fontSize: 11.5, fontWeight: 600, cursor: 'pointer', flexShrink: 0 }}>
            Sincronizar
          </button>
        )}
      </div>
    );
  };

  if (obraActiva) {
    const fresh = obras.find(o => o.id === obraActiva.id) || obraActiva;
    // Si l'obra encara s'està carregant (Fase 1), mostrem un spinner lleuger
    // fins que la Fase 2 la tingui completa amb tots els mòduls
    return (
      <>
        <style>{CSS}</style>
        <div style={{ display: 'flex', flexDirection: isMobile ? 'column' : 'row', height: '100vh', overflow: 'hidden' }}>
          {!isMobile && <Sidebar nav={nav} setNav={setNav} stats={stats} user={user} onBackup={() => { setShowBackup(true); setBackupMsg(""); }} />}
          <div style={{ flex: 1, overflow: 'hidden', display: 'flex', flexDirection: 'column', minHeight: 0 }}>
            <UpdateBanner /><XarxaBanner />
      <DetalleObra obra={fresh} onBack={() => { desarPendentsAra(); setObraActiva(null); setTabInicialObra(null); }} onSave={actualizarObra} onFlush={desarPendentsAra} isMobile={isMobile} user={user} tabInicial={tabInicialObra} />
          </div>
        </div>
      </>
    );
  }

  return (
    <>
      <style>{CSS}</style>
      <div style={{ display: 'flex', flexDirection: isMobile ? 'column' : 'row', height: '100vh', overflow: 'hidden' }}>
        {!isMobile && <Sidebar nav={nav} setNav={setNav} stats={stats} user={user} onBackup={() => { setShowBackup(true); setBackupMsg(""); }} />}
        <div style={{ flex: 1, display: 'flex', flexDirection: 'column', overflow: 'hidden', minHeight: 0 }}>

          <UpdateBanner /><XarxaBanner />
      {nav === 'alertas'      && <VistaAlertas obras={obras} onIrObra={o => setObraActiva(o)} isMobile={isMobile} />}
          {nav === 'tablero'   && (
            <>
              {/* Banner con fondo arquitectónico animado */}
              <div className="dash-banner" style={{ borderBottom: '1px solid #ECEAE4', padding: isMobile ? '18px 16px' : '22px 22px', paddingTop: isMobile ? 'calc(18px + env(safe-area-inset-top))' : '22px', display: 'flex', alignItems: 'center', gap: 12, flexShrink: 0 }}>
                <div className="arch-grid" />
                <div className="dash-banner-ring db-r1" />
                <div className="dash-banner-ring db-r2" />
                <div className="dash-beam" />
                <div className="dash-title" style={{ flex: 1, position: 'relative', zIndex: 2 }}>
                  <div style={{ fontSize: isMobile ? 18 : 20, fontWeight: 700, color: '#F2F1ED', letterSpacing: '0.01em', display: 'flex', alignItems: 'baseline', gap: 7 }}>
                    Mis obras <span style={{ fontSize: 13, color: '#8AA88A' }}>.</span>
                  </div>
                  {obras.length > 0 && <div style={{ fontSize: 12, color: 'rgba(255,255,255,0.5)', marginTop: 3 }}>{obras.filter(o => FASES_OBRA_EN_CURSO.includes(o.estado)).length} en curso · {obras.length} en total</div>}
                </div>
                <div style={{ position: 'relative', zIndex: 2, display: 'flex', gap: 8 }}>
                  {obras.length > 0 && (
                    <button onClick={() => setShowMapaObras(true)} className="tap" style={{ display: 'inline-flex', alignItems: 'center', gap: 6, padding: '8px 14px', borderRadius: 8, border: '1.5px solid rgba(138,168,138,0.4)', background: 'rgba(138,168,138,0.1)', color: '#8AA88A', fontSize: 13, fontWeight: 600, cursor: 'pointer', whiteSpace: 'nowrap' }}>
                      <Icon name="map" size={13} /> Mapa 3D
                    </button>
                  )}
                  <button onClick={() => setShowNueva(true)} className="shimmer-btn tap" style={{ display: 'inline-flex', alignItems: 'center', gap: 5, padding: '8px 16px', borderRadius: 8, border: '1.5px solid #7A9D7A', background: '#5A7D5A', color: '#fff', fontSize: 13, fontWeight: 600, cursor: 'pointer', whiteSpace: 'nowrap' }}>
                    + Nueva obra
                  </button>
                </div>
              </div>

              <div style={{ flex: 1, overflow: 'auto', padding: '18px 22px' }}>
                {loading ? (
                  <div style={{ textAlign: 'center', padding: '48px', fontSize: 13, color: '#A5A5A0' }}>Cargando obras…</div>
                ) : obras.length === 0 ? (
                  <div style={{ textAlign: 'center', padding: '80px 20px', display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 16 }}>
                    <div style={{ width: 56, height: 56, borderRadius: 12, background: '#1C1C1A', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 28, color: '#F2F1ED', fontWeight: 300 }}>/</div>
                    <div>
                      <div style={{ fontSize: 16, fontWeight: 600, marginBottom: 6 }}>Sin obras todavía</div>
                      <div style={{ fontSize: 13, color: '#9B9B97', marginBottom: 18 }}>Crea tu primera obra para empezar el seguimiento</div>
                      <Btn primary onClick={() => setShowNueva(true)}>+ Crear primera obra</Btn>
                    </div>
                  </div>
                ) : (
                  <>
                    {/* Resumen con tarjetas animadas */}
                    <div style={{ display: 'grid', gridTemplateColumns: isMobile ? 'repeat(2,1fr)' : 'repeat(4,1fr)', gap: 10, marginBottom: 18 }}>
                      {[
                        { n: obras.length, l: 'Obras totales', c: '#141412', bg: '#F0EFEA', s: 's1', icon: 'M3 17V8l5-3 5 3v9 M7 17v-4h2v4' },
                        { n: obras.filter(o => FASES_OBRA_EN_CURSO.includes(o.estado)).length, l: 'En curso', c: '#C47610', bg: '#FEF3DB', s: 's2', icon: 'M10 5.5v4.5l3 2.2 M10 17a7 7 0 1 0 0-14 7 7 0 0 0 0 14z' },
                        { n: obras.filter(o => o.estado === 'acabada').length, l: 'Acabadas', c: '#2D5E10', bg: '#E8F5E0', s: 's3', icon: 'M6 10.5l2.5 2.5L14 7 M10 17a7 7 0 1 0 0-14 7 7 0 0 0 0 14z' },
                        { n: stats.alertas, l: 'Con alertas', c: '#8A1F1F', bg: '#FDECEC', s: 's4', icon: 'M10 4a3 3 0 0 0-3 3c0 4-1.5 5-2 6h10c-.5-1-2-2-2-6a3 3 0 0 0-3-3Z M8.5 16a1.5 1.5 0 0 0 3 0' },
                      ].map(st => (
                        <div key={st.l} className={`stat-card ${st.s}`} style={{ background: '#fff', borderRadius: 16, boxShadow: '0 1px 2px rgba(0,0,0,0.04), 0 3px 12px rgba(0,0,0,0.04)', padding: isMobile ? '14px 16px' : '16px 20px', display: 'flex', alignItems: 'center', gap: isMobile ? 12 : 14 }}>
                          <div style={{ width: isMobile ? 36 : 42, height: isMobile ? 36 : 42, borderRadius: 10, background: st.bg, color: st.c, display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0 }}>
                            <svg width={isMobile ? 16 : 18} height={isMobile ? 16 : 18} viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round">
                              {st.icon.split(' M').map((seg, i) => <path key={i} d={i === 0 ? seg : 'M' + seg} />)}
                            </svg>
                          </div>
                          <div style={{ minWidth: 0 }}>
                            <div style={{ fontSize: isMobile ? 22 : 26, fontWeight: 700, color: st.c, lineHeight: 1, letterSpacing: '-0.03em' }}>{st.n}</div>
                            <div style={{ fontSize: 11.5, color: '#9B9B97', marginTop: 4, fontWeight: 500, letterSpacing: '0.02em', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{st.l}</div>
                          </div>
                        </div>
                      ))}
                    </div>
                    <div className="list-in" style={{ display: isMobile ? 'flex' : 'grid', flexDirection: isMobile ? 'column' : undefined, gridTemplateColumns: isMobile ? undefined : 'repeat(2, 1fr)', gap: 12 }}>
                      {obras.map(o => <ObraCard key={o.id} obra={o} onClick={() => {
                        // Si _cargando, espera Fase 2 — busca la versió completa
                        const completa = obras.find(x => x.id === o.id && !x._cargando);
                        setTabInicialObra(null);
                        setObraActiva(completa || o);
                      }} onEditar={setObraEditar} onEliminar={setObraEliminar}
                      onOpenTab={(tabId) => {
                        const completa = obras.find(x => x.id === o.id && !x._cargando);
                        setTabInicialObra(tabId);
                        setObraActiva(completa || o);
                      }}
                      onToggleDia={(dia) => {
                        const cur = o.diasVisita || [];
                        const nuevo = cur.includes(dia) ? cur.filter(d => d !== dia) : [...cur, dia].sort();
                        actualizarObra({ ...o, diasVisita: nuevo });
                      }} />)}
                    </div>
                  </>
                )}
              </div>
            </>
          )}

        </div>
        {isMobile && <BottomNav nav={nav} setNav={setNav} stats={stats} />}
      </div>

      {showNueva && <ModalNuevaObra onClose={() => setShowNueva(false)} onCreate={crearObra} />}
      {obraEditar && <ModalNuevaObra obra={obraEditar} onClose={() => setObraEditar(null)} onCreate={guardarEdicion} />}
      {showMapaObras && (
        <MapaObrasModal obras={obras} onClose={() => setShowMapaObras(false)}
          onUpdateObra={actualizarObra}
          onSelectObra={o => {
            setShowMapaObras(false);
            const completa = obras.find(x => x.id === o.id && !x._cargando);
            setTabInicialObra(null);
            setObraActiva(completa || o);
          }} />
      )}

      {/* Confirmar eliminación */}
      {obraEliminar && (
        <div style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.2)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000, backdropFilter: 'blur(3px)' }} onClick={e => { if (e.target === e.currentTarget) setObraEliminar(null); }}>
          <div className="fade" style={{ background: '#fff', borderRadius: 14, width: 400, maxWidth: '95vw', border: '1px solid #E0DFD9', boxShadow: '0 24px 64px rgba(0,0,0,.14)', padding: '20px' }}>
            <div style={{ fontSize: 15, fontWeight: 600, marginBottom: 8 }}>Eliminar obra</div>
            <div style={{ fontSize: 13, color: '#52524E', lineHeight: 1.5, marginBottom: 18 }}>
              Vas a eliminar <strong>{obraEliminar.nombre}</strong> y todo su contenido (incidencias, ensayos, notas...). Esta acción no se puede deshacer.
            </div>
            <div style={{ display: 'flex', gap: 8 }}>
              <Btn onClick={() => setObraEliminar(null)} full>Cancelar</Btn>
              <Btn danger full onClick={eliminarObra}>Eliminar</Btn>
            </div>
          </div>
        </div>
      )}

      {/* Modal Backup */}
      {showBackup && (
        <Modal title="Copia de seguridad" onClose={() => { setShowBackup(false); setBackupMsg(''); }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 10, background: '#F0F6FF', border: '1px solid #C8DEFF', borderRadius: 10, padding: '10px 14px', marginBottom: 16 }}>
            <Icon name="link" size={19} style={{ color: '#0C447C' }} />
            <div style={{ flex: 1 }}>
              <div style={{ fontSize: 12, fontWeight: 600, color: '#0C447C' }}>Google Drive conectado</div>
              <div style={{ fontSize: 11, color: '#4A7AB5' }}>Los backups se guardan en "PLAAT DEO Backups" en tu Drive</div>
            </div>
          </div>

          <div style={{ background: '#F5F4F0', borderRadius: 10, padding: '14px 16px', marginBottom: 14 }}>
            <div style={{ fontSize: 12, fontWeight: 600, color: '#52524E', marginBottom: 6 }}>↑ Hacer backup ahora</div>
            <div style={{ fontSize: 12, color: '#6B6B66', marginBottom: 10, lineHeight: 1.5 }}>
              Sube <strong>{obras.length} obras</strong> a Google Drive y descarga una copia local simultáneamente. La primera vez pedirá permiso a Google.
            </div>
            <Btn primary full onClick={() => exportarBackup(false)}>
              <Icon name={backupAuto ? 'clock' : 'cloud'} size={13} /> {backupAuto ? 'Hacer backup ahora (recomendado)' : 'Guardar en Google Drive'}
            </Btn>
          </div>

          <div style={{ background: '#F5F4F0', borderRadius: 10, padding: '14px 16px', marginBottom: backupMsg ? 12 : 0 }}>
            <div style={{ fontSize: 12, fontWeight: 600, color: '#52524E', marginBottom: 6 }}>↓ Restaurar backup</div>
            <p style={{ fontSize: 12, color: '#8A1F1F', background: '#FDECEC', border: '1px solid #F9CACA', borderRadius: 8, padding: '8px 12px', marginBottom: 10, lineHeight: 1.5, display: 'flex', gap: 6 }}>
              <Icon name="warning" size={13} style={{ flexShrink: 0, marginTop: 2 }} /><span>Esto <strong>reemplaza todos los datos actuales</strong> con los del archivo. Haz un backup primero si tienes datos nuevos.</span>
            </p>
            <label style={{ display: 'block', width: '100%', padding: '9px 14px', borderRadius: 8, border: '1.5px dashed #E0DFD9', background: '#fff', cursor: 'pointer', fontSize: 13, color: '#6B6B66', textAlign: 'center' }}>
              {importando ? 'Restaurando...' : <><Icon name="folder" size={13} /> Seleccionar archivo .json de backup</>}
              <input type="file" accept=".json" style={{ display: 'none' }} disabled={importando}
                onChange={e => { if (e.target.files[0]) importarBackup(e.target.files[0]); }} />
            </label>
          </div>

          {backupMsg && (
            <div style={{ marginTop: 12, padding: '10px 14px', borderRadius: 9, background: backupMsg.startsWith('✓') ? '#E8F5E0' : backupMsg.startsWith('⏰') ? '#FEF3DB' : '#FDECEC', color: backupMsg.startsWith('✓') ? '#2D5E10' : backupMsg.startsWith('⏰') ? '#7C4A00' : '#8A1F1F', fontSize: 13, fontWeight: 500, lineHeight: 1.5 }}>
              {backupMsg}
            </div>
          )}

          <div style={{ marginTop: 14, padding: '10px 14px', borderRadius: 9, background: '#F9F8F5', fontSize: 11, color: '#A5A5A0', lineHeight: 1.6 }}>
            <strong>Backup automático:</strong> la app te avisará cuando lleven más de 7 días sin backup y te pedirá hacerlo al abrir la app.
          </div>
        </Modal>
      )}
    </>
  );
}

function hexToRgb(hex) {
  const h = (hex || '#000000').replace('#', '');
  return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
}

// Estado conjunto de un elemento (para la fila de resumen): el peor estado de sus LOTES manda
// (criterio normativo real, no el de cada amasada suelta — ver evaluarLote).
function estadoGlobalElemento(elemento) {
  const lotes = elemento?.lotes || [];
  if (!lotes.length) return { label: 'Sin lotes', bg: '#F5F4F0', color: '#9B9B97' };
  const estados = lotes.map(l => evaluarLote(l, elemento));
  if (estados.some(e => e.key === 'noCumple')) return { label: 'Incidencia', bg: '#FDECEC', color: '#8A1F1F' };
  if (estados.some(e => e.key === 'pendiente' || e.key === 'incompleto' || e.key === 'sinFck')) return { label: 'En curso', bg: '#F5F4F0', color: '#9B9B97' };
  return { label: 'Conforme', bg: '#E8F5E0', color: '#2D5E10' };
}

// ── INFORME DE CONTROL DE HORMIGÓN — FORMAT PLAAT BRANDBOOK 2026 ────────────
// Mateixa capçalera/peu/banda que generarActaVO_v2(), amb el contingut de lots i
// series del mòdul de Control de hormigón (Lotificación + Seguimiento de actas).
// `opts.bloqueId` limita l'informe a un edifici concret (control complet i
// independent, entregable per separat); sense bloqueId surt tota l'obra, i si està
// dividida per edificis els elements van agrupats sota la franja de cada bloc.
async function generarInformeHormigon(obra, opts = {}) {
  const bloqueScope = bloquePorId(obra, opts.bloqueId);
  const elementosRaw = obra.lotes || [];
  const todosElementos = elementosRaw.filter(e => e && e.nombre && Array.isArray(e.lotes));
  const elementos = bloqueScope ? todosElementos.filter(e => e.bloqueId === bloqueScope.id) : todosElementos;
  if (!elementos.length) {
    alert(bloqueScope
      ? `El edificio "${bloqueScope.nombre}" todavía no tiene elementos de hormigón con lotes.`
      : 'Esta obra todavía no tiene elementos de hormigón con lotes.');
    return;
  }
  // Grups a pintar (sense els buits). En mode únic és un sol grup sense bloc.
  const grupos = agruparPorBloque(obra, elementos).filter(g => g.elementos.length);
  const porEdificios = esModoBloques(obra) && grupos.length > 1;
  const peuTitol = bloqueScope
    ? `Informe de control de hormigón · ${bloqueScope.codi} ${bloqueScope.nombre}`
    : 'Informe de control de hormigón';

  if (!window.jspdf) {
    await new Promise((res, rej) => {
      const s = document.createElement('script');
      s.src = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
      s.onload = res; s.onerror = () => rej(new Error('No es pot carregar jsPDF'));
      document.head.appendChild(s);
    });
  }
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });

  const PW = 210, PH = 297;
  const ML = 15, MR = 15, MT = 12.5, MB = 15;
  const CW = PW - ML - MR;
  const GRIS15 = [217, 217, 217];
  const LW = 0.25;
  function setLW() { doc.setLineWidth(LW); doc.setDrawColor(0, 0, 0); }

  function fmtDMY(iso) {
    if (!iso) return '—';
    const d = new Date(iso + 'T12:00:00');
    return `${String(d.getDate()).padStart(2, '0')}-${String(d.getMonth() + 1).padStart(2, '0')}-${d.getFullYear()}`;
  }

  let y = 0;
  let pagActual = 1;

  function dibuixarCapçalera(primeraPag) {
    const nomObra = obra.nombre || '';
    const localitzacio = (obra.emplazamiento || obra.direccion || '').toUpperCase();
    const promotor = (obra.propiedad || obra.cliente || '').toUpperCase();

    doc.setFont('helvetica', 'normal'); doc.setFontSize(14); doc.setTextColor(0, 0, 0);
    doc.text(nomObra, ML, MT + 5);
    doc.setFontSize(7);
    doc.text(localitzacio, ML, MT + 9);
    doc.text(promotor, ML, MT + 12.5);

    const logoH = 11;
    const logoW = logoH * (515 / 152);
    try {
      doc.addImage(PLAAT_LOGO_B64, 'PNG', PW - MR - logoW, MT + 0.5, logoW, logoH);
    } catch (e) {
      doc.setFont('helvetica', 'bold'); doc.setFontSize(20); doc.setTextColor(0, 0, 0);
      doc.text('Plaat.', PW - MR, MT + 8, { align: 'right' });
    }

    if (primeraPag) {
      const bandaY = MT + 12 + 9;
      doc.setFillColor(0, 0, 0);
      doc.rect(ML, bandaY, CW, 8, 'F');
      doc.setFont('helvetica', 'bold'); doc.setFontSize(12); doc.setTextColor(255, 255, 255);
      doc.text('INFORME DE CONTROL DE HORMIGÓN', ML + CW / 2, bandaY + 4, { align: 'center', baseline: 'middle' });
      doc.setTextColor(0, 0, 0);
      y = bandaY + 8 + 4;
    } else {
      y = MT + 12 + 9;
    }
  }

  function dibuixarPeu() {
    const peuY = PH - MB + 1;
    const boldPart = 'Plaat Arquitectura Técnica';
    const normalPart = '  |  Barcelona - Madrid  |  plaat.es';
    doc.setFont('helvetica', 'bold'); doc.setFontSize(6.5); doc.setTextColor(0, 0, 0);
    doc.text(boldPart, ML, peuY);
    const boldW = doc.getTextWidth(boldPart);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(6.5);
    doc.text(normalPart, ML + boldW, peuY);
    doc.text(`${peuTitol}  |  ${pagActual}`, PW - MR, peuY, { align: 'right' });
  }

  function checkPage(h) {
    if (y + h > PH - MB - 12) {
      doc.addPage();
      pagActual++;
      dibuixarCapçalera(false);
      dibuixarPeu();
    }
  }

  // Pastilla de estado (mismos colores que evaluarActa / la UI de Seguimiento de actas).
  function pill(x, yMid, label, bgHex, colorHex) {
    doc.setFont('helvetica', 'bold'); doc.setFontSize(6.5);
    const w = doc.getTextWidth(label) + 4;
    const h = 3.8;
    doc.setFillColor(...hexToRgb(bgHex));
    doc.roundedRect(x, yMid - h / 2, w, h, 0.8, 0.8, 'F');
    doc.setTextColor(...hexToRgb(colorHex));
    doc.text(label, x + w / 2, yMid, { align: 'center', baseline: 'middle' });
    doc.setTextColor(0, 0, 0);
    return w;
  }

  // ── PÁGINA 1 ───────────────────────────────────────────────────────────────
  dibuixarCapçalera(true);
  dibuixarPeu();

  const hoy = fmtDMY(new Date().toISOString().slice(0, 10));
  const todasFechas = elementos.flatMap(e => (e.lotes || []).flatMap(l => (l.series || []).map(s => s.acta?.fechaHormigonado))).filter(Boolean).sort();
  const periodo = todasFechas.length ? `${fmtDMY(todasFechas[0])} – ${fmtDMY(todasFechas[todasFechas.length - 1])}` : '—';

  const filaH = 5;
  setLW(); doc.line(ML, y, ML + CW, y);
  const filaY = y + filaH / 2;
  doc.setFontSize(7.5);
  let fx = ML + 3;
  // Abast de l'informe: un edifici concret o tota l'obra (només si està dividida)
  const alcanceTxt = bloqueScope ? `${bloqueScope.codi} · ${bloqueScope.nombre}`.slice(0, 38)
    : esModoBloques(obra) ? `Toda la obra · ${grupos.filter(g => g.bloque).length} edificios` : null;
  const camposInfo = [['FECHA', hoy], ['PERÍODO', periodo]];
  if (alcanceTxt) camposInfo.push(['ALCANCE', alcanceTxt]);
  camposInfo.forEach(([label, val]) => {
    doc.setFont('helvetica', 'bold'); doc.setTextColor(0, 0, 0);
    doc.text(label, fx, filaY, { baseline: 'middle' });
    fx += doc.getTextWidth(label) + 2;
    doc.setFont('helvetica', 'normal');
    doc.text(val, fx, filaY, { baseline: 'middle' });
    fx += doc.getTextWidth(val) + 8;
  });
  const elementosLabel = 'ELEMENTOS';
  const elementosVal = String(elementos.length);
  doc.setFont('helvetica', 'bold');
  doc.text(elementosLabel, ML + CW - 3 - doc.getTextWidth(elementosVal) - 2 - doc.getTextWidth(elementosLabel), filaY, { baseline: 'middle' });
  doc.setFont('helvetica', 'normal');
  doc.text(elementosVal, ML + CW - 3 - doc.getTextWidth(elementosVal), filaY, { baseline: 'middle' });
  y += filaH;
  setLW(); doc.line(ML, y, ML + CW, y);
  y += 5;

  // ── SECCIÓN A: RESUMEN DE ELEMENTOS ─────────────────────────────────────────
  const secH = 5.5;
  checkPage(secH + 6);
  doc.setFillColor(...GRIS15);
  doc.rect(ML, y, CW, secH, 'F');
  doc.setFont('helvetica', 'bold'); doc.setFontSize(8); doc.setTextColor(0, 0, 0);
  doc.text('A', ML + 2, y + secH / 2, { baseline: 'middle' });
  doc.text('RESUMEN DE ELEMENTOS DE HORMIGÓN', ML + 2 + 3 + doc.getTextWidth('A'), y + secH / 2, { baseline: 'middle' });
  y += secH + 2;

  // Amb l'obra dividida les referències porten prefix (A·LC3): la columna REF necessita
  // més ample, que es resta d'ELEMENTO per no desquadrar la taula.
  const wA = esModoBloques(obra) ? [17, 37, 20, 16, 24, 10, 14, 10, 12] : [10, 44, 20, 16, 24, 10, 14, 10, 12]; // + ~20 lliures per a l'estado (pastilla)
  const hA = ['REF', 'ELEMENTO', 'TIPO', 'VOLUMEN', 'DESIGNACIÓN', 'FCK', 'LOTES', 'SERIES', 'CON ACTA'];
  setLW(); doc.line(ML, y, ML + CW, y);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(6.5); doc.setTextColor(0, 0, 0);
  { let cx = ML; hA.forEach((t, i) => { doc.text(t, cx + wA[i] / 2, y + 2.75, { align: 'center', baseline: 'middle' }); cx += wA[i]; }); doc.text('ESTADO', ML + CW - 10, y + 2.75, { align: 'center', baseline: 'middle' }); }
  y += 5.5;
  setLW(); doc.line(ML, y, ML + CW, y);

  const lhA = 7 * 0.3528 + 0.5;

  // Franja separadora d'edifici — només quan l'informe cobreix més d'un bloc
  function bandaEdificio(bloque) {
    const h = 5.5;
    checkPage(h + 8);
    doc.setFillColor(236, 236, 233);
    doc.rect(ML, y, CW, h, 'F');
    setLW(); doc.rect(ML, y, CW, h, 'S');
    doc.setFont('helvetica', 'bold'); doc.setFontSize(7.5); doc.setTextColor(0, 0, 0);
    doc.text(bloque ? `EDIFICIO ${bloque.codi} · ${(bloque.nombre || '').toUpperCase()}` : 'SIN ASIGNAR A NINGÚN EDIFICIO', ML + 2, y + h / 2, { baseline: 'middle' });
    y += h;
  }

  grupos.forEach(grupo => {
    if (porEdificios) bandaEdificio(grupo.bloque);
    grupo.elementos.forEach((el, idx) => {
      const t = TIPOS_ELEMENTO[el.tipo] || TIPOS_ELEMENTO.flexion;
      const seriesEl = (el.lotes || []).flatMap(l => l.series || []);
      const conActa = seriesEl.filter(s => s.acta).length;
      const numLotesExtra = (el.lotes || []).filter(l => l.extra).length;
      const numLotes = (el.lotes || []).length;
      const estadoG = estadoGlobalElemento(el);

      doc.setFontSize(7);
      const colsTxt = [
        refElemento(obra, el, idx + 1),
        el.nombre || '—',
        t.label,
        `${el.volumen || '—'} m³${el.superficie ? ` · ${el.superficie} m²` : ''}`,
        el.designacion || '—',
        el.fck || '—',
        numLotesExtra ? `${numLotes} (+${numLotesExtra})` : String(numLotes),
        String(seriesEl.length),
        `${conActa}/${seriesEl.length}`,
      ];
      const linesPerCol = colsTxt.map((txt, i) => doc.splitTextToSize(txt, wA[i] - 3));
      const maxLines = Math.max(1, ...linesPerCol.map(l => l.length));
      const rh = Math.max(6, maxLines * lhA + 2);
      checkPage(rh);

      let cx = ML;
      linesPerCol.forEach((lines, i) => {
        doc.setFont('helvetica', i === 1 ? 'bold' : 'normal'); doc.setTextColor(0, 0, 0);
        const totalH = lines.length * lhA;
        let ty = y + rh / 2 - totalH / 2 + lhA * 0.8;
        lines.forEach(l => { doc.text(l, cx + 1.5, ty, { baseline: 'middle' }); ty += lhA; });
        cx += wA[i];
      });
      pill(cx + 1, y + rh / 2, estadoG.label, estadoG.bg, estadoG.color);
      setLW(); doc.line(ML, y + rh, ML + CW, y + rh);
      y += rh;
    });
  });
  y += 5;

  // ── SECCIÓN B: SEGUIMIENTO DE ACTAS POR ELEMENTO ────────────────────────────
  checkPage(secH + 6);
  doc.setFillColor(...GRIS15);
  doc.rect(ML, y, CW, secH, 'F');
  doc.setFont('helvetica', 'bold'); doc.setFontSize(8); doc.setTextColor(0, 0, 0);
  doc.text('B', ML + 2, y + secH / 2, { baseline: 'middle' });
  doc.text('SEGUIMIENTO DE ACTAS POR ELEMENTO', ML + 2 + 3 + doc.getTextWidth('B'), y + secH / 2, { baseline: 'middle' });
  y += secH + 3;

  const wB = [12, 12, 46, 22, 20, 14, 22, 14, 18]; // Lote·Serie·Localización·Ref.albarán·F.hormig·R7·R28·R56·(Estado=pastilla)
  const hB = ['LOTE', 'SERIE', 'LOCALIZACIÓN', 'REF. ALBARÁN', 'F. HORMIG.', 'R.7D', 'R.28D', 'R.56D'];
  const lhB = 7 * 0.3528 + 0.5;

  // Numeració B.x correguda per tot l'informe, encara que vagi agrupat per edificis
  let nB = 0;
  const elementosB = grupos.flatMap(g => g.elementos.map((el, idx) => ({ el, idx, bloque: g.bloque, primeroDelGrupo: idx === 0 })));
  elementosB.forEach(({ el, idx, bloque, primeroDelGrupo }) => {
    const t = TIPOS_ELEMENTO[el.tipo] || TIPOS_ELEMENTO.flexion;
    if (porEdificios && primeroDelGrupo) { bandaEdificio(bloque); y += 1.5; }
    nB++;
    checkPage(14);
    const subH = 6;
    doc.setFillColor(246, 246, 244); doc.rect(ML, y, CW, subH, 'F');
    setLW(); doc.rect(ML, y, CW, subH, 'S');
    doc.setFont('helvetica', 'bold'); doc.setFontSize(7.5); doc.setTextColor(0, 0, 0);
    doc.text(`B.${nB}  ${refElemento(obra, el, idx + 1)} · ${el.nombre || ''}`, ML + 2, y + subH / 2, { baseline: 'middle' });
    doc.setFont('helvetica', 'normal'); doc.setFontSize(7);
    const detalle = `${t.label}${el.volumen ? ` · ${el.volumen} m³` : ''}${el.designacion ? ` · ${el.designacion}` : ''}${el.fck ? ` · fck ${el.fck} N/mm²` : ''}`;
    doc.text(detalle, ML + CW - 2, y + subH / 2, { align: 'right', baseline: 'middle' });
    y += subH + 1.5;

    setLW(); doc.line(ML, y, ML + CW, y);
    doc.setFont('helvetica', 'bold'); doc.setFontSize(6.5); doc.setTextColor(0, 0, 0);
    { let cx = ML; hB.forEach((th, i) => { doc.text(th, cx + wB[i] / 2, y + 2.75, { align: 'center', baseline: 'middle' }); cx += wB[i]; }); doc.text('ESTADO', ML + CW - 9, y + 2.75, { align: 'center', baseline: 'middle' }); }
    y += 5.5;
    setLW(); doc.line(ML, y, ML + CW, y);

    const filas = (el.lotes || []).flatMap(lote => (lote.series || []).map((serie, i) => ({ lote, serie, esPrimeraDelLote: i === 0 })));
    filas.forEach(({ lote, serie, esPrimeraDelLote }) => {
      const acta = serie.acta;
      const estado = evaluarActa(acta, el.fck);
      const r28 = (acta?.resistencia28a || acta?.resistencia28b) ? `${acta?.resistencia28a || '—'}/${acta?.resistencia28b || '—'}` : '—';
      const marcaExtra = esPrimeraDelLote && lote.extra;
      // Columna "Lote": en la primera serie de un lote extra se añade una 2ª línea "EXTRA"
      // en ámbar, igual que la etiqueta de la UI de Seguimiento de actas.
      const loteLines = esPrimeraDelLote ? (marcaExtra ? [String(lote.num), 'EXTRA'] : [String(lote.num)]) : [''];
      const otrosTxt = [String(serie.num), acta?.localizacion || '—', acta?.refAlbaran || '—', fmtDMY(acta?.fechaHormigonado), acta?.resistencia7 || '—', r28, acta?.resistencia56 || '—'];
      doc.setFontSize(7);
      const linesPerCol = [loteLines, ...otrosTxt.map((txt, i) => doc.splitTextToSize(txt, wB[i + 1] - 3))];
      const maxLines = Math.max(1, ...linesPerCol.map(l => l.length));
      const rh = Math.max(5.5, maxLines * lhB + 2);
      checkPage(rh);

      let cx = ML;
      linesPerCol.forEach((lines, i) => {
        doc.setTextColor(0, 0, 0);
        const totalH = lines.length * lhB;
        let ty = y + rh / 2 - totalH / 2 + lhB * 0.8;
        lines.forEach(l => {
          const esExtraLinea = i === 0 && l === 'EXTRA';
          doc.setFont('helvetica', (i === 0 && esPrimeraDelLote) || esExtraLinea ? 'bold' : 'normal');
          if (esExtraLinea) doc.setTextColor(...hexToRgb('#C47610'));
          doc.text(l, cx + 1.5, ty, { baseline: 'middle' });
          if (esExtraLinea) doc.setTextColor(0, 0, 0);
          ty += lhB;
        });
        cx += wB[i];
      });
      pill(cx + 1, y + rh / 2, estado.label, estado.bg, estado.color);
      setLW(); doc.line(ML, y + rh, ML + CW, y + rh);
      y += rh;
    });
    y += 4;
  });

  // ── LEYENDA ──────────────────────────────────────────────────────────────
  checkPage(8);
  let lx = ML;
  const yMidLeg = y + 3;
  doc.setFont('helvetica', 'bold'); doc.setFontSize(7); doc.setTextColor(0, 0, 0);
  doc.text('Leyenda:', lx, yMidLeg, { baseline: 'middle' });
  lx += doc.getTextWidth('Leyenda:') + 4;
  [
    ['>= fck', '#E8F5E0', '#2D5E10'],
    ['< fck', '#FDECEC', '#8A1F1F'],
    ['Pend. 28d', '#FEF3DB', '#C47610'],
    ['Pendiente', '#F5F4F0', '#9B9B97'],
    ['EXTRA', '#FEF3DB', '#C47610'],
  ].forEach(([label, bg, color]) => { lx += pill(lx, yMidLeg, label, bg, color) + 3; });
  doc.setFont('helvetica', 'normal'); doc.setFontSize(7); doc.setTextColor(0, 0, 0);
  doc.text('= lote fuera del mínimo normativo', lx, yMidLeg, { baseline: 'middle' });
  y += 10;

  // ── NOTA + FIRMA ───────────────────────────────────────────────────────────
  checkPage(36);
  doc.setFont('helvetica', 'italic'); doc.setFontSize(7.5); doc.setTextColor(0, 0, 0);
  const notaTxt = 'NOTA: El presente informe refleja el estado de los ensayos conocidos en la fecha de emisión. Los lotes marcados como EXTRA corresponden a series hormigonadas más allá del mínimo normativo calculado inicialmente para el elemento; se incorporan al control estadístico con el mismo criterio de aceptación.';
  const notaL = doc.splitTextToSize(notaTxt, CW);
  doc.text(notaL, ML, y); y += notaL.length * 4.2 + 5;

  doc.setFont('helvetica', 'normal'); doc.setFontSize(8);
  doc.text('Conforme, firma y fecha', ML, y); y += 4;
  setLW(); doc.rect(ML, y, 60, 24);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(7);
  doc.text('DIRECCIÓN DE EJECUCIÓN DE OBRA (DEO)', ML + 2, y + 4.5);
  if (obra.deoFirmante) { doc.setFont('helvetica', 'normal'); doc.text(obra.deoFirmante, ML + 2, y + 9); }

  const total = doc.getNumberOfPages();
  for (let p = 1; p <= total; p++) { doc.setPage(p); dibuixarPeu(); }

  const nomObraSan = (obra.nombre || 'Obra').replace(/[^a-zA-Z0-9À-ÿ\s\-_]/g, '').trim().replace(/\s+/g, '_');
  // Amb l'informe limitat a un edifici, el codi i el nom del bloc van al nom del fitxer
  const sufixBloque = bloqueScope
    ? '_' + `${bloqueScope.codi}-${bloqueScope.nombre || ''}`.replace(/[^a-zA-Z0-9À-ÿ\s\-_]/g, '').trim().replace(/\s+/g, '_')
    : '';
  const fileName = `${nomObraSan}_InformeHormigon${sufixBloque}_${hoy}.pdf`;
  const pdfBlob = doc.output('blob');
  const url = URL.createObjectURL(pdfBlob);
  const a = document.createElement('a');
  a.href = url; a.download = fileName;
  if (typeof a.download !== 'undefined') {
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
  } else {
    window.open(url, '_blank');
  }
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}
