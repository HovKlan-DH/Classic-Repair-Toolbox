namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// LIVE SCREENS OF THE OWNER'S DS2202A, AS IT SENT THEM (2026-12-11, a C64 250425 running, 1 V a division, 0.04 V a code, 0 V at code
// 52): the 1,400 codes of each - the least and the most of 700 columns - deflated and written as base64. "Detail" is the screen at
// 50 us a division, the probe held on the pin; "Look" the one at 20 ms a division. What LiveScoutTests reads its pins from.
// ###########################################################################################
internal static class LiveScoutScreens
{
    // U18's pin 1 (CAP1A, steady high) at the touch.
    internal const string U18Pin1Detail =
        "dVQBrkMhCLv/SSYkwI74aYvTbX9ZfHGCtJZqWppHmmWsdE8Pz+i1cHzLYnlgIEcRr+h17LCerbJyLCCU3JSstiPZNZmJfMwsV4VSe4Rrk+rnEj4W" +
        "hdfo7kwqIouDiUminAeQgmvDoRaQGndH/GKHCNn1ITvWOMOG9XjaFL6QIIXEAJDYKftwQEQ6iEN/u743ehLJN3qFbw5OHfTv0qHrARW9EBK/q1Uo" +
        "RCD10eFwQE5Rx1uH67TvCqV+zQY51AHH7f8hetDhuTtg6AC1TvYf5ewXB1mBqhN9n3692MxaaQ6twt7swPNpE/QSgxpthJRXL1QVzDg+2J2uU5GS" +
        "w0YHzH0cPDjSwUt9oSYpV1ynVS/Wdy/EUL3Iy61SAid77HvBsZ0JxdboAF+KN7vfHMETm/5XHBzk1isybs3NibfWt/Oe4oRc+HvwRoeX4zMec/vG" +
        "rfvWHhPFhw5O1YpljlO+2Oluzk0Hh7kX4QWnvPC1L5iTxj14EVJt6j1Cqt+9oB+kUL5FjK8N3g95YvpP9tIh8PpR+9M/vTZSUcLEPGx+vQ/Xa/nW" +
        "pcPuDw==";

    // and at the look.
    internal const string U18Pin1Look =
        "VVRRFsMgCLv/SRo+gCtOCBH3+mY7xRASNBCwOEMEOFqEnd/54+ddDyM+rnU8Y2oMQ41I1AxmHWGD1W9zfsxTgxvRHY0wyJWm5hs9bdg0nBFNDGpX" +
        "7bZhfnakqjjYPX+yYhg5o08RnGlMsWPmqYcZm0MzGaTa3Ri9CSkebmK+SB3RlQlT+YIkIdWOxs3NUU/nytXNscqYL5PWrzEUa0n00UY/Uy3k/7q5" +
        "dlhrVqMj8LpUM8+6fLhVCu26YctRmgrOpfadd2oE/673t7OYq12N/M/ULJvIUSRNni9uADeWHXX5s7OyvxKPPvNOqsTqpdfqw/LdWK3iWEmunKZM" +
        "lJnuhKmC6aMvbPuVX347cffKLWnngz7sUZyf6mjsN3u/4pbdZTxlr7d7znVWd8XSp5aj/+N33LNZTHDZiakqYEVUC7H9Rg0JF3b1NbF5bha8I7Gn" +
        "k0Av6qYYRd8TDN1j3/TjVQZyeO8xqg7vSF+mORV8W53JH7ft1tqf0K0gt/YWgc6fON8T/QM=";

    // U18's pin 5 (/RES): steady high under a volt of noise that comes and goes with the raster lines.
    internal const string U18Pin5Detail1 =
        "TVTRcuMgDPz/n7g2Bbc2AnxPMRIg7PQ+7FYknem4mcZsJK2kXXLL7b4LlZ0jp1yEhDYd3h4a+hVYQ5TLhStqv12uubFwUJLwwHmoEjhK4lTtE1Nt" +
        "EV8EfxHnr4d/fRfD2fAkzyf+fNrzvUTql8d7ZzpdXU8vUen9X9BKwy0ae9CxPN6DSKpblINSyXLkI5XEhFq5hiPVnKTFI2YpQFIpL2Q/gHCN95QY" +
        "MYaxReW7BKueERRUg75d/iSNAg6chn97KGEafb30Q9aoulRSL2t/twwtRRQ/knEo1m8S4p2zIekAOyC54CdPJItxAPKMOTI4IupAtcyS0OJKohuH" +
        "y+FYqZ3O99NfvtPtEXoUdUzVYWQrh8gHKnFq6M7ygcFfJgGhGkpmm0NGWSAMBOwImwpgt0sy3pkRkf4W1M9MmFy4lnNJoiudGngDB9Xo+una7fS3" +
        "c1CCAJDli7c4sH/Kh/E+9ixYIdkGizWNXDK7nXOIcw7RurUqmEHgJ7s5IeNgSEmbdNIF+lsG6Tr1Vy+3XbHrO/TgTs+ktD0woUAV+aHFgg1jt7bq" +
        "imTQlnWLGshXsnULiUATbHqwLTyRVOeWJEK9iDGk5NR165+Pt76EMZZUMQfowevlMJNo/xc5fVvB7nMgi8k/F8zD+gUH6EHuuW2Y63QGlEclzomj" +
        "W6tsE8J5Nl8YImBnCCbJBf5D/2HR9rmN4dYGDtrXcGno7uHWb6gDO4Hztk6pnltdSya2CcC74Ygt7M3MeN8tXwQL2wWeWEn2ZsozDmw6BRJ+kOkL" +
        "3AQjbMPJ95+Oe0CXz6G+xcuHq6+pjuDH5UFegwy/9q2vPVmT0+Rp2vzH0S/TV+TGRYGjUDHvhloWVtFF3+zdAqfz2dQCr8Pxp1OiE7uP4OAYll+1" +
        "L99/zo/bY0xtYpnHV5cwAuMGumPHGUvMHb6Wspuvjc4vpN3p5fnf98R0YnvdBiXZHkmh9I/TDyLkh9uacfiAF1ZV77ETDmOReG5JetwanM3Tvclc" +
        "MK9CGPnYn54/Ivw5EbPovG2ApOM/";

    internal const string U18Pin5Detail2 =
        "ZVThktssDHz/l+hdg3OxkYT/2SBAJrk+WFd22u+b6TATm+xg7a5WKCuWFCxVOX/5Wv527Srw9x7PcqIFe/67SO0RrZKFQtyXbvfCdvv8dUxS7TG/" +
        "bFnsGYz6LRb9svsmmqQ0liwlp4xnpswlNdrfyCZJs/gqVIBo3BMQbbKB5Z72JHtOjqVNKelx72RfsRs49MAdb9PH08KYjgn1H7HY0u4lZv4m0g2U" +
        "y1qS5CqSk+6CBR7Z1VFJqCdAQOZfBOyAODtnkXlLhXfu85gGFI4lWhYLKmyz2f37x7j9fB1TEZtfMUtsOhuBN+34XoJ6KVUY/qOC5DUDyVyjsyvS" +
        "kvu8uw8rcCAas/Mu1ZHiyLpnptp5TP3nmOgw0hhNmoXb6NRnm4IdoSzei+Up5UlRXVIhKVtyDluStotbfapdwU3gwP/Ugt1/iFTSyyF2xDlwhu/c" +
        "P0dA3+8VCtEBW4aFJ3rxOGxC16c42vwiXeK39xVNza5IssaUsa8bep3Kzt5v71SWGpGOhIDJqRZd8J776UqOiFbPLA7AeXhuTG2EuoyJ1ejzV4fH" +
        "Fu7WyTOpcX6h+lDPjPvo+cueoR2Or9m/5I5IcZ34/rsXunolaKZ3lwQI/0FwKMXOFu2jPsMBH6iOIGWEj5fF46vz8rSbe3JEHHzqQofAvPXkwKVI" +
        "Qj09K63VkW3FLnE5swUEE0i6Vu/6qieHzDD+QmJJa8VkPaA4wja3AXvn0KYj+NR9vjpOWbDpIBgHBj7HSm32GW5Uo9RKdakkrcbGHnW/CRjJU19/" +
        "B/08d94NvnALCJ74jzqqIX0M+RqpS1ssHLex+AyEyfMXx/SKBTOAjsT9PdfeB/+CNAjSsm7Jc+jIlmo8qzSf97ymfRekxOcQyPsuwC2B6cAZNjY7" +
        "0zemBqc7R4sD6m/oC/LXpy9DBuflUPYZWBFmr7RD6zWHHuurks/AlUJQovVCoPhC5OSQ/9wFek6HUn8G2GRFkD7cBHKmL/Z6po9twbprffjUtgmC" +
        "6Tc=";

    internal const string U18Pin5Look =
        "LVQJsuMoDL3/IaZjkMTinKBj0EJ67jVPf7qcKjvYSHobVqw472G33tpX2yS7PzXwoPpmFWcn3fSpWkqucWCJQtnExHFFjfr3uRkZL97kvFpQ3bJZ" +
        "7+N4u3msL/blc3edPu5w1i7G9mnXtkv2cJ8qKoeqR3Wyq4aEt+bYgV0Nl+BJTJs26z58vNFBjPwjn1Y1v7UZPUYz3puPYCgUsvJWq28/jMHUOOrl" +
        "BFxNnSWM5aC2NkxXEpIb45Uo8zZ65FSt5Sjve8SMbCix5+6v5yPdbvces7rooq7Bv6WeukCB48dk318c2OFWML154jCgElHayVVUME81dGjbnfXB" +
        "VnkOtXVvHW+wd2QLb9TYS/jzcqdv6wf4KYiBBn1qkEuyA64s79CjymHbr+R42kEFIJfFD5gm9wYd57TdtxDetNXBw70HJpvKeji1rltJiczpgC45" +
        "2jA5oDYLdEMVCYFGCiiD96ocZGDe3zoTzz8r+fb96ktpmk2X/E57amP1Uu2Qrh6SYPTARqhekp+/KJqlHBjVfl8EdW+1MX13aMGL0FfSTwynFoNJ" +
        "GOZ5+uIoy/h5vbF0w5r8eCfDaK8SiYUtnZRmyru265t96unqAwpskJQKFaBH9fuL9rIman8WkFurZjW5jDvBZmIepMJQN1G0CP63fDlrW4MSV67h" +
        "XwCt5NTj0Tqtw2R/uNn+UUb0czdTuZ3N7qnz5GLOci34WqwgR/mSIEg4NAH7DNGxJ7WAi+FKZLkWQwpveP6GAjw3LVnPRIIa8jVOAx+xpeX6dk4u" +
        "BgJzxwBTwPLn8riuVAM+DFz6k6HUpMLp4skaXBzQsMnzvHoUvdEYbNyyv3XJAx2WaEWV4jhVdLQNIPTwpzfV0XNCIWQc/nUDoAMPh+RhggQfqNGy" +
        "x2sX+ESnDQB3BVeA/8A57D1Tj4EHasPST4PGpWDGt9dvoMSCf5FAaJJnEuYgLIID+ApaR6uomGcbnyg+XzipaPXPz+mAeW6AgaJT7KHFqyAQ3Ssk" +
        "G8itb2i+uWSW4/Ir+Pzv3l+eZvOCvq1Zphy8HUG2kFucLnD+VPLRQ+U/";

    // U18's pin 6 (PHI2, 985 kHz).
    internal const string U18Pin6Detail =
        "XVQBlqwgDDvRzo628C9uwxzvNymgs8+nIoE2TSNxxBENLTxeeR/hPeIMs5z0HLTo4XiFMH6ccXbwmTN+9fgNLuu52PI69fZc1yteRm6MF20QVSa8" +
        "IASMZphIRmUijzduDkOUcmEjhHfAi0N+MGqS6x8Uh+RDBspfHFo9QaQJ1whr5GQLq9GeteHP65PI6BqCz4SDeuBUdO1+vJ9cTFlTxJE8x0/VJv6J" +
        "fJxVj1wxSg/HA4nWx1/EFzQqUZNKunzf7MlbWW0pz0aCCkhEChpL+WeLnfsWh+pQ9qGNrz0eyfiUmFebxVr8w6y/srJ/pHdI95xrA/LPaiRrenC4" +
        "Ebs5SJtTiH/xZrysnOmu3jcHlj81ly/oQNyuFQeaLrbid7VDCtGr6tKhsfz1WU6lDsb+5dcRxo3EWWBybtX01YrFIbNx166WHp+Kt/jTi/jW4YCv" +
        "/snVuee693DOuvJYykQ7UJN+20CJuMsjZm+nDpiq1D9PxRueTrHpB7vZJWKLt3qRDjghDrCB0uGKXwc5iB6KCRNFkw6PattQDOQ+3OywPYnq+u+u" +
        "dnepFFqnTukgXlY1L8SSyf4x9gHAql0O4A136M+fJwLmrLR5Xr6e84xYAverTrlsvUcZIN/GIv2KlwUOuUF8ptFHBhnx8x8=";

    // U18's pin 7 (R/W).
    internal const string U18Pin7Detail =
        "TZTLbtRAEEW/yO1JELHCFrFEYo1YESmTL8gSCcQGJFCAFUgBZrDH/XDYMe1XP6rnx7jdtifZ2Sp31elb91p66ftVYRvrpc7PnBfc05+RE6/J/91f" +
        "PGq7HUlaaxYE8cCpJlmZIPxrnVeEb9c6u8UrDuCttKFxqHycK9c2xH6ckylVEE7nhaXaC50VqBhFvLRqLJ3w3WlhXUmiA0vg3JtqUEOpqOfd07xF" +
        "O+nRD4NEGiQrG2Rk4ITKZcu2B0ko+dqXJtyBgX2ODJc6e/+AgZrIcG6J//Fg6A9i2wVuhSmFE26P2U6Cjp05s6t6ZeqxHnnwwucLQ/YvTATc4xSu" +
        "hEmJAXS7ow5QKOnwFc+osPdB0sQwluHIYEWbFe1BKtx4RDdlhWvBEHvvT4uhCTurBoyNg7zNVyOaCHqedWBIFNMu4iSoCh00EwfiTcLDocTwLU6+" +
        "0tmniW6u+AudvxqIjxvoMASh0LscJgb4wBrV9P1J0TpZE7jny3b5Y3vgmM3yDvrjycMPKMnEkBRqMxFmhWSahMqP5IeW3Rxm8cjUobEXml0NUQfN" +
        "zvsgNj1xNY4VGPwes2XvZPuoWPaHdhUGafbYRh1stuqOgktsPfnhgVOWyuzJnxND9iWVtsCzVWh66HAddXijs5ftQUjoUJsRzqs7eLFXRFKzIwMp" +
        "mEj4qFDs3Wdnds4FTzokPyw6TE6JFTCkLf2edsG+203cQwO/gs7izFvc3cKta+hQjYFXcKAyhmvkAh1SYg5gCPWRgcWKhI/PZrpZB0zK/8WpYGDx" +
        "siHGIiYmMVSTJ09unVHcb+ykg0HlAxZrwH2NXIhBukGKrqE5tVxSm1LLox/iZWlySqRrkZggklPITgzP8m7eBVsSk3RIW3K/BHbRr7auxHxzF/8c" +
        "1PSofMKn5qrN3rZxc8ruTPRQVPz8qMPiB6R2+afECivcvVNKpNblq5RaWmf7JTFzmF7vT6WVYNivdiCGPMgZxy7MxT6/wWfjWp++6+5MZWOa5j/H" +
        "6slDBloY5PG/1t7TJYWkG/O8TwwvsqNbSY7lfw==";

    // U18's pin 8 (/CS): high under a volt of noise, a spike down narrower than 200 ns every 16.8 ms.
    internal const string U18Pin8Detail1 =
        "TZTLmusoDITfZHbnpedLQOJmOxeDJGxn3m4Kp3PSi150ZNCvUhW++UZ6lNzF0Ta9+lQOKywkknxzOu/ZWBwqt5732ZTPSnU2HxoZX0wvXcohcxDh" +
        "ouJwpm+5srncbe7lmJWFGaea+3Ty7067lndF/lZoH5UMhiDvM+6svBmWXsAgYCiqvnnckJXEgWHKuw4GKvhzYimZkh+33fKBQ0EpicTmgu75O+3o" +
        "JERnBQz5y1BOBhI9uc8z3u3ltViLYAiYKvrqdT4k01uHnKEDS+Oe/b1fJ+sZLG/tjj50ALjgYx6d7DcDJFIw+LPTp1LK/tlFfdMZGDbJfSk22xqg" +
        "UFHch11kbqcOCxgKa6fSDDrMR+7Kb+3ygf2FD0P+mTZ+dfhu6YfhVYJqSJZ02Taw4TexwHdSzbFVT0KahB6lc2Nb2dWWYkU1eDWmNbbm5cpdA5lN" +
        "lpVD17JAvZpWarm61YlT5m4x9Xnr2FpUQacMlSOUDC1JZW7VXQVM+C3WcIst1uru/9wvl2bu/sdVfrr2IF6fFNYHuQq254r/uYbq5QIvwS7agngN" +
        "GluoIGzsscYrnNRh8p42SqqEiWE2so4veMO0akSWTOiifGgI8ozKCcZ7Dv1z0hX+iWtLD8bsD6oBE/x7vODv/Zb+w9yTjXWVftdiySt0TILbh95k" +
        "GtVJQmdWqtCip517RMFzh+ZdqF/8Di5LUEAjTt0qDlJ7BG+SMeEzyxO7Rm/M2+KDrrJii8K4prUYNLfQRyTjel1dy1ATzkCy3+5cRkhtpHQ4wyss" +
        "fYY+bvPLzhwIfZwxcnDzcOfWJ0lICOKXV7whFSmtciWbXrZImvuTyfKp+rhOfntwvCFnp2/FlvLLncO3ex57SPvyTcgPQ4vwNBg0o9JRWVnWURkM" +
        "w6PrtGmBg9KZnXi+Y8jBh2F0Or1ekKahQ/+lQ7cfBo/KyK84PAeLlfnAOKcO7kZq6HxDQvDNlJuVlVmfI78VCrU7XjjJi725x74/DOMdwxvS/wc=";

    internal const string U18Pin8Detail2 =
        "TVTbkuUmDPyQvOSjU6lkj7Eu2PgOiJs9k3xcxJnZ1JarjKGxoFtqUaXatuTqOlVbwpyIyrO4mADy8iQ33bJyEnI5A5Ti/CsOJwhWEKjIco0VBY4x" +
        "o1AaL3wjqEj6RgAVQoX6ckGqiSJBTRhh1JiY+J4/2/Yc+30fLsx1b5k5PcuSE1Bc9Q7uSVtg8tFijK+AF/jR7B4Ter2Bp30QuobNCHsKuBtF6CeS" +
        "+DKrIfEYQKHQIZDAFw0p0mUGmeraPPO9tS8dbObsgiCF281BRlQdZJpzsKQHxj+DUbYQOyUNViFhJdGgXZETypvsqWoo8lZIEexIRvvWgTok/aeu" +
        "g6ra5qeu+3NP9qOu977ebZvElrgkpPg4l9JIZU6qvV2zH15e8M2WPAnuo6fOVrnjMSRltA1dB8FxD4oE6DocQ+6I+UK2kRQKSH16DK0ufHGp21JP" +
        "pLbq3IlKQCQ2xMlrBApTyQiyj3/5iJ44ZvImd7250EWFEwvLeBnByKpm1ojCQXfBqcfoqt4lInmupBnnWkZB1hf46eN2rja33seTlqUttdhZ1hYX" +
        "V2Y/50XSZOVAyBzDZAQC6LGaTwq/nWa4IvnftyFqVQTWvIJeFjQ/FMas1eAhciQ+2O9wMoeD2F90oK4cZ38/lQqlubLegaYrIxXlBViEIc8lE/mE" +
        "eE1y2WTT8LcMachDMslko+PwHvUrm6JjuYfndb+eV3vdg45DM2149NGZvj/M16jz19eXfW5uvJW23Oe9xamt9WizS21ZU7bWO/XknKLl3cadwg+T" +
        "NA85cyIsFVAiYilMmo+TT1btlVPgky5lfZiu0qkO2EDT0dfwvUv16DtOuAietpbV1bqUuTj7FF5rpSUU66e5Op+tllY8RpJDi8acf5wQqBQCiaq0" +
        "ulnToT5GSnEE6X7ApPWuePfDAf/3he+if/vhFwQ+j3/buf5Tz9vVeauVK5d90R4QtBTzUp3ez2nlhDAvP14xEPgLusUTQdR8o/pYGQ5RuFdFt0P3" +
        "Q+wOD9IdfnZveNSO0Z0CVnuBdgz+8oOqNxXePsuxfORtUmXLmhHTpnLoCXW5i54v6A1sP4SO12a0L6Gy7ZSU7bufje27n+mf8guiEboaAOm7Cf7s" +
        "GPgf";

    internal const string U18Pin8Look1 =
        "PZRBctVADETvQhWsuASX4gDssqEoFiTfkmZO8SWNncPxehwo10/s8Yy61d1yefmRGVZHVUS3HRW5gvssfyvL3/3OepRXVIe3bueqWXPUqGXNv8nd" +
        "aP2pkWP2o+tY/qR2lNXpzsmMizrly/NX2+iMdOH4aUn9bgcx6gE8j2N556B21Jxt+agGERCqj9zrIIl1wqetv9lJEfiVD5hHjpM6kE5jL2+itApK" +
        "+eVCg5JqUL+Om7v1BADcGuy0V244fKYHtbU/Kg8xHB1LhdW9ox6rnpZjsctX74aoRD9tNUaqEyHXZ34jaWHQjrrpI2iGigl7N/ipNSmV4h4i71k2" +
        "8ho4c6Fe8Mwb6Ue1WJ96eyAH4AcOouDNrj6ENAoUYGHrXKbaH6idD56p945y/xHXd27o7KwhaUHntFyWMkqJ1C85UVstu9EvH6cvVCYjgSrKAOwX" +
        "Lh/n1zijnp6TdaVrRZOQ8DWwr+KtkBNltsWFajxFzzsDY2dO9947it5PEtQvaC0j4DxWbffjqWelCi22BymPN+aFZf/85QXK2EYFYWqL9v15DszD" +
        "YhLiSwovHEJxfyQO24nq+w0ySX04xZBs9e7o53dq9Zu3NqN+x16bTTv0lFutuBgoLvaadAfdglwe7ZdqS2+Ml8f0dGqOaDX90Wql3+yeAl1zbpzZ" +
        "9xxO1FOeyUnJ43XYzo8YaorRbexZT2pfxQyRKov6iWsQOp/GBKHeFIPY9Zx8m7h+dHSnbT2Uw0MpX7psOWI8G6WGEpbrB0KcckSmVRypoGIDFW2J" +
        "ytZ8z6BStZPxkeQ7VXjEuVONxNbb1us4j5THzCTfFcxil04q1ZcmU/3A2zlZ9I66ewZ0ba9Ds/fhkgnmRXMaSgOfu9B5nl2TWJpG0vm0JUcwiOW8" +
        "vwR7BCt3ql7vVE3NukKaX2bP9S9pvTvcHPOd3Wh2/QU=";

    internal const string U18Pin8Look2 =
        "LZTRkeQ2DESjcQCXge//cnAQzuJct7Vf3hkSAKMQAGouOL/muFQ7K5FUd6PRkJdXerwqZtkrZ3n05fymVZvny+qvbcaT5+xkJ6NXRUcP/fBkGau5" +
        "KletntZe7Z757Hm5te3ix5u1Cnb2sz+DMy/XeruV2LzLrG+r8PqNhoqoyIo9JvcLHl5e0c36FaiwcedM9w3jDeOfnOMJnWDfqLS8YcwnSgxsftuu" +
        "uGFMmHpkgEMJtXgPdopZHSspoXJy2x/QN1pUTekPP270xYuaVVFEogD9ctBrwLs5g0u4A+M8PqmSqjjXT0sxaA3j/f1/FQJ5tMQNIDYeCvMLxkCL" +
        "3CvfjhqjIosc0oKXNaMerRpygdJi1NVLnWFhysHyL7pTjrt2TyxOP27Ixk1deMLOhpFqaOieH7WXbWppVYewJaNAROse/98f90ChPxm/cXUbzp0G" +
        "3DO/OOTKkIqj63/IGerJl6sfLxcsOD4aLylAKMLzN/aspR5cS3jcsU1VleP2Cw562/1vzqPwoQzTXa3Jl6m0bberH1/ChYukTUnLIKWKmxxyJUvQ" +
        "cZJJSuoTVWgiQHWwEzaytpVS3ja75ew5PygE75RB39pRR1Ao2eAq7XuA/jdnQ91IZuy4c7yC3fZIe08L9jcBcrl9hfXzzodSSXVKrzZyT+0iIPIh" +
        "hjrKrzgs55612VMDqnBpapk+dVX6tpg0x/uJcNuca7ttcirn6B9baVBmUinuNybJRr2K0eO760ol0/bUrNLjVI81q15UhQ8nRfc96h9TUpy4TirE" +
        "PXU9yXjNPChCXKRevbYz70xj8BnhOv2gjbaV1aeSNJn2b8mo7eO5/NEs5JkPvOrR+8yr3tTXSkl9z3gca5Wwg9/q31nn8K/Sl0co6qf82miz82VU" +
        "alDR7ylpU1qlfspLNGDEweRLEFJIVmHM7+uMh7xif+pLx3zeNZRMaf0P";

    internal const string U18Pin8Look3 =
        "NZTt0dQwDIR7oSHKoAoaYBjgB7yX2JZTRfTha45nHZibOcdf0mp35RgxykaWpfnIfvgMH7cl3xY5ZnxPZ+/IaD4tpn7O3xV9RgufPnPmNbOzyJex" +
        "EBYtfbyH21xGPPPg23w1Z1wnf28fxcBq+JmW3a16j0WYJEVeRoqclrNiaiEm8w7cOAE60qLaTAbFHPn6UxpIDXIiUIFFdGU2QI6awZ6x4TdlODFB" +
        "boJ9Adt3YRfRKS29nzDyk7MgcN+xlDLHAgGHGpV5dCrLvcPqZnHk0V2ZLt9sqJZL1D7x71OjTu+KKMaPKzb1pTVVJbzURh26DuSlDROWPlTqgqpc" +
        "LZql4vvHfWUXPxyL+FeHqujh3Jg53nONqimkI/2lkRyARWMxCEGWdcaOQp7x/lZsj51zQ50SPHo2aSMHXB5bcjKlrQWtwj7gpNo9bM3FeikPLDW2" +
        "vljBfkWTEmLMtzbk2CQ9bClXtRGXy1V+YbIMqSkVevez3EYpEVTN+NgZG/XgLVtEYsO1aMNbxYES8jE7D/8iZW7PPjzpm38wSlEaIT5RePXkfpyy" +
        "onf1AuLgzplipUeSFwrMhKQPMThku7h2tJSTlUvEUcfne8t95VbJ0AOU3dfZXSLsHiCz+kR36RIEvukeEkeJQZPn1YXLdt3zlbvJuPvfuwz4QbqD" +
        "rMfxUCTnqoeMvJtB+UtTU2fQ3Zr36YL0o8q8q+vnZl/aqhrFvvJR+rZqmsvt8iU85dCL0eKU60Fb6oIW8pUf2B2NFV8ZOC2lILPaE5/dK7e7n9nO" +
        "25k/zpcroOruoGX2Vof9JjOH1HveGw8K6vNujBV2o2dPMUaqNZ8e02DyLaX54zC9Vi7jKQYv3C9kAG8rvQam3qsX7hQG/6etWOvy+Ln8oAq9jbuL" +
        "Hfybp8283kvpfn/dTwyX5UT5ZBRvhbxJqnu4/QU=";

    // U18's pin 9 (A0).
    internal const string U18Pin9Detail1 =
        "VZPLcuJGFIZfwoOQ1H1assdcGiSRGbuSbGYzWWQMeJndZJiL4C2yyzKrVMDQQhISuoIEEk5q/HY5OKlUZdXV9dWpOvWd/786XZ2k41VN6pf4Xlfy" +
        "qXW6eH75Y9W4rk/05UmuyL5iJzgpFanVE3tsVIAD2qNUNfFPTo1KwZc+Nm7qkgv6Ok3atHRVbT/ZdAqXDZxav/Wqbvct7NJ22YZUSCz0GjnXgshk" +
        "7tYyH8ihNPmGeIFF48xcm+AhcbamuST5EQl1NxZd5x8MB5zIZstwiuTh+IX7xA1suswm5hrWdqFlK9lMwC2+JC1WTmu29yVearFdl7q1qngCgzyR" +
        "Ig7Lss/mvnxvgeOouhDSyKQibo44PDgqW/jqvcXEWtHFShqa9OGZzB0FfveUwXgMjjLWhTS0hjSSRnwIQh2Dqw4OWikUPZuueLKiN2k7g8Il2v6j" +
        "1ykFs+qdPj0W3KGtNO3wIYtyk/qesTXodo0eAtMzSBwbPCFxgMR9Ju7/CP2H9CMDtlOXubPA8oiXTM5kGtLdJE+vtXIm9EzIRgbxB7wFO9ihtvdI" +
        "F7eb1blupbse/Lr/fDEcwytXAKy85ngAjg+6cNVhhzqxNOrB0iVs4clIhA/af2SIHlwKSEYDNAj6L6466gwBSY9V06dcu8mzFnqQL7NpxtM53KSt" +
        "BJ7z8DFplVq2VnVnrZibgB4+zXlIfXsO32Se4ZvghwbDDKxMes5DSDauSbPY8DAPW5N5obUyyKEwcOiZpEioj2QVWNaKrA+fWqUL3z3lbJKlbe0w" +
        "y9EDQQ+b/HPQQg9/nT1w19G+KVK83+BuRCN5yEdwK5TxwFsq1j2sxTkPymBIRSIPe/AgFLZwlRF6wKSsVvKZxPLdv8TDQVg4qrYQct6GXXZhlLC1" +
        "nzL2bdbKWCko5sHpJWcP7RJKO/Dhlb/nWjiLWTCLrQ0J38c8J6kdb2Hi+r2M3sYbk21ic9MnYdznOU1jAyK/lxqA5NyajXEmXZyKMSNIOMToLzvy" +
        "7g/YMo4tm9lPWowe8Baz9bOHFPKf06DN8rBx47vyQaqblfp4Ubys5aJ9elFATXd6oRTagRV6rVRqrRxVdmocWYW1/1Oq9FLZXx6aBavV8vLYLK+O" +
        "8v7y8eJweZTLq/pFVnfZ3pPKjratu/ofFd92IE8a/QMk9tec3eatkpWzONZunOU1ZO8jHoDn2XBurwv+xmbrwDYFXdZfuiE23oZFNHno+ex1KAx9" +
        "uzRWfVLi9QOKjaBRYng96gcm88P+skfq0jy0oRSYM5/jDnPcIaq6bznkaRd9/DR90nYf87TFIo/p0UYyfhzRVLozsL1krHmk9+4ee31/KaR35hjO" +
        "jcdDK2PNV83Rvd5yfqOv8PpvLLqMzv1YOIo298hwAEtBLoWQ7yxaZK03PXbwOXpQcYcd7jCvuHf2QHC74uv3zPWaPP8b";

    internal const string U18Pin9Detail2 =
        "NZRdc5tGFIZ/RDsRgv2AeCLEIhbFtXuTZtLetRHKTKfXdZQ2wv+lV+1MHUuA+BCwAiQhgeTp+N/1SHault2HnT377vset3GbjUE2N4VRx+TycadO" +
        "qrKXUCuoNOZ7g8RCmTBZiQrBSR6b5QCL2KZJzhNLScWAVWglOM5iszgRrp4JOpESF8LC2SdARLgxTW5zO0Hrm2Kp0900VjcxYrW6cdtce73fMlKV" +
        "iO1I/fmxVq+WuTEQ3mAvN90WH6W90nYPhB27zUWL2otDo1y0pL04NuhVKx9eHeTmNPaOjdQ7z7stzFsd1vVWOrDDiwa1kjjSo0S2t63QrhsB5xWS" +
        "WZP19LFSr6qip9Y+flm6O1aQpPjWWqb4u4eGlhO+IIvcvaOZe8dnFtqvOEtQtOREVDzgNMptGmZ8bqGm5izGUcKxKLm9IFHOz4Sjag97cJjYOK1+" +
        "1WtH/bnJNHcvDFLdFKwOyTXUMDnXcLvTSr/LFwG5KpbsPfXlMYmU4XhMA8VRrwJp5ODXgZDYiMwChdxHynhIg0DRfL/j2DjIJYd9JR+GxD8RT3I4" +
        "vhedkUnuWwN079SGmrnNWHv3pMMLc0fE9LGkV1Vvq9auH2hX6/WARJs/2QoJd4njSWhlJHMXNLpdRnyGVpM5E2iYpxwnkZVZJAstGi3tyEJCWMYK" +
        "i5STOLJyIAvQIX0mux6pfQQ1sLqv/tMyLXeb3xhZn3SIQAd1ffKfWkaS5i86v+gOFi8c8wMN0ZhG3aEzJjEZa6Ey6jtEdBxzTC/De0w9YG+JHxPN" +
        "DxWnTxYrYGQeInofSWPQISGqf9pFtqX+bkB3sUk3kQI1bBpD+3vPWISr4uw/0EGNO2y5oNdlqS1d21O8+g+Wwj2n2C8+WhGJsyn1Upd7ig8kQ0n0" +
        "+Qv+vvQHESepB55IbY+jXW3BrjjkuBSDmBNYpVFrFD3iFXrGQAdF3ZbGVlf/bQ0taox3jIIOen1LrqNQvd6tGbw6Gqt+13ZAB3lkOgT8QCOZjz+c" +
        "iObLQ/CD6L43R8STHTqMZHAKD0Bhz+uObOyLLrz6zJdPfnBAh5qd/FXoZFPpbw26aw168kNfFVDD3Z6tdNBh8OOArnxJDT7lVonFLWTXFZDd9CY3" +
        "oBNMBc4miVk8Ewg8Sn/P2ZlkeBIm58An9DKBwA/QU5c494LE3PXVrS+/LBcMdFgUetV/9kMfagB3asXeePUTKQP0VypV3QbljXxAjQKxxwelkSHe" +
        "5Cg38P1AH5SmAzFXDt3TOnC5kSDu+KED/3eO5EGC7qEc0EFpFQoDOeK81Gud3D8aNCl7b0y1ruBEHxVw61L/gdH6P6Zuav2NSdMQaWJuQ3rLp/Qu" +
        "p3heTawAL/IpnWeuPUez/edzrqd4Vn3kAflKZnj+lZB5OfkCKHe/qJfZ3C57oO83tf4/";

    internal const string U18Pin9Look =
        "HZRbtuUgCETncPvEB/jK/Nc9HQWVzK7L/jNRgYJdZslS9EvXFu9F3ZeDkn1MbmvF7qV1l1miWbpNr52sVCt6bynCT5xJiGSm2MtjrH6GTtPrda3a" +
        "Z442ymK2kTWRaPSDlgYnuOE0VEPstqlYwVUJG5nOum5pWTZPfPUg3Osk2mmkUcZwGkcQUi+8Q5Tf9Jbh80iTetDO3HkZFRFUhlI0910aYra12DJq" +
        "R9y2pG5e+N8s7FEslbGp9kGkSTQraXiDfOJXnTo3InZ4UFfqTMZv9xJ7ckM+84PmfepLW9tGW/JE9SZtFctvuRBf7l00Q0f1nZ7fksbDlkYoKHCE" +
        "OPlxKyqNGVMf2WKSESWxXBq28PTePnM5/kICar9sN3SHLFltuy1tzW6B3ilIfMnj3zAvy1F87+6bephePkE1i3NKz6510IjDY97GF9Y7PR574vQp" +
        "OGR1aWyGc7sj41t2upclDRMaLK2cZu5pjJB6kYV5k0ZzewZz6ZfmJPFRvrwTLxZGAElKEAimFpPsePrT9r21HKq87dz2aMaHqrZuZJXSaSQwuOVP" +
        "z9iLYfym4QnVXuPJXn/2yHH0DJai5NA1LjedxLQWyCvfE3ETIK3xBVJrl//dQ966hPDFRflLgn4HZX6AkzgRP6I3CWQPJwvin57+Zupgb3xjnK57" +
        "VbcYmVzntzY78GIWoKrpzhWaDFQdDtKh6tx1BDvw6RmswVOgf8Z5yUddfuJYnEU4GHgk8z2BBJGA3OqM94vTZ673XrlsYwmQkKVaQuJWEemJ/UOC" +
        "yX2RK/UkyS8UHgFXgDTT6HrulvzA0GgUP/6C4Qgbn6kwlKJ2+Zxquc3VyvYnY0N4sZgFijCbEZGRoLQm7SQJ/o5kg6+ll4U3lyGRYNMBH+GUV/9G" +
        "0msNh0m6vAReePMNdtHb40Hb1Nbmx2st7873elzq/AxXUS11zOInWpzdG88wCekgieX0pupDxx3TPQR3/pxa5lFh9252mFX4Dt5GQ1nO3O/VdukC" +
        "ivrVHenxMWHJdnwN8K+elrt6PB2seM4WOpriGBTEwoxuODH39QmdOSSlddCFznI4xrDxxilowO/EwyLtML9V8VwdE4PXrZdGGGRHkAjv4CmB8+Uf";

    // U18's pin 15 (D0).
    internal const string U18Pin15Detail =
        "TZRfTxtHFMW/QaTEf6jt2gYa3O7cmdmZpBKxoRhVqtSH9iEBO5AQxa99aR8IaoAqGBLSBK+B9c5dG0oIyW7wOq36GXvHpFI0Ws+sfxrNmXPu3bZu" +
        "a+mjlkeoYFZ6qMW8eoWaN8TijpYNIo9QLYGsoiKyiIoviwXdlk2N4pHGBizyQZZ5LQYfEln0YBPw1zhn/owGqfpNMEPhtFjSK5giHz0VCTvK9CaO" +
        "8+z5cb430csGE0E6SAVpeM5e9FImZdJVVmWsWgU7V1kNaAVg3+FqPWb2jf3/30+8n8eJQRrexmAyUHfC5LeCibjjTWEZY7ccZsOt0kj4qY9cYKLh" +
        "vrhLdw59JQJUs+DS7zzTvVDxFdHc1ZJW8jhUs8ztoprj+jVacp9Ik8gKucHcqsY50HXas7rInW280S/AeZzuVnhdJB+58z4pMJOrOV6kJvs5M2n8" +
        "G9Gkwn84f6ixCUtCN7a1RNJAD51kSAPXgXWXL/1xpcEndUxRLnxeUy5wjy9vfZaIoET43IJGHpS4xzfh4kPeZMiH86jERwk4j0nDmxicg6/NJJIf" +
        "+F7tf/FL1OVqRYWH0OV6x5P6rKMkqvBJxUVKeFUHoSK0qjvyrzMteu6YGEt6oeZdmj15eqZlhzZB5SUqj/3I3l8LSpCccMyRDxdxip3HRZNidSdK" +
        "CkEZDvcK8jy+nXsdgRtCTWNHPNYaofkzVzs/SB02pMAjBTVFbtBtDd22IRYopSAkDTYl5RtLKBdoiu+oMr1QiXZf3WHC62c9zvaT7wNbfhziixy8" +
        "i1PdGbbIh0NwWqMiG8XAR7FQZ5FQYQAb06SBC8riCA65bnekPj0QClWwMWU1iAca6aRDvkY+DE6VzWNj2lYKEdJDDj28IuL4JF3ZLvuDjExYJ8qa" +
        "ohhuMh2/y2Omn2YX0Zc44XR2C+ptfKMD8FQ07UkaEdZvKvS4Wv2kYacr9GnHEvVkRmNXcdLgWw0PdFecnJAXqNZv2krhVoMeE480AJVXqrJVHvaz" +
        "sMC89jAo8gjamOrn3egi1XXWZ6wP315GwIYRU7vj3l3TeI+6msqHupqyaPBFPSaSCGVB5JC7VF4bLm/w+u74fPvArNsb16T1gVKCrpnC62bqb7ey" +
        "WXo1yIoh68bPguIugwMVv8ljbkBZTA/3Ru3RXvLvtTvOVW/ToP6lPnZqdrCaM0dz9dOwK8t6WX883Bes7eyyZ85Lf8LPBhk/Y0mQdXqDjNMCf1SI" +
        "pdM6+AonY20mR+7MVulFPyM+sM6wbOvidyEub1+GAOYudS91G2jbOiu8Sbe+r0O5qsNlsH1tiQr5qviMUBrWD8lpz779GqyQHyYce7JV4j1MOa1L" +
        "NymY604rvmXGGvB6ZasU9zPfPGTepQwKIr41NCWq2jVUd9l/";

    // U18's pin 23 (POT Y): a ramp to 1.4 V the SID empties every 0.52 ms.
    internal const string U18Pin23Detail1 =
        "dVSLtqMgDPyn4nalvW1vbW9bqQryEP3/H9mEGNHd7plDMsEAwUPGRRejdXFw4B2CPTEcduRZN5LHGYpH52HGjx7ZiIgerZsoAjYyGz0OtH7iSeZ+" +
        "ynOMMMEmYQxTwG9IIQncpNryWBSlOBS/wZbFjMyKshRbJsoSVkiBFnjyefDylF/wWpgBJmTmzIjnM7agFVSP2H5ZTp7PEpQkJCUUMlXE0VIh1bXe" +
        "Se7EqqrlFPm/qvJNtnvlO3OJlLuK0K5Wcs2fT8lnrP/hp2qoWrwr3z5jOYtjmSuW802wql9yf9gfv0p5kufD5Xj5+j5dT9dzda4ut8v9+379uT4q" +
        "wO35qp63e32rfwD146Ee6qmeb0DzfjWAuqnb9tXWAKW6TnWqNp16a630O6Fp+sY0xjStaXsGudb2XWcRrUNrO20x1K4DaIDTMwFor71xxhN0QGd8" +
        "son3wYQeEEzvkSSeLPrQx/R5oCSYt0OKewsMAWxYY7B26CN6hI00lsi5gRQAMECaixaiATrckgb8qwtrfWAdIC2ggRqQfKTuZ2XAXp+VwJFGYFej" +
        "UpAykEawSpAqbJZBnNZMSS0CWpSHsbrtZcFvNL8her1yl3sCHs7qLX/s3dS/qVvmluAXTSH3yl+b7LiLc0ctTGxVhfAH";

    internal const string U18Pin23Detail2 =
        "dVSJdqsgEP2n4KuaNEnTbAYUZRX//0feLK5pey5zZxhABjxc+ZCPp6rB1LNSVV1XVfNqoL1k89JaSjCtZKuValULTXV13dWdssCmNtAzDYAI0Fjb" +
        "aDZtNbJ2TjvdutZp33r0jjrInesg162AZIi9McH4AMMBYAIwZgI0iDBGXmBDsMHaYGIXDcDGaCww5CIjWjZk8H2cBmwytne97XuL5noXyZA3gCk4" +
        "0UFLNnHENjHBu9R73yMwQoe5wQ6YTcn5hH6L5NcRBn7wyQ0UUT+seaAowJQQBsyB1U1x+JcVxa4QpciK3yHe+kWWFeUOvBgt4yxiNUssYwxcw8iz" +
        "hUfk8y4574mjeSbKQqzrELyTyOck96cacN9ScJ6r29Yw5bZROX5lnfsV5bK23PF5aV2+3A1n54ljXThBlNPpfpz+zxzfmfjxD6Z6pzNPO2Nvv1v/" +
        "NPoT2bKC75XPOp0YKis/9vmh+CyPx/3+dDh/fh2/jpfT9+l6BtzOl/vl8Q24Pq/PW3Wr7tVN3l/yLu8PCXogSQtADaoG1WDUA41AUrqVqAayaxXI" +
        "AQGp6QAbNQAJsA0KgSUlQPMa5YAkAFWBglEJyN60AF7/LBDGE0gDzPbxz1rAkelRCSJqAhgqAz/0ycfZLzBp3XOgDqgG7wrgIunDCNQAVoDV63ee" +
        "9SBhRApAHgLKWXzR7j8=";

    internal const string U18Pin23Look =
        "dVSJkcQgDCtK0EkCuv4bOfyBTe5mMskufpBkARvbbOt553r19ZKvrEzMFFnP8K9kwCOeI282j8BqtO/wzLVCWYF3W39iv/Zc/Qctw/trBAeTdEPB" +
        "hJNB7Y+CFhIDKw/5xRYMBdt6/oh8ujVbUQToGVuu2SvCI2oswnb2Ga7b7jIYqj8VLaKGGkHUZNTBcOduTCg8CNM4ZkgkVUaaO7ybzTR4sM4F8+Iu" +
        "2VWvdk/M5sLgbjOc7sTpTtEalomZ86K/VNl0i0tRp2xK9msuyjlrvKr67oqXSfXtSUnySNSE1t2U3AjSaWCai6OdxvB48py65qq8WR1Rw0/U7WOL" +
        "IHw8b73a7In7CE+6i9Q9dNW1dvmLyaWBjVlj3XGRzS5KaBOfhJb/OoJ1HyL85XcQ9nmMGoQamqGzvLh3q8lnN+bCD5/PeYlbqh+GDytqzf0xf1UH" +
        "nvvx+XoyuvwC";

    // U28's pin 1 (a switch line): dips of half a volt with the keyboard scan, every 16.8 ms.
    internal const string U28Pin1Detail =
        "VVQLrgQhCDvQE0wA73+1R1s/szHrAmUooOjpWZbD02t52XKv2fKstmRic/zP/aPNhAl/0tx6+cYrp+fsdSLNKu3Wq9k6UsGvfBEHP3TyV6MLUsEA" +
        "Ecgq+pe0knx2uZVRH+Rwg55tX83XGmiYA0vcsejZWRqqmDWVPWu6VX8WPoX/RKQM/3bqfQWv05VkfKTHIkHHziMn8hs2dBYWdA5tEwPXlMyIdZiM" +
        "brHPYJ9CPB0rLAy7h3V9ZTHSBgptBViLwyKNa4z2kT/+DbEC33ak9rGA1juiOiPHYQGivW1a+fRtbQpUG38l3k2bI0dsBZ2hzUKrPyOvSzdKFie2" +
        "rIfj5rDzvUjnYig/o1kHa+8+FPtArHs2+F1BU/1gIrMrAjqLIlSbsnsVHvnl81M7C4xOofc/5TLStlUnUgNnodw3664WvDcXvz3hWb0zDvvpet4c" +
        "iKmriNQ5VPehR8RzMA/w2b6pYbqd4d/deKfiTr1k2P0goddB6LuXce5iCUMOnPLm1SQM3mjMJrDJCe7TS80mAeeQ8gYLdb0iQMdXF65XwDXtemXy" +
        "zJamjh6c4paX3iFbSmgij/VmSIvz+H335rzIntG6L8S1Y0I1+0Kxl/8D";

    internal const string U28Pin1Look1 =
        "RVQHbttAEPxNLEHklS1Xqf9/KzN7RgIBNEiTOzvtpk6dMqtM6aO2pLdc9ZILf+RWSXLfrXYdU5fa/Kzt06Z2GVJ7bbW14qVYMcuWs2fc42GVYdv3" +
        "09rD37IlOof0yq88K6ZiLhAA8fOerRSXoXPZNl3TbE7F2yIds0qvBUM9eU4Asey4Lb1gW1v2bc/jj28HhoGHYLExXp/lGbuDwkUo1Vvv5MED72F+" +
        "XGUQo1cwAZInUMF4zyV44HmroO3P19tzfYGC7SgWIKSXljVY3JU8kiaolaw2mTFf1y8PUmlCVcgdANkTUdrrhWlUEusHi/4lFXyJZ2BRBxbBVEDQ" +
        "j+CRgOMFHy3zRa3AWhU8evjxerYM4HC+gQd0aq3i/SnB4wGT3Ta+0mBBjNL0tnDjAhZ0ksNDhy5y+OwVnnMn8qgDWsFyLBc/uhE2DWpFHrDcyWOS" +
        "xxwleBjG/ybr1j+z5dzoudG4wwNKwQgiNPoOgZ1+Mx2wHA4hWnMJMTZ5hB/yy+O9RoXnVKpGumA5tDJ4juWJAUPgy9BgEX7kzsHILXIFQg1iATuy" +
        "S4x2kcjmZuQuk57DD0bq4iVSJTdUHkovNHxHoehHDR4kAfaRW+K014qMTtkAaRSLuVo64iGIdCyDudE/5goxxvXwCKVgxaLnTC9ZvHFHR+BJOnox" +
        "CbiGH/to1U4/yIO7WWT35CpamOz0Axg4D/S9o7ODWxFkQKeTKPaQFWzRQvTjaOVEWsGebggzkhWOx3xQue0HPYfnHR3azBUXivmdPe9HrQgVfUcb" +
        "4z78WP6ck2S7rW2n5VNec9bkmqDTv35Ez+ObSeNpRpxWOHkGu9ChVHaeVnZ6XjtPE2j62NO2o+fshyJXdUSrsMxFP+pVP+w5TsU7O/4ZPkxlqv6f" +
        "V6UzReG5I+PmGa1cPPtOrnZ0sO2/";

    internal const string U28Pin1Look2 =
        "PVQJkhoxDPxNwhb4kGzJ1/D/b6VbTlIMQwG2W31Nbrkl/ah8cEsJ33IvrrPtvnfvq6/VZ5uiQ9zrkNeZbYhVK8V6qVZdRh06sP7Y85g/XzvW92pL" +
        "p8qc4jgyAUM+CSBEacApXoGxe1vvc4yfOBcguIbj2Gq598JXIW71IlNPO4/bczF2W22qAgHzlJ4VNJKQR9Jfa0gxcV1gYau1FRNx/QCAeK2DHHou" +
        "uPUMFkAp+Et3x/mPHfcneOhSXcT4WVZSw/wfUACJBsTUy9BJjXD4jvvCD1gt0AVTB0bgdPJwwQUedr7mJwHn6Qe7iAC5OFPwkM/1IyverdKPdToZ" +
        "hB9KP5wQwMGeGjoZtfpZi26BL3UiC3/6szs10EmCjml4LnVK/MS31KsPxR4uBI+rLP2AVvLaxMH5YGMlgwawa2hFP+i7Xw/BYd3ZbqwEWpFBbsxW" +
        "8ODpfb/txEzzosj0yyR4WKlBDnEbbQUPC0/C80DBLq8R3HCdTMJz7FrgwRdQOpYyVThOIr/w2KgV01vIg79cHnCc+X0uj8Vc6fi9RmWybj8yo9ta" +
        "Qt6ZXYQq+tEmaSBsHBoshDoFiBmSWwd7o8Hj6+f9Da1Wo1JUmTwye/HXD+bqAz+msoMNfm+lUpMVlDIrna/Vg0lGuPy1N/BltePnC8fpxxMYmEsZ" +
        "R2K0z5WLPOgGOjhw8OY6Or6xus0RqYLnZzV2qJqhI5VCIc8yBTwQX6gFFsYByX1Grlpk9zJhNzT/zxVUeu9jNBA8NNILVZypzah6vj2XEf3YOP6f" +
        "5/3vs0Qujw6t6IZECem5obbsN3h0Wk4/Yqho+k3VdZ09Jwbe8O/mCihncyxaLgsav9DzmyxCZM0dWhmzy36ggbfnk083+k29+LwiB2qVnb3HhbHJ" +
        "ww6Kjlz1E8EVgnj5Aw==";

    // U28's pin 5 (a control line): steady, 0.55 V of noise.
    internal const string U28Pin5Detail =
        "TVRJksQwCPuRzXmA/v+zBi0kqZS7vQESwmRkREXdznsLY+bzzfZ8t2d4fRMnuIuTvPjHb92bOLzN07G5tIEZ7Uo+cQOnyX1Z3Wz7gfV86fiI1WF/" +
        "Qjex0jgQl4N+53okBhFXcjXXu87sCn1F7zm8EWGKcdF+0CkHGLN5frjbV/eMwzkgyo1Y9gpUsTtiW/JWziDjkgW4zjj2J/ZBnxXcOY8NMymFIn/X" +
        "DKSF87DqYP8QjbJpzGQkVmCJmVXtiZNUsISTbMAPGSzvJtWqpx6ohdZG9lgJDWYz33rAmszpCuddqrNFZ4t0TGoh/ETrWvnUZLRZv/WVyr2Qh/gS" +
        "efxVSC/hNnt4Mb8wOv/2cqUuzPRTXa4i8Oq7WTot7o8KrQpWxWpFHUOVp1jwdoqVp3rIfQGy8Rt7vNlnGIPrJT7sX5RjOb6dC/qrE1TadYnZaqDd" +
        "2q8MA3FVrSFUKQThF6dIpwH8WJtg5YRz9nKih35fI7tALF9l8VWyjvaYr3nEy3Hjl7sN0i180Tef+oAy1CRcW8ddY270+2r7bBfY/uPOUftqxaQ+" +
        "fWd7hqqvqSJb1d1OEJup9qsYvH1WV/nH+Ac=";

    internal const string U28Pin5Look =
        "VVRRbsUwCLvQFthvcKV3/1MNbKCbqrZpEsDYTuHwa+EeYWEefLsjx8inc65GNiPkakbYNYtbcRWU443NR3TGum8+qwK/NAvLLJa5GBoGjfkO3WHn" +
        "Mk9mzmDUzQoFIueUqdcS51NdEOPlaifmu/pgBWi2MqlU+AFOfVWtE5cMgI0SbXXLqlOxymnHzQuFDy8vlfuwjql7r07yfapuPo+AVatiw5e32gvx" +
        "5sPMZdugFjm8rFGr7KDqonlQu1Uno04z4fiWmpCO0Sp5a+p2V28Cgfc86/uTLNkhVbD7lQw9xl4W9RnNG3VrJB4vURxMl+0xKUEVPvp+hIEdWGE4" +
        "7Zthw0J87oW9N/vubQ+J/dal+3IyLCe3AUBPWQ+bee4NeYd6eYVd99eFNpovY3Ix19G8sAejn704bP/Jnz6cDP7ylOKMDCmq1mGjzJzCm85NPRod" +
        "Xid5Ix8NtwY6P/UhfvRpJL3cXt/MBTqUOkhv09nxxuTjpfbuumv+HcQhV9lyQnY+PqeQvjo6K8XY2R6sEb/adE/t279OYDUT9xgcwLBsuuSgsHdm" +
        "/k/vPw/rOOk2fc1p26L9b4SPA7OV80P31vnw/5UW7WNyVi39Ag==";
}
