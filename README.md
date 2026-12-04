# ESAPI_Contour-AsymmetricMargins

> **This repository is archived.** The code now lives in [Kiragroh/ESAPI-Workshops › Legacy/ESAPI_Contour-AsymmetricMargins](https://github.com/Kiragroh/ESAPI-Workshops/tree/main/Legacy/ESAPI_Contour-AsymmetricMargins). For cleaner, current ESAPI examples see the [Leipzig Workshop 2026](https://github.com/Kiragroh/ESAPI-Workshops/tree/main/Leipzig-Workshop-2026) package. Questions are welcome in the [ESAPI-Workshops discussions](https://github.com/Kiragroh/ESAPI-Workshops/discussions).

## General ESAPI Guidance

For current build/runtime notes, clinical-safety reminders, stand-alone threading rules, write-enabled script governance, and ESAPI 18.x considerations, see [`docs/ESAPI_GENERAL_NOTES.md`](docs/ESAPI_GENERAL_NOTES.md).

(BinaryPlugin)
AutoContour specifc structures with asymmetric or symmetric margins

First-Compile tips:
- add your own ESAPI-DLL-Files (VMS.TPS.Common.Model.API.dll + VMS.TPS.Common.Model.Types). Usually found in C:\Program Files\Varian\RTM\15.1\esapi\API
- For clinical Mode: Approve the produced .dll in External Treatment Planning if 'Is Writeable = true'

Note:
- script is optimized to work with Eclipse 15.1
- absolute ESAPI-beginner should first look at my GettingStartedMaterial (collection of many helpful stuff from me or others and even includes a PDF version of some ESAPI-OnlineHelps)
https://drive.google.com/drive/folders/1-aYUOIfyvAUKtBg9TgEETiz4SYPonDOO

