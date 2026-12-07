'@id replace-image
'@name Replace Image
'@desc Select one or more pictures. [Click] Replace the image(s) while preserving the original crop size.
'@author Xiaowan Briefing
'@icon image-up

Option Explicit
Option Base 0

Sub bt_PictureReplace()
    Dim oSld As slide
    Dim oShp As shape
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            '图片裁剪
            If .Type = msoPicture Then
                '添加标签
                .Tags.add "Left", .left
                .Tags.add "Top", .top
                .Tags.add "Width", .width
                .Tags.add "Height", .height
                
                .Tags.add "PictureWidth", .PictureFormat.Crop.PictureWidth
                .Tags.add "PictureHeight", .PictureFormat.Crop.PictureHeight
                
                .Tags.add "CropLeft", .PictureFormat.CropLeft
                .Tags.add "CropTop", .PictureFormat.CropTop
                .Tags.add "CropRight", .PictureFormat.CropRight
                .Tags.add "CropBottom", .PictureFormat.CropBottom
            End If
        End With
    Next
    
    
    Application.CommandBars.ExecuteMso "PictureChangeFromFile"
    
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            If .Type = msoPicture Then
                
                
                .left = .Tags("Left")
                .top = .Tags("Top")
                
                .PictureFormat.Crop.PictureWidth = .Tags("PictureWidth")
                .PictureFormat.Crop.PictureHeight = .Tags("PictureHeight")
                
                .PictureFormat.CropLeft = .Tags("CropLeft")
                .PictureFormat.CropTop = .Tags("CropTop")
                .PictureFormat.CropRight = .Tags("CropRight")
                .PictureFormat.CropBottom = .Tags("CropBottom")
                
                .width = .Tags("Width")
                .height = .Tags("Height")
                .left = .Tags("Left")
                .top = .Tags("Top")
                
                '删除标签
                .Tags.Delete "Left"
                .Tags.Delete "Top"
                .Tags.Delete "Width"
                .Tags.Delete "Height"
                
                .Tags.Delete "PictureWidth"
                .Tags.Delete "PictureHeight"
                
                .Tags.Delete "CropLeft"
                .Tags.Delete "CropTop"
                .Tags.Delete "CropRight"
                .Tags.Delete "CropBottom"
            End If
        End With
    Next
    
End Sub

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAArOSURBVHhe7Z1/iFTXFcfvuT
'@thumb+ uTaAht/jBk0+7MBhrijFgaIbbZXcMaKFRBqUIEhQgKLW0h0kgtGEhIQgoKpigkIYUaDChoUGjAQCyEmqXublJta0lw1yDozqzUX5CktXXtzNzTc96cN+7u/Hg/5r2Z98b5wDD33pld1+/3/nzn3vdAeeDhx4YXJX
'@thumb+ VhHYL6MSBk6D0hH82BfukjkrybmFYKjxnEd6Ynxz+XMkdcGdC3ZMUqMOZX9OWVCqCm6F1mgx8rg2/leu95X42MFKWwJg0NeHDJ8P0LsLALFDwnRV28gHgC7k1umvrHyFdSUkVdA/oyA0sB9FH6QkaKuvgB1QWjzP
'@thumb+ p63VJNA/qXDPciFk9Tsq9c0qUpEG+CweVTX4xPSkkFLe93GB5OoCkcpVRX/KAAuB979FHu0qWkQpUBqWuFvfQDKyTbJTiWLsTi7yVdYU4X9O1Hv9/Xk0hc7M50wgNQDUxNjn4i2bktQCcSP+uKHy60dvqlJC3utA
'@thumb+ Dq+1NXC3kA6JWSuiAiT6v2a4PvKDAz5dK7F6N6VoKG1yjpOG6iwpliKZn65xcjNzhfMaAvO7BOK/0HyTZiulBKLLN/QZcy/d8bfgBvFw5TD7JKiuqDaltucvRNTla6II3alXtocH1X/Gp4sVUwyc2kkrM2gN+R1B
'@thumb+ 0DqG9aJMkGwKH8+bEzkukyD66YqOAtyTYAHpBEjXVAYy7Le5d6GLwkKVd4NaBLwHQNaDNdA9pM14A2UzGAFgT9kmwJPG/uywxsTGUGX0tnhw5Yr8zQ2/S+oz8z9KR8reNpeQvgBV8qOziO/yt+qUEfppX3i1S8xX
'@thumb+ qB+jm976Ep8TgZ8yWZcTi1ePAJ/rlOpWUGsJDp7OBJXm2DAscaTsbwXHkjkBncMrjFlD/pLFpiANd6EvIkybpSitzDFwepZZjbhYn+xwY6LjoXugGpzNDz1jUmgKpghBf4IqHRcLLTTAjVAKn5eyXbNBUTFv+gY7
'@thumb+ a9hGYA11SNcFCygVE2oecNycae0AxArXc12+3UgwbxNf2Lh7yPJxEkFAP6ljz5KKm0TrKhYALs2tpJKAYA6jlht0Yg4hVU+Cal9lH2CMccyp80hsaWx1NLhmK/eSCkLgh+KImGsPD63mQ2PzG2LTcxtj03MbpJm1
'@thumb+ KWPnIXczD4I0nFlsAN4AUTuNtNd4SFn79tb+r8p5cKpcRqVMrFdXVYI4nYErgBeLvk2C1wN0Mib5NsFVbI0+Crkm0AOm4gaDWg8KYkXRG8AWjchDavOMWVtQLHFsBTUklGBlDaU7w8pDGgi1sCN8BdE8RePuwhmZ
'@thumb+ oYhY6rXZ5BSTK2BG5AqVSqbLurBy2kFiR7inskW4V15VPDy5JtAHQNmM/lC3+Zpjd+ObElnR3cxTvyJG9hbY2/XThOMynHFgCAJyQZW0IZA2gK6VIY2Jm+Vvw7R8VS2aFXUtnBN4wpTJCyrhZYYOCPkowtoRigS+
'@thumb+ a3knTDUprNvEg1/mU+CkVpd4EXVBemehOnJBdbQjHAOgmC6n3JhoJR5iWnA3Bu4EhdKjO0k8Of9PqMWuJFfqUzgx9Sy9yTXjzwTH//8AL5euCEYgADWNwuu6jD4Mz05PgRSfuCxp9nSfDToOE0gNpFRRvptZTHHm
'@thumb+ v8AVhFrXGH0voo3lfIsxlhhEVDM4AvKdCK9xeSDQyeepYKhfWS9QzHKTg2TVWEYxUuA/6wiM0wtwsXOcgkhYEQmgEM11IS7DeSbR6kNYaGDTLT8kw6s2INUo0nQX3FEnh84vCqNXsLiFANYPKTYy+RcD+lV1P9NV
'@thumb+ +cA62eyp8b9TXwcl9OI0fTsekysJPGjYPzp9B+CN0AJjc5tp9q3tOU9LW1HVEd0pAYmDo3dlaKPGGJD8CHJwI7fkXjxrOpa8XDzZrQEgMYrrm5idHlBs0mEtRRSL5iSrX+GC22luUnRzdPnRvxterlwTZo8W1osH
'@thumb+ 6mWRNaZoANjwsk6DLS42E0uJXGiNe5hpPkH/M7jxls0gwkH8xPjG7wW+sZ3hJDMh0MQ3wbNiF9tXCy1hlgN9DPl6Ep2QF64y2CdaEa+SqJ8opkIw2LH+SWGEcQT93SydX3lYpPoOZNaA15l3qDrZxoeQtoBT7Fn6
'@thumb+ YWuF0hrOWWSYJ6u84EsGKhKXyIHgf5jjPAp/hnqJdaTl3jvtzkqQ/y58fepYnDajLkBU+zNzIBlak6Dd+IjjLAl/hU029B4ulagzwZsps+3+TFBForeIrSdYwBfsTnWVbuoeTa6+dG6gaRcufHj3k1wQsdYYC/bg
'@thumb+ f38SzLzQW9ME2IvQF+xed9SJJxRVgmxNqAVolvE4YJsTWg1eLbBG1CLA1ol/g2QZoQOwPaLb5NUCbEyoCoiG8ThAmxMSBq4tuwCUbrtWSCpz2hNrEwIKri20yfO3UCNaz2Y0LkDYi6+DYc7/BjQqQNSGeHdrRDfN
'@thumb+ 6GwicxrdOYHoItbk0wAO9JMroGpLODLHzd/aO1aV58Nh0XFq6jTlzkF9/I0MtOCDaB75LLuzekaB64m7ssyUTTgLL48LxkXdKk+FTTK6bPuqbPVzd5JwR3hVLkCG9MK5rkd60In1KX+EXFn9PfuJn+xhfK3yoTuY
'@thumb+ hYu8Tn2C6HF6WkJhyw4ZiBZAMhUi0gyuIzPB55aQluiIwBURffJmgTImFAXMS3CdKEthsQN/FtgjKhrQbEVXybIExomwFxF9+mWRPaYkCniG/TjAktN6DTxLfxa8IsA0I7zVKhU8W38WNCxQBU8LUkQ6HTxbfxak
'@thumb+ JLuqC7RXwbLyaEbkBbxCdI/LfbIb6NWxNCNaBd4qczQ8+R+D+RrDPl6/eO585QqaoHsTUCFO7h53BKtibeDEDskZQj7RK/fEtLpH/bJSS+FURReEFKGvGetYXdLQAJMOZAo3PGFQOoxriI7Lu7Q1W7xC+T4DO+7q
'@thumb+ JYIr6Xg398OZpP8NDPutoJYe2WXjBTd8d0xQA06NgEqV97nJu3ZGvSXvEJUO4eq+VDfBvrkHjQG7Owx7j8Q3Av30y71v1+2i4+cytx1lGYJsS3cb0niP6t//YsqHsXLep57pDKDh7nm6JKtjH0i+mnz9CvKN9aDL
'@thumb+ GXmojzM7RmgYhfUROte08J+vwG/c7/UOpKsZQ85vbxWRzXpbfa8eQ64lPlcby5eK2IoOMR2FnPDKvFHAP4JLkCPC7ZqDHNzzBz9RgtXgNcLeyi/x3NhmD2ADgNqDbMfpajjV8DGA7aW7dpnn0+jFoGfX+3dVC9AX
'@thumb+ MMYKj2fEZvS8u5aME7DTjY7bYl8M2fjCluoekgtSQ1A/ckP6j3dOtmDGDKD0JNrkPAxQrhMv2xH7mpLFUGlJ+kDafn1ZzIwOeInWqVH5o1wC9V6wAa4fnR28ENikFDMzFJdQQ1F2L5ibHfUU17XbKRAhCanvrVBC
'@thumb+ H0q8G1qGkAQ8381/RXbeZZgxRFAuoGPpVksICKlgEMzc8PGYUDZILv+XKgoLowoxN1p3RxpKEBDI8Jucmxp2gKuJyyvAIMpwtwAFGdBWManumNI1WzICd4aqdKxYybO9s6AaASCFD9HGNUM6R4ZXMrgL6Re6jnRB
'@thumb+ A36atHu7ZmejagUyED+IFy/FjyunT83tB2ApDY37h7xRtaJ5q6U2MtXF/f73S+vj518xuL0v+mbrH6epZljN6Um/jz36QkMLoGzOJfN/KffHNR/19psfEtahOPsPDU7/9JadhKff9H8rUAUer/QO9TYH7SbWwAAA
'@thumb+ AASUVORK5CYII=
