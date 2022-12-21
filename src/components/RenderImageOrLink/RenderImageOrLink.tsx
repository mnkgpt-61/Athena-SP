import * as React from 'react';
import { Utilities } from '../../framework/Utilities';
import { Link } from 'office-ui-fabric-react/lib/Link';
import { Image,ImageFit } from 'office-ui-fabric-react/lib/Image';

interface IImageOrLinkProps {
    url: string;
    description: string;
}

export function RenderImageOrLink(props: IImageOrLinkProps) {
    const [isImage, setIsImage] = React.useState<boolean>();
    let { url, description } = props;
    React.useEffect(() => {
        if(/\.(jpg|jpeg|png|webp|avif|gif|svg)$/.test(url)) setIsImage(true);else setIsImage(false);
    }, [props]);
    return <>
        {
            !Utilities.isNullOrUndefined(isImage) && (
                isImage ? (
                    <Image
                        src={Utilities.sanitizeUrl(url)}
                        alt={description}
                        height={50}
                        width={50}
                        onClick={() => window.location.href = url}
                        imageFit={ImageFit.cover}
                    />
                ) :
                    (
                        <Link href={url} style={{ color: 'blue' }} target="_blank">{description}</Link>
                    )
            )
        }
    </>;
}
