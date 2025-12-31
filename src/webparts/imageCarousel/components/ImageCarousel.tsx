import * as React from 'react';
import styles from './ImageCarousel.module.scss';
import { IImageCarouselProps } from './IImageCarouselProps';
import { SPHttpClient } from '@microsoft/sp-http';

interface ICarouselImage {
  name: string;
  url: string;
}

interface IImageCarouselState {
  images: ICarouselImage[];
  currentIndex: number;
  fading: boolean;
}

export default class ImageCarousel extends React.Component<IImageCarouselProps, IImageCarouselState> {

  private timerId: number | undefined;

  constructor(props: IImageCarouselProps) {
    super(props);
    this.state = {
      images: [],
      currentIndex: 0,
      fading: false
    };
  }

  private async cargarImagenes(): Promise<void> {
    if (!this.props.folderPath) {
      return;
    }

    const folderPath = this.props.folderPath;

    const url =
      `${this.props.siteUrl}` +
      `/_api/web/GetFolderByServerRelativePath(decodedurl='${folderPath}')/Files` +
      `?$select=Name,ServerRelativeUrl`;


    const response = await this.props.spHttpClient.get(
      url,
      SPHttpClient.configurations.v1
    );

    const data = await response.json();

    const images: ICarouselImage[] = data.value
      .filter((f: { Name: string }) =>
        /\.(jpg|jpeg|png|gif|webp)$/i.test(f.Name)
      )
      .map((f: { Name: string, ServerRelativeUrl: string }) => ({
        name: f.Name,
        url: `${window.location.origin}${f.ServerRelativeUrl}?v=${Date.now()}`
      }));


    this.setState({ images, currentIndex: 0 }, () => {
      this.iniciarCarrusel();
    });

  }

  private iniciarCarrusel(): void {
    if (this.timerId || this.state.images.length <= 1) {
      return;
    }

    const segundos = Number(this.props.intervalSeconds) || 5;
    const intervaloMs = Math.max(segundos * 1000, 2000); // mínimo 2 segundos

    console.log('⏱ Intervalo carrusel (ms):', intervaloMs);

    this.timerId = window.setInterval(() => {
      // Inicia fade out
      this.setState({ fading: true });

      // Espera a que termine el fade
      window.setTimeout(() => {
        this.setState(prev => ({
          currentIndex: (prev.currentIndex + 1) % prev.images.length,
          fading: false
        }));
      }, 800); // debe coincidir con el CSS

    }, this.props.intervalSeconds * 1000);
  }

  private pausarCarrusel = (): void => {
    if (this.timerId) {
      clearInterval(this.timerId);
      this.timerId = undefined;
    }
  };

  private reanudarCarrusel = (): void => {
    this.iniciarCarrusel();
  };


  public componentWillUnmount(): void {
    if (this.timerId) {
      clearInterval(this.timerId);
    }
  }

  public componentDidMount(): void {
    this.cargarImagenes()
      .catch(err => {
        console.error('Error cargando imágenes', err);
      });
  }


  public render(): React.ReactElement<IImageCarouselProps> {
    const { height } = this.props;
    const { images, currentIndex } = this.state;

    const imagenActual = images[currentIndex];

    return (
      <div
        className={styles.imageCarousel}
        style={{ height: `${height}px` }}
        onMouseEnter={this.pausarCarrusel}
        onMouseLeave={this.reanudarCarrusel}
      >
        {images.length === 0 && (
          <div className={styles.placeholder}>
            No hay imágenes o carpeta no configurada
          </div>
        )}

        {imagenActual && (
          <img
            key={imagenActual.url}
            src={imagenActual.url}
            alt={imagenActual.name}
            className={`${styles.image} ${this.state.fading ? styles.fade : ''}`}
          />
        )}
      </div>
    );
  }

}
